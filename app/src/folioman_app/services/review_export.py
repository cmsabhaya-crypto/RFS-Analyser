"""Distributor "Review Excel": one workbook per investor or family, shaped for a
portfolio review meeting.

Sheets:
  - Summary    — per-member totals, family total, portfolio XIRR, asset mix,
                 and how much of the book sits under the distributor's own ARN.
  - Holdings   — one row per (member, fund): AMC, asset class, SEBI-style category,
                 plan, folio(s), ARN(s), units, NAV, invested, value, gain, return,
                 XIRR, share of portfolio, and a data-quality flag.
  - Allocation — value by asset class, by category and by AMC.
  - Notes      — how every number was derived, so nobody over-reads it.

Every figure comes from the same valuation path the dashboard uses
(``services.valuation``); this module only reshapes it. Category and plan are
*derived from the scheme name* (a CAS carries no SEBI category) and are labelled
as such in the Notes sheet.
"""

from __future__ import annotations

import io
import re
from collections import defaultdict
from datetime import date
from decimal import Decimal

from django.conf import settings
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from folioman_app.models import Holding, Investor, SchemeAdvisor, Transaction
from folioman_app.services.valuation import (
    _book_navs_as_of,
    _holding_extras,
    _rollup,
    _value_investors,
    compute_portfolio_xirr,
)

_ZERO = Decimal("0")

# Rudra Finserve brand colours.
_NAVY = "0B2545"
_GOLD = "C9A227"
_GREY = "8A93A6"
_LIGHT = "EEF2F7"

# Indian digit grouping (1,23,45,678) for always-positive rupee columns.
_INR_FMT = '[>=10000000]"₹"##\\,##\\,##\\,##0;[>=100000]"₹"##\\,##\\,##0;"₹"#,##0'
# Gain/loss can be negative; Excel can't do lakh grouping *and* a sign without
# conditions, so it uses Western grouping with red negatives.
_GAIN_FMT = '"₹"#,##0;[Red]-"₹"#,##0'
_PCT_FMT = "0.0%;[Red]-0.0%"
_UNITS_FMT = "#,##0.000"
_NAV_FMT = "#,##0.0000"
_DATE_FMT = "DD-MM-YYYY"

# --- category from scheme name --------------------------------------------------
# Order matters: the first match wins, so specific patterns come before generic.
_CATEGORY_RULES: list[tuple[str, str, str]] = [
    # (regex, category, asset class)
    (r"\b(elss|tax ?saver|long term equity|tax relief)\b", "ELSS", "Equity"),
    (r"\b(retirement|children|child)\b", "Solution Oriented", "Hybrid"),
    (r"\barbitrage\b", "Arbitrage", "Hybrid"),
    (r"\bequity savings\b", "Equity Savings", "Hybrid"),
    (r"\bmulti[ -]?asset\b", "Multi Asset Allocation", "Hybrid"),
    (r"\b(balanced advantage|dynamic asset|asset allocator)\b", "Balanced Advantage", "Hybrid"),
    (
        r"\b(aggressive hybrid|equity hybrid|hybrid equity|equity & debt)\b",
        "Aggressive Hybrid",
        "Hybrid",
    ),
    (
        r"\b(conservative hybrid|hybrid debt|regular savings|monthly income|debt hybrid)\b",
        "Conservative Hybrid",
        "Hybrid",
    ),
    (r"\b(gold|silver|precious metals?)\b", "Gold / Silver", "Gold & Silver"),
    (
        r"\b(overseas|international|global|world|nasdaq|us equity|u\.s\.|s&p 500|"
        r"greater china|japan|europe|emerging markets?|fang)\b",
        "International / FoF",
        "International",
    ),
    (r"\bovernight\b", "Overnight", "Debt"),
    (r"\bliquid\b", "Liquid", "Debt"),
    (r"\bmoney market\b", "Money Market", "Debt"),
    (r"\bultra short\b", "Ultra Short Duration", "Debt"),
    (r"\blow duration\b", "Low Duration", "Debt"),
    (r"\b(short duration|short term)\b", "Short Duration", "Debt"),
    (r"\bmedium to long duration\b", "Medium to Long Duration", "Debt"),
    (r"\bmedium duration\b", "Medium Duration", "Debt"),
    (r"\blong duration\b", "Long Duration", "Debt"),
    (r"\bcorporate bond\b", "Corporate Bond", "Debt"),
    (r"\bbanking (&|and) psu\b", "Banking & PSU", "Debt"),
    (r"\bcredit risk\b", "Credit Risk", "Debt"),
    (r"\b(gilt|constant maturity)\b", "Gilt", "Debt"),
    (r"\bdynamic bond\b", "Dynamic Bond", "Debt"),
    (r"\b(floater|floating rate)\b", "Floater", "Debt"),
    (r"\b(target maturity|crisil ibx|sdl|g-sec|gsec|bharat bond)\b", "Target Maturity", "Debt"),
    (r"\betf\b", "ETF", "Equity"),
    (r"\b(index|nifty|sensex)\b", "Index Fund", "Equity"),
    (r"\blarge (&|and) mid[ -]?cap\b|\bemerging bluechip\b", "Large & Mid Cap", "Equity"),
    (r"\bmulti[ -]?cap\b", "Multi Cap", "Equity"),
    (r"\bflexi[ -]?cap\b", "Flexi Cap", "Equity"),
    (r"\b(large[ -]?cap|bluechip|blue chip|top 100|top 200)\b", "Large Cap", "Equity"),
    (r"\bmid[ -]?cap\b|\bemerging equity\b", "Mid Cap", "Equity"),
    (r"\bsmall[ -]?cap\b", "Small Cap", "Equity"),
    (r"\bfocused\b", "Focused", "Equity"),
    (r"\b(value|contra)\b", "Value / Contra", "Equity"),
    (r"\bdividend yield\b", "Dividend Yield", "Equity"),
    (
        r"\b(infra\w*|banking|financial|technology|tech|digital|pharma|healthcare|"
        r"consumption|consumer|fmcg|manufacturing|psu|energy|power|business cycle|"
        r"innovation|defence|momentum|esg|mnc|transportation|logistics|auto|"
        r"housing|commodities|natural resources|opportunities|special situations|"
        r"thematic|sector\w*|rural|export|services|capital goods|realty)\b",
        "Sectoral / Thematic",
        "Equity",
    ),
]
_COMPILED_RULES = [(re.compile(rx, re.IGNORECASE), cat, ac) for rx, cat, ac in _CATEGORY_RULES]


def classify_scheme(name: str, fallback_asset_class: str = "") -> tuple[str, str]:
    """Best-effort (category, asset class) from a scheme's name.

    A CAS carries only a coarse equity/debt flag, not the SEBI category, so this
    reads the name. Unknown names return ``("Unclassified - check", fallback)``.
    """
    for rx, category, asset_class in _COMPILED_RULES:
        if rx.search(name or ""):
            return category, asset_class
    return "Unclassified - check", fallback_asset_class or "Other"


def plan_of(name: str, advisors: list[str]) -> str:
    """Direct / Regular from the scheme name, else from the printed ARN."""
    lowered = (name or "").lower()
    if re.search(r"\bdirect\b", lowered):
        return "Direct"
    if re.search(r"\bregular\b", lowered):
        return "Regular"
    codes = [a.upper() for a in advisors if a]
    if codes and all(c == "DIRECT" or c.startswith("INA") for c in codes):
        return "Direct"
    if codes and any(c.startswith("ARN") for c in codes):
        return "Regular"
    return "Check"


def _norm_arn(code: str) -> str:
    return re.sub(r"[^A-Z0-9]", "", (code or "").upper())


def own_arns() -> list[str]:
    """The distributor's own ARNs (``DISTRIBUTOR_ARN`` is comma-separated)."""
    raw = getattr(settings, "DISTRIBUTOR_ARN", "") or ""
    return [a.strip() for a in raw.split(",") if a.strip()]


def _own_arn_label() -> str:
    return " / ".join(own_arns()) or "our ARN"


# --- data gathering -------------------------------------------------------------


def _folios_and_advisors(investor: Investor) -> tuple[dict, dict]:
    """``{security_id: sorted folio numbers}`` and ``{security_id: sorted ARNs}``."""
    folios: dict[int, set[str]] = defaultdict(set)
    for sec_id, number in (
        Transaction.objects.filter(investor=investor, folio__isnull=False)
        .values_list("security_id", "folio__number")
        .distinct()
    ):
        folios[sec_id].add(number)
    for sec_id, number in (
        Holding.objects.filter(investor=investor, folio__isnull=False)
        .values_list("security_id", "folio__number")
        .distinct()
    ):
        folios[sec_id].add(number)
    advisors: dict[int, set[str]] = defaultdict(set)
    for sec_id, code in SchemeAdvisor.objects.filter(investor=investor).values_list(
        "security_id", "advisor"
    ):
        if code:
            advisors[sec_id].add(code)
    return (
        {k: sorted(v) for k, v in folios.items()},
        {k: sorted(v) for k, v in advisors.items()},
    )


def _snapshot_only_ids(investor: Investor) -> set[int]:
    """Securities valued from a holding snapshot with no cost-basis ledger."""
    ledger = set(
        Transaction.objects.cost_basis()
        .filter(investor=investor)
        .values_list("security_id", flat=True)
        .distinct()
    )
    held = set(investor.holdings.values_list("security_id", flat=True).distinct())
    return held - ledger


def build_review_rows(investors: list[Investor], as_of: date) -> list[dict]:
    """One row per (investor, held fund), using the dashboard's valuation."""
    own = {_norm_arn(a) for a in own_arns()}
    rows: list[dict] = []
    for investor in investors:
        valuation, meta = _value_investors([investor], as_of)
        extras = _holding_extras([investor], as_of)
        rollup = _rollup(valuation, meta, extras)
        folios, advisors = _folios_and_advisors(investor)
        snapshot_ids = _snapshot_only_ids(investor)
        for h in rollup["holdings"]:
            sec_id = h["security_id"]
            arns = advisors.get(sec_id, [])
            category, asset_class = classify_scheme(h["name"], h.get("category") or "")
            invested = h.get("invested_inr")
            value = h.get("value_inr")
            gain = value - invested if value is not None and invested is not None else None
            flags = []
            if value is None:
                flags.append("NAV missing")
            if sec_id in snapshot_ids:
                flags.append("Partial history - import a since-inception CAS")
            if not arns:
                flags.append("ARN not captured - re-import CAS")
            if category.startswith("Unclassified"):
                flags.append("Category unclear")
            rows.append(
                {
                    "investor": investor.name,
                    "fund": h["name"],
                    "amc": h.get("amc") or "",
                    "asset_class": asset_class,
                    "category": category,
                    "plan": plan_of(h["name"], arns),
                    "folios": ", ".join(folios.get(sec_id, [])),
                    "arns": ", ".join(arns),
                    "ours": (
                        "Yes"
                        if own and any(_norm_arn(a) in own for a in arns)
                        else ("No" if arns else "Unknown")
                    ),
                    "units": h.get("units"),
                    "nav": h.get("latest_nav"),
                    "invested": invested,
                    "value": value,
                    "gain": gain,
                    "abs_return": h.get("return_pct"),
                    "xirr": h.get("xirr"),
                    "flags": "; ".join(flags),
                }
            )
    total = sum((r["value"] for r in rows if r["value"] is not None), _ZERO)
    for r in rows:
        r["share"] = float(r["value"] / total) if total and r["value"] is not None else None
    rows.sort(key=lambda r: (r["investor"], -(r["value"] or _ZERO)))
    return rows


# --- workbook -------------------------------------------------------------------

_HEAD_FILL = PatternFill("solid", fgColor=_NAVY)
_HEAD_FONT = Font(bold=True, color="FFFFFF")
_TOTAL_FILL = PatternFill("solid", fgColor=_LIGHT)
_THIN = Side(style="thin", color=_GREY)
_BORDER = Border(bottom=_THIN)


def _f(value):
    """Decimal → float for openpyxl (keeps None)."""
    if isinstance(value, Decimal):
        return float(value)
    return value


def _title(ws, title: str, subtitle: str, as_of: date, navs_as_of: date | None) -> int:
    name = getattr(settings, "DISTRIBUTOR_NAME", "")
    arn = _own_arn_label()
    ws["A1"] = title
    ws["A1"].font = Font(bold=True, size=14, color=_NAVY)
    ws["A2"] = subtitle
    ws["A2"].font = Font(italic=True, color=_GREY)
    ws["A3"] = "Valuation as on"
    ws["B3"] = as_of
    ws["B3"].number_format = _DATE_FMT
    ws["C3"] = "Latest NAV date"
    ws["D3"] = navs_as_of
    ws["D3"].number_format = _DATE_FMT
    ws["A4"] = (
        f"{name} · {arn} · INTERNAL WORKING FILE - contains client data, do not forward."
    ).strip(" ·")
    ws["A4"].font = Font(bold=True, color=_GOLD)
    return 6


def _header(ws, row: int, labels: list[str]) -> None:
    for col, label in enumerate(labels, start=1):
        cell = ws.cell(row=row, column=col, value=label)
        cell.fill = _HEAD_FILL
        cell.font = _HEAD_FONT
        cell.alignment = Alignment(wrap_text=True, vertical="center")


def _widths(ws, widths: list[int]) -> None:
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w


_HOLDING_COLS = [
    ("Investor", "investor", None, 20),
    ("Fund", "fund", None, 46),
    ("AMC", "amc", None, 22),
    ("Asset class", "asset_class", None, 13),
    ("Category (from name)", "category", None, 20),
    ("Plan", "plan", None, 9),
    ("Folio(s)", "folios", None, 18),
    ("ARN(s) on CAS", "arns", None, 16),
    ("Our ARN?", "ours", None, 9),
    ("Units", "units", _UNITS_FMT, 12),
    ("NAV", "nav", _NAV_FMT, 11),
    ("Invested (cost of units held)", "invested", _INR_FMT, 15),
    ("Current value", "value", _INR_FMT, 15),
    ("Gain / loss", "gain", _GAIN_FMT, 14),
    ("Absolute return", "abs_return", _PCT_FMT, 10),
    ("XIRR", "xirr", _PCT_FMT, 9),
    ("% of portfolio", "share", _PCT_FMT, 10),
    ("Data check", "flags", None, 40),
]


def _write_holdings(ws, rows: list[dict], start: int) -> None:
    _header(ws, start, [c[0] for c in _HOLDING_COLS])
    for r_i, row in enumerate(rows, start=start + 1):
        for c_i, (_label, key, fmt, _w) in enumerate(_HOLDING_COLS, start=1):
            cell = ws.cell(row=r_i, column=c_i, value=_f(row.get(key)))
            if fmt:
                cell.number_format = fmt
    ws.freeze_panes = ws.cell(row=start + 1, column=3)
    ws.auto_filter.ref = (
        f"A{start}:{get_column_letter(len(_HOLDING_COLS))}{start + max(len(rows), 1)}"
    )
    _widths(ws, [c[3] for c in _HOLDING_COLS])


def _sum(rows, key):
    vals = [r[key] for r in rows if r.get(key) is not None]
    return sum(vals, _ZERO) if vals else None


def _write_summary(ws, investors, rows, as_of, start) -> int:
    labels = [
        "Investor",
        "Funds",
        "Invested",
        "Current value",
        "Gain / loss",
        "Absolute return",
        "XIRR",
        "% of total",
    ]
    _header(ws, start, labels)
    total_value = _sum(rows, "value") or _ZERO
    r = start + 1

    def line(label, subset, xirr, bold=False):
        nonlocal r
        invested, value = _sum(subset, "invested"), _sum(subset, "value")
        gain = value - invested if value is not None and invested is not None else None
        abs_ret = float(gain / invested) if gain is not None and invested else None
        share = float(value / total_value) if value is not None and total_value else None
        values = [label, len(subset), invested, value, gain, abs_ret, xirr, share]
        fmts = [None, None, _INR_FMT, _INR_FMT, _GAIN_FMT, _PCT_FMT, _PCT_FMT, _PCT_FMT]
        for c, (v, fmt) in enumerate(zip(values, fmts, strict=True), start=1):
            cell = ws.cell(row=r, column=c, value=_f(v))
            if fmt:
                cell.number_format = fmt
            if bold:
                cell.font = Font(bold=True)
                cell.fill = _TOTAL_FILL
        r += 1

    for inv in investors:
        subset = [x for x in rows if x["investor"] == inv.name]
        line(inv.name, subset, compute_portfolio_xirr([inv], as_of))
    if len(investors) > 1:
        line("Total", rows, compute_portfolio_xirr(investors, as_of), bold=True)

    # Asset mix
    r += 1
    _header(ws, r, ["Asset class", "Value", "% of total"])
    r += 1
    mix: dict[str, Decimal] = defaultdict(lambda: _ZERO)
    for x in rows:
        if x["value"] is not None:
            mix[x["asset_class"]] += x["value"]
    for label, value in sorted(mix.items(), key=lambda kv: kv[1], reverse=True):
        ws.cell(row=r, column=1, value=label)
        ws.cell(row=r, column=2, value=_f(value)).number_format = _INR_FMT
        ws.cell(row=r, column=3, value=float(value / total_value) if total_value else None)
        ws.cell(row=r, column=3).number_format = _PCT_FMT
        r += 1

    # ARN check
    r += 1
    _header(ws, r, [f"Under our ARN ({_own_arn_label()})?", "Funds", "Value", "% of total"])
    r += 1
    for label in ("Yes", "No", "Unknown"):
        subset = [x for x in rows if x["ours"] == label]
        value = _sum(subset, "value") or _ZERO
        ws.cell(row=r, column=1, value=label)
        ws.cell(row=r, column=2, value=len(subset))
        ws.cell(row=r, column=3, value=_f(value)).number_format = _INR_FMT
        ws.cell(row=r, column=4, value=float(value / total_value) if total_value else None)
        ws.cell(row=r, column=4).number_format = _PCT_FMT
        r += 1
    _widths(ws, [24, 14, 16, 16, 15, 12, 10, 10])
    return r


def _write_allocation(ws, rows: list[dict]) -> None:
    total = _sum(rows, "value") or _ZERO
    r = 1
    for title, key in (("Asset class", "asset_class"), ("Category", "category"), ("AMC", "amc")):
        _header(ws, r, [title, "Funds", "Value", "% of total"])
        r += 1
        groups: dict[str, list] = defaultdict(list)
        for x in rows:
            groups[x[key] or "Other"].append(x)
        ordered = sorted(groups.items(), key=lambda kv: _sum(kv[1], "value") or _ZERO, reverse=True)
        for label, subset in ordered:
            value = _sum(subset, "value") or _ZERO
            ws.cell(row=r, column=1, value=label)
            ws.cell(row=r, column=2, value=len(subset))
            ws.cell(row=r, column=3, value=_f(value)).number_format = _INR_FMT
            ws.cell(row=r, column=4, value=float(value / total) if total else None)
            ws.cell(row=r, column=4).number_format = _PCT_FMT
            r += 1
        r += 1
    _widths(ws, [30, 8, 16, 11])


_NOTES = [
    "How these numbers are built",
    "• Current value = units held x latest NAV available in the app (see 'Latest NAV date').",
    "• Invested = cost of the units still held (first-in-first-out), from the CAS "
    "transactions. Units already redeemed are not counted.",
    "• Absolute return = (Current value - Invested) ÷ Invested.",
    "• XIRR (per fund) = money-weighted annual return from that fund's own purchase, "
    "redemption and dividend cash flows plus today's value. Summary XIRR = same for "
    "the whole portfolio, including funds already exited.",
    "• Funds valued from a partial-period statement have no cost history: Invested and "
    "XIRR are blank. Import a since-inception (detailed) CAS to fill them.",
    "• Category and Plan are read from the scheme name (a CAS does not carry the SEBI "
    "category). Verify against the scheme factsheet before using in a client report.",
    "• ARN(s) are as printed on the most recently imported CAS for that folio and scheme.",
    "",
    "Use",
    "• Internal working file for preparing a portfolio review. Contains client names "
    "and folio numbers: do not share with anyone outside the firm.",
    "• Past performance is not indicative of future results. Not investment or tax advice.",
]


def _write_notes(ws) -> None:
    for i, line in enumerate(_NOTES, start=1):
        cell = ws.cell(row=i, column=1, value=line)
        if line and not line.startswith("•"):
            cell.font = Font(bold=True, color=_NAVY)
    ws.column_dimensions["A"].width = 120


def build_review_workbook(investors: list[Investor], title: str, as_of: date) -> bytes:
    """Build the Review Excel for ``investors`` (one investor, or a family)."""
    rows = build_review_rows(investors, as_of)
    navs_as_of = _book_navs_as_of(investors, as_of) if investors else None

    wb = Workbook()
    summary = wb.active
    summary.title = "Summary"
    start = _title(summary, title, "Portfolio data for review", as_of, navs_as_of)
    _write_summary(summary, investors, rows, as_of, start)

    holdings = wb.create_sheet("Holdings")
    h_start = _title(holdings, title, "Fund-wise holdings", as_of, navs_as_of)
    _write_holdings(holdings, rows, h_start)

    _write_allocation(wb.create_sheet("Allocation"), rows)
    _write_notes(wb.create_sheet("Notes"))

    out = io.BytesIO()
    wb.save(out)
    return out.getvalue()


def review_filename(label: str, as_of: date) -> str:
    safe = re.sub(r"[^A-Za-z0-9]+", "_", label).strip("_") or "portfolio"
    return f"{safe}_Review_{as_of.strftime('%d-%m-%Y')}.xlsx"
