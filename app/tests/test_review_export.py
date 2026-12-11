"""Distributor "Review Excel" export: ARN capture on CAS import + the workbook."""

from __future__ import annotations

import datetime as dt
import io
from decimal import Decimal

import pytest
from folioman_app.models import NAVHistory, SchemeAdvisor, Security
from folioman_app.services.review_export import classify_scheme, plan_of, review_filename
from folioman_app.tasks.import_cas import persist_mf_statement
from folioman_core.models import SecurityType, TransactionType
from folioman_core.models.cas import MfCasLineItem, MfCasSchemeBlock, MfCasStatement
from folioman_core.models.investor import Folio as CoreFolio
from folioman_core.models.security import Security as CoreSecurity
from openpyxl import load_workbook

pytestmark = pytest.mark.django_db

_ISIN_A = "INF879O01027"
_ISIN_B = "INF200K01T28"


def _block(name, amfi, isin, amc, folio_no, advisor, units, nav, on):
    return MfCasSchemeBlock(
        folio=CoreFolio(folio_type="mf", number=folio_no, amc_code=amc[:5].upper()),
        security=CoreSecurity(
            type=SecurityType.MF,
            name=name,
            amfi_code=amfi,
            isin=isin,
            metadata={"equity_oriented": True, "fund_type": "EQUITY", "amc": amc},
        ),
        closing_units=units,
        advisor=advisor,
        transactions=[
            MfCasLineItem(
                date=on,
                transaction_type=TransactionType.BUY,
                units=units,
                nav=nav,
                amount=str(Decimal(units) * Decimal(nav)),
            )
        ],
    )


def _statement(advisor_a="ARN-144944", advisor_b="ARN-99218", to=dt.date(2025, 12, 31)):
    return MfCasStatement(
        investor_name="Test Investor",
        statement_from=dt.date(2024, 1, 1),
        statement_to=to,
        schemes=[
            _block(
                "Parag Parikh Flexi Cap Fund - Direct Plan Growth",
                "122639",
                _ISIN_A,
                "PPFAS Mutual Fund",
                "111/1",
                advisor_a,
                "100",
                "50",
                dt.date(2024, 1, 1),
            ),
            _block(
                "SBI Small Cap Fund - Regular Plan Growth",
                "125497",
                _ISIN_B,
                "SBI Mutual Fund",
                "222/2",
                advisor_b,
                "200",
                "100",
                dt.date(2024, 1, 1),
            ),
        ],
    )


def _price(isin, nav):
    sec = Security.objects.get(isin=isin)
    NAVHistory.objects.create(security=sec, date=dt.date(2025, 12, 1), nav=Decimal(nav))


def test_cas_import_records_arn_per_scheme(make_investor):
    inv = make_investor()
    persist_mf_statement(inv, _statement())
    got = dict(SchemeAdvisor.objects.filter(investor=inv).values_list("security__isin", "advisor"))
    assert got == {_ISIN_A: "ARN-144944", _ISIN_B: "ARN-99218"}


def test_older_statement_does_not_overwrite_newer_arn(make_investor):
    inv = make_investor()
    persist_mf_statement(inv, _statement(advisor_b="ARN-144944", to=dt.date(2025, 12, 31)))
    persist_mf_statement(inv, _statement(advisor_b="ARN-99218", to=dt.date(2025, 6, 30)))
    assert SchemeAdvisor.objects.get(investor=inv, security__isin=_ISIN_B).advisor == "ARN-144944"
    # ...but a newer one does (an ARN change after a client moves their folio).
    persist_mf_statement(inv, _statement(advisor_b="ARN-55555", to=dt.date(2026, 3, 31)))
    assert SchemeAdvisor.objects.get(investor=inv, security__isin=_ISIN_B).advisor == "ARN-55555"


def _rows(ws, header_row):
    header = [c.value for c in ws[header_row]]
    out = []
    for row in ws.iter_rows(min_row=header_row + 1, values_only=True):
        if row[0] is None:
            break
        out.append(dict(zip(header, row, strict=False)))
    return out


def test_investor_review_xlsx(client, make_investor):
    inv = make_investor(name="Asha Shah")
    persist_mf_statement(inv, _statement())
    _price(_ISIN_A, "80")  # 100 units: invested 5,000 -> 8,000
    _price(_ISIN_B, "90")  # 200 units: invested 20,000 -> 18,000

    resp = client.get(f"/api/investors/{inv.id}/exports/review.xlsx?as_of=2025-12-02")
    assert resp.status_code == 200
    assert resp["Content-Type"].startswith("application/vnd.openxmlformats")
    assert 'filename="Asha_Shah_Review_02-12-2025.xlsx"' in resp["Content-Disposition"]

    wb = load_workbook(io.BytesIO(resp.content))
    assert wb.sheetnames == ["Summary", "Holdings", "Allocation", "Notes"]
    rows = {r["Fund"]: r for r in _rows(wb["Holdings"], 6)}
    ppfas = rows["Parag Parikh Flexi Cap Fund - Direct Plan Growth"]
    assert ppfas["Category (from name)"] == "Flexi Cap"
    assert ppfas["Plan"] == "Direct"
    assert ppfas["Folio(s)"] == "111/1"
    assert ppfas["Our ARN?"] == "Yes"
    assert ppfas["Invested (cost of units held)"] == pytest.approx(5000)
    assert ppfas["Current value"] == pytest.approx(8000)
    assert ppfas["Gain / loss"] == pytest.approx(3000)
    assert ppfas["% of portfolio"] == pytest.approx(8000 / 26000)
    assert ppfas["XIRR"] is not None

    sbi = rows["SBI Small Cap Fund - Regular Plan Growth"]
    assert sbi["Category (from name)"] == "Small Cap"
    assert sbi["Plan"] == "Regular"
    assert sbi["ARN(s) on CAS"] == "ARN-99218"
    assert sbi["Our ARN?"] == "Yes"  # ARN-99218 is also ours (default setting)
    assert sbi["Gain / loss"] == pytest.approx(-2000)

    summary = _rows(wb["Summary"], 6)
    assert summary[0]["Investor"] == "Asha Shah"
    assert summary[0]["Current value"] == pytest.approx(26000)
    assert summary[0]["Invested"] == pytest.approx(25000)


def test_family_review_xlsx_has_member_rows_and_total(client, make_family, make_investor):
    fam = make_family(name="Patel")
    a = make_investor(name="A Patel", family=fam)
    b = make_investor(name="B Patel", family=fam)
    persist_mf_statement(a, _statement())
    st = _statement()
    st.schemes = st.schemes[:1]
    persist_mf_statement(b, st)
    _price(_ISIN_A, "80")
    _price(_ISIN_B, "90")

    resp = client.get(f"/api/families/{fam.id}/exports/review.xlsx?as_of=2025-12-02")
    assert resp.status_code == 200
    wb = load_workbook(io.BytesIO(resp.content))
    summary = _rows(wb["Summary"], 6)
    assert [r["Investor"] for r in summary] == ["A Patel", "B Patel", "Total"]
    assert summary[-1]["Current value"] == pytest.approx(26000 + 8000)
    holdings = _rows(wb["Holdings"], 6)
    assert len(holdings) == 3
    assert sum(r["% of portfolio"] for r in holdings) == pytest.approx(1.0)


def test_review_export_is_owner_scoped(client, make_investor):
    resp = client.get("/api/investors/999999/exports/review.xlsx")
    assert resp.status_code == 404


@pytest.mark.parametrize(
    ("name", "category", "asset_class"),
    [
        ("HDFC Mid-Cap Opportunities Fund - Regular Growth", "Mid Cap", "Equity"),
        ("Mirae Asset Large & Midcap Fund", "Large & Mid Cap", "Equity"),
        ("Axis ELSS Tax Saver Fund", "ELSS", "Equity"),
        ("ICICI Prudential Nifty Smallcap 250 Index Fund", "Index Fund", "Equity"),
        ("Motilal Oswal Nasdaq 100 FOF", "International / FoF", "International"),
        ("ICICI Prudential Balanced Advantage Fund", "Balanced Advantage", "Hybrid"),
        ("SBI Banking & PSU Fund", "Banking & PSU", "Debt"),
        ("Nippon India Power & Infra Fund", "Sectoral / Thematic", "Equity"),
        ("HDFC Gold ETF Fund of Fund", "Gold / Silver", "Gold & Silver"),
        ("Aditya Birla Sun Life Liquid Fund", "Liquid", "Debt"),
        ("Some Unusual Scheme", "Unclassified - check", "Equity"),
    ],
)
def test_classify_scheme(name, category, asset_class):
    assert classify_scheme(name, "Equity") == (category, asset_class)


def test_plan_of_falls_back_to_arn():
    assert plan_of("XYZ Fund Growth", ["DIRECT"]) == "Direct"
    assert plan_of("XYZ Fund Growth", ["ARN-1"]) == "Regular"
    assert plan_of("XYZ Fund Growth", []) == "Check"


def test_review_filename_is_safe():
    assert (
        review_filename("Shah / Family", dt.date(2026, 12, 8))
        == "Shah_Family_Review_08-12-2026.xlsx"
    )


def test_other_arn_is_not_ours(client, make_investor, settings):
    settings.DISTRIBUTOR_ARN = "ARN-144944"
    inv = make_investor()
    persist_mf_statement(inv, _statement(advisor_b="ARN-55555"))
    _price(_ISIN_A, "80")
    _price(_ISIN_B, "90")
    resp = client.get(f"/api/investors/{inv.id}/exports/review.xlsx?as_of=2025-12-02")
    rows = {r["Fund"]: r for r in _rows(load_workbook(io.BytesIO(resp.content))["Holdings"], 6)}
    assert rows["SBI Small Cap Fund - Regular Plan Growth"]["Our ARN?"] == "No"
