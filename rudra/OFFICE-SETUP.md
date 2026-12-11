# RFS Analyser: office PC setup and CAS workflow

For Rudra Finserve (ARN-144944). This tool is our copy of the open-source
**Folioman** tracker. It reads a client's CAMS/KFintech CAS, values every fund and
builds a **Review Excel** that we use for portfolio review reports.

Everything runs on **one office computer**. Client data never leaves that machine.
The only internet traffic is fund codes, which the tool sends to fetch NAVs.

---

## 1. One-time install (Windows, about 20 minutes)

Open **PowerShell** and run these four lines one at a time. Each one installs a
free tool.

```powershell
winget install -e --id Python.Python.3.13
winget install -e --id OpenJS.NodeJS.LTS
winget install -e --id Git.Git
winget install -e --id astral-sh.uv
```

Close PowerShell and open it again so Windows picks up the new tools. Then get
the code:

```powershell
cd $HOME\Documents
git clone https://github.com/cmsabhaya-crypto/rfs-analyser
```

Git asks you to sign in to GitHub the first time, because the repository is
private.

Open `Documents\rfs-analyser\rudra` in File Explorer and double-click
**`Update-RFS-Analyser.bat`**. The first run takes a few minutes.

## 2. Daily use

- Double-click **`rudra\Start-RFS-Analyser.bat`**. The app opens in its own window.
- Keep the black console window open while you use the app. Close both when you
  are done.
- Windows may say "Windows protected your PC" the first time. Click **More info**
  and then **Run anyway**. The app is not code-signed yet.

When we merge new changes, double-click `Update-RFS-Analyser.bat` again.

## 3. Getting the right CAS from the client

Ask the client for a **Detailed** CAS (one that includes transactions), covering
the period **since inception**. A "Summary" CAS has no purchase history, so the
tool cannot calculate the invested amount or XIRR from it.

The client requests the CAS on the CAMS or KFintech website, or on MF Central.
It is emailed to their registered email ID, and **the client chooses its
password** when they request it.

## 4. Import, then export the Review Excel

1. In the app, go to **Import** and choose the CAS PDF. Type the password the
   client gave you.
2. The app reads the PAN and creates the investor, or attaches the CAS to the
   existing investor.
3. To build a family, go to **Investors**, create a family and add each member.
4. Use the switcher at the top to pick the investor or the family. Then go to
   **Settings → Export** and click **Review Excel**.
5. Upload that Excel file to the Claude project and ask for the portfolio review.

The workbook has four sheets:

| Sheet | What's in it |
|---|---|
| Summary | Invested, value, gain, absolute return and XIRR for each member and the family total. Also the asset mix, and how much sits under our ARNs (ARN-144944 and ARN-99218) compared with other ARNs |
| Holdings | One row per member and fund: AMC, asset class, category, Direct/Regular plan, folio, **ARN on the CAS**, units, NAV, invested, value, gain, return, XIRR, % of portfolio and a "Data check" column |
| Allocation | Value by asset class, by category and by AMC |
| Notes | How each number is calculated |

The **Category** column is read from the scheme name, because a CAS does not
include the SEBI category. Check it against the factsheet before putting it in a
client report. Any row marked "Data check" needs a look.

**CASes imported before this update have no ARN.** Import the same CAS again to
fill it in. Importing twice is safe and does not create duplicate transactions.

## 5. Client confidentiality rules

- **Never** paste a CAS password into WhatsApp, email or the Claude chat. Type it
  only into the app. The app does not save it.
- Delete the CAS PDF from Downloads once it is imported. The app keeps the data
  it needs.
- The Review Excel contains client names and folio numbers. It is an **internal
  working file**. Do not send it to the client or forward it to anyone. Clients
  get the one-page summary PDF instead.
- Lock the office PC with a Windows password, and turn on BitLocker if your
  edition of Windows has it.

## 6. Backups (weekly)

Copy this folder to an encrypted pen drive or a private cloud folder:

```
%LOCALAPPDATA%\folioman
```

It holds `folioman.sqlite3` (all client data) and `fernet.key`. **Without
`fernet.key` the saved PANs cannot be read**, so always back up both files
together and keep the backup private.

## 7. Settings

Both of our ARNs, `ARN-144944` and `ARN-99218`, count as "ours" by default. To
change this, set the Windows environment variable `FOLIOMAN_DISTRIBUTOR_ARN` to a
comma-separated list. Set
`FOLIOMAN_DISTRIBUTOR_NAME` to change the firm name shown in the Excel header.

## 8. Licence note

Folioman is licensed under AGPL-3.0. Using it inside our office is fine. If we
ever let clients log in to our modified version over the internet, the licence
requires us to publish our changes.
