# Daily Deposit & Phone Pay Formatter

**Built by Abhishek Shevante(AK-47)**

A modern, self-contained Windows desktop app that reads raw Collection Report files and generates Bank Deposit & Phone Pay narrations plus a color-coded, A4 Landscape cash denomination tally sheet—with live reconciliation progress bars and one-click copy.

## Download & Install (Windows)

1. Download **`DailyDepositFormatter_Setup_v1.0.exe`** from the [**Latest Release**](https://github.com/Abhi-47/Daily-Deposit-Formatter/releases/latest).
2. Double-click to install (no Python, packages, internet, or Admin password required).
3. Launch **Daily Deposit Formatter** from your **Desktop** or **Start Menu**.

> A portable single-file `DailyDepositFormatter.exe` is also attached to the release.

## Features

- **Modern Flux Dashboard UI** — dark slate header with emerald accent, 4 live KPI metric tiles, side-by-side Cash-only & Phone Pay narration cards, full-width denomination tally grid (`Denom | Notes | Amount`), and a live **Reconciliation** panel with per-CO progress bars and `BALANCED ✓` / `SHORT` / `EXCESS` status pill.
- **Auto-detects latest file from each user's Downloads folder** — resolves the real Windows Downloads folder (`SHGetKnownFolderPath`, even if relocated) and loads the newest `YYYYMMDD_CollectionReport[ (N)].<ext>` file on startup (+ **Auto-Latest** button).
- **Cash-only Yesterday adjustment** — add **Yesterday Cash** and **Yesterday Receipt No.(s)** strictly inside the Cash / Bank Deposit section (never affects Phone Pay).
- **Clean narration format (no brackets, no `RUPEES`, no `$`)** — one-click **Copy** buttons for both lines:
  - `TODAYS BANK DEPOSIT IN MGB <BRANCH> ---<AMT>/- <WORDS ONLY> RE NO--<RECEIPTS>`
  - `TODAYS PHONE PAY COLLECTION ---<AMT>/- <WORDS ONLY> RE NO--<RECEIPTS>`
- **Color-coded Excel export** — green narration banners (`#92D050`), blue/yellow CO headers (`#00B0F0` / `#FFFF00`), red/purple total cells (`#FF0000` / `#7030A0`), live `=B*C` & `=SUM(...)` formulas + embedded cached values, **Exp. Cash** & **Diff (+/-)** reconciliation rows, and **A4 Landscape 1-page** print setup.
- **Fast keyboard entry** — press `Enter`, `Up`, or `Down` to move smoothly through note counts.

## Build From Source

```powershell
python -m pip install -r requirements.txt
python -m PyInstaller --noconfirm --clean --onefile --windowed --icon app.ico --version-file version_info.txt --name DailyDepositFormatter --hidden-import openpyxl.cell._writer --hidden-import xlrd --hidden-import bs4 app.py
& "$env:LOCALAPPDATA\Programs\Inno Setup 6\ISCC.exe" installer.iss
```

## Privacy

No customer or collection report sample data is included in this repository.
