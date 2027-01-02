# Daily Deposit & Phone Pay Formatter v2.0

**Built by Abhishek Shevante(AK-47)**

A modern, self-contained Windows desktop app that reads raw Collection Report files and generates Bank Deposit & Phone Pay narrations plus a color-coded, A4 Landscape cash denomination tally sheet—with live reconciliation progress bars, customizable staff columns, and one-click copy.

![Workflow Diagram](guides/WORKFLOW_DIAGRAM.svg)

## Download & Install (Windows)

1. Download **`DailyDepositFormatter_Setup_v2.0.exe`** from the [**Latest Release (v2.0)**](https://github.com/Abhi-47/Daily-Deposit-Formatter/releases/latest).
2. Double-click to install (no Python, packages, internet, or Admin password required).
3. Launch **Daily Deposit Formatter** from your **Desktop** or **Start Menu**.

> A portable single-file `DailyDepositFormatter.exe` and printable `QUICK_REFERENCE.html` are also attached to the release.

## Visual User Guides

- **[Complete Visual User Guide (`USER_GUIDE.md`)](guides/USER_GUIDE.md)** — step-by-step usage with visual diagrams
- **[Settings & Staff Management Guide (`SETTINGS_GUIDE.md`)](guides/SETTINGS_GUIDE.md)** — add, rename, remove, reorder, or reset staff columns
- **[Printable Quick Reference (`QUICK_REFERENCE.html`)](guides/QUICK_REFERENCE.html)** — open in any browser and print or save as PDF

## What's New in v2.0

- **⚙ Settings Dialog** — add custom staff columns, rename any CO/staff column, remove/hide columns, reorder columns left-to-right, set a default Bank Name, and persist everything in `%APPDATA%\DailyDepositFormatter\config.json`.
- **Multi-Date Filter (`Date:`)** — handles raw files containing multiple recovery dates (chronologically sorted) so you can generate Cash & Phone Pay narrations for a single day or all dates.
- **Improved Vertical Fit & Scrollbars** — all 13 denomination rows (`500 → 1`, `TOTAL`, `Expected`, `Diff`) and long wrapped receipt lists fit cleanly without clipping.
- **Separate Visual Guides** — illustrated SVG diagrams (`WORKFLOW_DIAGRAM.svg`, `APP_LAYOUT_VISUAL.svg`, `EXCEL_OUTPUT_VISUAL.svg`), Markdown guides, and printable HTML quick reference.

## Features

- **Modern Flux Dashboard UI** — dark slate header, emerald accent, 4 live KPI metric tiles, side-by-side Cash-only & Phone Pay narration cards, 3-column denomination tally (`Denom | Notes | Amount`), and live **Reconciliation** progress bars (`BALANCED ✓` / `SHORT` / `EXCESS`).
- **Auto-detects latest file from each user's Downloads folder** (`SHGetKnownFolderPath` + `Path.home() / "Downloads"` fallback) for `YYYYMMDD_CollectionReport[ (N)].<ext>`.
- **Cash-only Yesterday adjustment** — Yesterday Cash & Receipt No.(s) apply strictly to the Cash / Bank Deposit section.
- **Clean narration format (no brackets, no `RUPEES`, no `$`)** with 1-click **Copy** buttons.
- **Color-coded Excel export** — live `=B*C` & `=SUM(...)` formulas + embedded cached values, **Exp. Cash** & **Diff (+/-)** rows, and **A4 Landscape 1-page** print setup.

## Build From Source

```powershell
python -m pip install -r requirements.txt
python -m PyInstaller --noconfirm --clean --onefile --windowed --icon app.ico --version-file version_info.txt --name DailyDepositFormatter --hidden-import openpyxl.cell._writer --hidden-import xlrd --hidden-import bs4 app.py
& "$env:LOCALAPPDATA\Programs\Inno Setup 6\ISCC.exe" installer.iss
```

## Privacy

No customer or collection report sample data is included in this repository.
