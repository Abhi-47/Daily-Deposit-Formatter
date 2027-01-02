# Daily Deposit & Phone Pay Formatter v2.0 — Complete Visual User Guide

**Built by Abhishek Shevante(AK-47)**

![Workflow Diagram](WORKFLOW_DIAGRAM.svg)

---

## 1. Install the App (First Time Only)

1. Download **`DailyDepositFormatter_Setup_v2.0.exe`** from the [Latest Release](https://github.com/Abhi-47/Daily-Deposit-Formatter/releases/latest).
2. Double-click the installer and click **Next → Install → Finish** *(no Python, internet, or Admin password needed)*.
3. Open **Daily Deposit Formatter** anytime from your **Desktop** or **Start Menu**.

---

## 2. Dashboard Tour

![App Layout Visual](APP_LAYOUT_VISUAL.svg)

| # | Area | What It Does |
|---|---|---|
| **1** | **⚙ Settings** | Add, rename, remove, or reorder staff columns and set your default Bank Name. See [Settings Guide](SETTINGS_GUIDE.md). |
| **2** | **Auto-Latest / Browse** | Automatically loads the newest `YYYYMMDD_CollectionReport[ (N)]` file from **your own Windows Downloads folder**. Click **Auto-Latest** after downloading a new file. |
| **3** | **Date Filter** | When a raw file contains multiple dates, choose **one specific date** (e.g., `25 Dec 2026`) or **All Dates**. |
| **4** | **KPI Metric Tiles** | Shows **Report Date & Branch**, **Today's Cash**, **Total Bank Deposit**, and **Phone Pay Collection** with receipt counts. |
| **5** | **Cash / Bank Deposit** | Edit **Bank**, **Yesterday Cash**, and **Yesterday Rcpt** *(applies strictly to Cash / Bank Deposit — never affects Phone Pay)*. Click **Copy** to copy the narration. |
| **6** | **Phone Pay Collection** | Displays today's clean Phone Pay narration (no brackets, no `RUPEES`, no `$`) with a 1-click **Copy** button. |
| **7** | **Cash Denomination Tally** | Optional note counter (`500` down to `1`) for each staff member + **Yesterday** + **Grand Total**. Press **`Enter`**, **`↓`**, or **`↑`** to move quickly between rows. |
| **8** | **Live Reconciliation** | Shows live **Counted / Expected / Diff**, status badge (**`BALANCED ✓`**, **`SHORT`**, **`EXCESS`**), and per-staff progress bars. |
| **9** | **Action Bar** | **Open Excel (Temp)** views & prints without cluttering Downloads; **Save Excel As...** saves permanently; **Copy** buttons copy narrations; **Clear Notes** resets note counts. |

---

## 3. Daily Step-by-Step Usage

1. Download your raw report (`YYYYMMDD_CollectionReport.xls`) from your portal.
2. Open **Daily Deposit Formatter** — it loads the latest file automatically!
3. If your file has **multiple dates**, choose the date you want from the **Date:** dropdown.
4. *(Optional)* In the **Cash / Bank Deposit** card, enter **Yesterday Cash** and **Yesterday Receipt No.(s)** — the Deposit total, words, and narration update instantly while **Phone Pay** stays untouched.
5. Click **Copy** next to **Cash / Bank Deposit** or **Phone Pay Collection** to paste straight into WhatsApp, Tally, or bank slips.
6. *(Optional)* Type note counts (`500 → 1`) under each staff column until the **Live Reconciliation** pill turns green **`BALANCED ✓`**.
7. Click **Open Excel (Temp)** (or **Save Excel As...**) to open the color-coded Excel sheet — press **`Ctrl + P`** to print on **1 A4 Landscape page**.

---

## 4. Exported Excel Output Format

![Excel Output Visual](EXCEL_OUTPUT_VISUAL.svg)

- **Row 2 (Green `#92D050`):** Clean Bank Deposit narration (Today's Cash + Yesterday Cash, uppercase words without brackets/`RUPEES`/`$`, receipt numbers).
- **Row 4 (Green `#92D050`):** Clean Phone Pay narration (Today's Phone Pay only).
- **Row 6:** Summary strip (`Date`, `Today Cash`, `Yesterday`, `Deposit Total`, `Phone Pay`).
- **Rows 9–19:** Staff denomination blocks (**Blue `#00B0F0`** / **Yellow `#FFFF00`**), **Yesterday**, and **TOTAL** (**Red `#FF0000`** / **Purple `#7030A0`**) with live `=B*C` and `=SUM(...)` Excel formulas plus cached totals.
- **Rows 20–21:** **Exp. Cash** (from raw report) and **Diff (+/-)** reconciliation check.
- **Print Setup:** **A4 Landscape**, fit cleanly to **1 page wide × 1 page tall**.
