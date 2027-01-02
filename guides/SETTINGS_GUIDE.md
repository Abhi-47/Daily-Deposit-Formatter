# Settings Guide — Managing Staff Columns (v2.0)

**Built by Abhishek Shevante(AK-47)**

Use the **⚙ Settings** button in the top-right header of **Daily Deposit & Phone Pay Formatter v2.0** to customize which staff columns appear in both the **Cash Denomination Tally** and the **exported Excel sheet**. All changes are saved automatically in `%APPDATA%\DailyDepositFormatter\config.json` and persist every time you reopen the app.

![App Layout Visual](APP_LAYOUT_VISUAL.svg)

---

## Available Actions

| Button | What It Does |
|---|---|
| **Default Bank Name** | Sets the default bank text used in Row 2 (e.g., `MGB BEED`, `MGB PUNE`). |
| **`+ Add Staff`** | Adds a new custom manual column (for example, `Abhishek`) alongside the COs detected from the raw file. |
| **`Rename`** *(or double-click row)* | Changes the display name of any **Raw CO** or **Custom** staff column (e.g., rename `ADINATH` → `Adinath Sir`). |
| **`Remove`** | Removes a custom staff column permanently, or hides a raw CO column you don't need right now (e.g., staff on leave). |
| **`▲ Move Up` / `▼ Move Down`** | Changes the exact left-to-right column order in both the app and Excel. |
| **`Reset to Raw COs`** | Restores all CO columns detected from the raw file and clears custom names, hidden items, and custom order. |
| **`Save & Apply`** | Saves your changes and immediately refreshes the dashboard grid and Live Reconciliation bars. |
| **`Cancel`** | Discards any unsaved changes. |

---

## Common Scenarios

- **Adding an extra cashier who isn't in the raw file:**
  Click **⚙ Settings → `+ Add Staff`** → type `Abhishek` → optionally click **▲ Move Up** to place them first → click **Save & Apply**.
- **Shortening or fixing a CO's column title:**
  Double-click the staff row → enter the preferred name → click **Save & Apply**.
- **Hiding a CO who is on leave:**
  Select the CO → click **Remove** → click **Save & Apply**. *(You can bring them back anytime with **Reset to Raw COs**.)*
- **Note on `Yesterday` & `GRAND TOTAL`:**
  These two columns are always kept automatically at the right end so reconciliation formulas always stay accurate.
