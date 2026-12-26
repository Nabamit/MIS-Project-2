# Meal Report MIS — Student Walkthrough (Every "What" & Every "Why")

Welcome! If you already know basic Power Query and Power Pivot (loading a table, clicking simple buttons) and want to understand **how a complete, real-world corporate MIS dashboard is engineered from raw ERP exports**, this guide explains **every single "what" and every single "why"**.

---

## Step 1: Why Raw ERP Exports Cannot Be Used Directly
Look inside the three input folders:
1. **`1.INPUT - MFG`** *(21 monthly Excel files)*:
   - **What it is**: Monthly meal consumption logs exported from the plant Manufacturing/HRMS ERP (`Sheet0`, `Information`, `Filters`).
   - **Why you can't just pivot one file**:
     - There are **21 separate monthly files** (`202504` through `202611` + `MEAL REPORT - NORMAL.xlsx`). An MIS report must combine all of them dynamically using `Folder.Files` so dropping next month's export automatically updates the whole workbook.
     - The folder name has a **hidden non-breaking space** (`1.INPUT -\u00A0MFG`). Hardcoding `"1.INPUT - MFG"` with a normal space fails! Filtering `Text.Contains([Folder Path], "1.INPUT")` prevents path failures.
     - Raw ERP files contain **duplicate punch rows** (e.g., in Aug 2026, `E0024`, `E0499`, `E0514`, and `E0565` were punched twice on the same date, inflating raw KDPA meals from `1,607` to `1,613`) and **fractional entry typos** (`1.002`, `2.02`, `2.2`, `1.22`).
     - Notice **`Sheet0` has NO `Department` column!** It only has `Operator Code` and `Site Code`.
2. **`2. INPUT ATTENDANCE`** *(1 master HR file)*:
   - **What it is**: `ATTENDANCE SHEET HRMS PQ - 5.xlsx` containing 583 unique employees (`Code`, `Site`, `Department`, `Name`, etc.).
   - **Why we need it**: It maps each `Operator Code` to their true **`Department`** (`KOFFICE`, `TLROOM`, `MISC`, etc.) and HR **`Site`** (`NBKS` for `E0154 NEWEMPLOYEE KADAPARA`, even though the ERP job card says `SMJ_KDP`).
3. **`3.INPUT GROCERY - KDPA`** *(1 kitchen expense workbook)*:
   - **What it is**: `Meal Details Kdpa.xlsx` (`Data_New` sheet with `DATE`, `VEG/N VEG `, `GROCERY`, `Total`).
   - **Why we clean it**:
     - The column header `"VEG/N VEG "` has a **trailing space**!
     - `Data_New` has pre-filled future dates up to `2029-12-31` and empty helper columns `E:J`. If you don't filter out empty rows, `Monthly Expense` would show hundreds of blank `0` rows.

---

## Step 2: Choosing Grouping Columns & Cleaning Rules (Avoiding Traps)

### Why Filter `Site Code = "SMJ_KDP"` in `Fact_Meal_KDPA` Instead of `Site` from Attendance?
- **Trap**: If you filtered by Attendance `Site = "SMJ_KDP"`, you would accidentally **lose** employees whose physical meal card is `SMJ_KDP` (`PHK/044`) but whose HR payroll site is `SMJ_KDP_U2`, `SMJ_KDP_U3`, or `NBKS` (like `E0154 NEWEMPLOYEE KADAPARA`, `E0514 PRITAM MONDAL`, `E0013 ASHOK KUMAR DAS`)!
- **Why**: The meal canteen serves everyone dining at the Kadapara (`SMJ_KDP`) canteen. Therefore, we filter `PQ_MFG_Master` on `Site Code = "SMJ_KDP"`, and **keep** the Attendance `Site` column separately so `KDPA New Employee Recovery` can display `NBKS` accurately.

### Why Deduplicate on `{"Site Code", "Date", "Operator Code", "Finished Item qty", "Detail_Remarks"}`?
- **Why not deduplicate on `(Date, Operator Code)` alone?** Because `E0154` (`NEWEMPLOYEE KADAPARA`) is a shared temporary-worker code! On `2026-08-06`, `E0154` had **three legitimate rows** on the same date (`AMAL MISTRI`, `WOOD MISTRI`, `TUSHAR KANTI JANA`) distinguished by `Detail_Remarks`. Including `Detail_Remarks` and `Finished Item qty` removes accidental double-punches (`1,613 -> 1,607`) while preserving every legitimate worker!
- **Why `Number.RoundDown([Finished Item qty])`?** Human data-entry typos (`1.002`, `2.02`, `2.2`, `1.22`) occur in May, Jun, Jul, Nov 2026 and Apr 2025. Truncating to whole integers restores the exact monthly meal totals (`1,591`, `1,723`, `1,793`, `1,504`).

---

## Step 3: Why `Reference` Instead of `Duplicate` in Power Query
- **What we did**:
  - `PQ_MFG_Master`, `PQ_Attendance_Master`, and `PQ_Grocery_Master` are **Connection Only** master queries.
  - `Fact_Meal_KDPA` **references** `PQ_MFG_Master` and `PQ_Attendance_Master`.
  - `Fact_New_Employee` **references** `Fact_Meal_KDPA`.
  - `Summary_Monthly` **references** `Fact_Meal_KDPA` and `Fact_Grocery`.
- **Why**: If you click *Duplicate*, Power Query copies all M steps independently—so if a cleaning rule changes (e.g., adding another site or fixing a column rename), you have to edit it in 3 places. *Reference* creates a single source of truth: fix `PQ_MFG_Master` once, and every downstream table inherits the fix automatically.

---

## Step 4: Chronological Ordering & `"Sep"` Locale Trap
- **Why `"en-US"` in `Text.Start(Date.ToText([Date], "MMM", "en-US"), 3)`?**
  - Under Indian/UK Windows locales (`en-IN` / `en-GB`), `Date.ToText([Date], "MMM")` outputs **`"Sept"`** (4 letters) instead of `"Sep"` (3 letters)! Using `"en-US"` + `Text.Start(..., 3)` guarantees clean 3-letter months (`Jan..Dec`).
- **Why `Dim_Date` has `MonthNum` and `Day` as Integer (`Int64.Type`)**:
  - In `Employee Attendance`, column headers `1..31` sort numerically (`1, 2, ..., 10`, not `1, 10, 11, 2`) because `Day` is stored as `Int64.Type`.
  - In `Summary Monthly Expense`, `Month` sorts chronologically (`Jan, Feb, Mar, ..., Dec`) by enabling Excel's `SortUsingCustomLists = True` + `AutoSort Ascending` on the PivotField (or `Sort by Column -> MonthNum` in Power Pivot).

---

## Step 5: Why DAX `CALCULATE` + `ALL(...)` Is Required for `[Recovery]`
Look closely at what happens inside `KDPA Employee Recovery` on `E0172 TANMAY SEN`'s row:
- `Fact_Meal_KDPA` is filtered to **1 employee** (`TANMAY SEN`: `Meal Count = 1`).
- `Fact_Grocery` is **NOT** filtered by employee (it only connects to `Dim_Date`), so `[Total Exp]` is **still `60,333`** for the whole month!
- **Trap**: If you naively wrote `DIVIDE([Total Exp], [Meal Count])`, then on Tanmay Sen's row it would divide `60,333 / 1 = 60,333` per head!
- **Trap #2**: If you wrote `CALCULATE([Meal Count], ALLEXCEPT(Fact_Meal_KDPA, Fact_Meal_KDPA[Date]))`, VertiPaq removes the expanded relationship filter from `Dim_Date` too—giving `60,333 / 31,755 = INR 1.90`!
- **The Right Solution**:
  ```dax
  DIVIDE(
      [Total Exp],
      CALCULATE(
          [Meal Count],
          ALL(Fact_Meal_KDPA[Site Code]),
          ALL(Fact_Meal_KDPA[Site]),
          ALL(Fact_Meal_KDPA[Department]),
          ALL(Fact_Meal_KDPA[Operator Code]),
          ALL(Fact_Meal_KDPA[Operator Desc]),
          ALL(Fact_Meal_KDPA[Detail_Remarks])
      ),
      0
  )
  ```
  This clears **only** the employee/department/site/remarks filters while **keeping** the `Dim_Date` month/year filter (`1,607`), yielding the exact plant-wide rate `60,333 / 1,607 = 37.54387...` (`INR 37.54`), even when a user clicks a `Department` slicer!
- **Why no `COALESCE`?** `COALESCE` was introduced in newer DAX engines (2020) and crashes older Excel Power Pivot builds (`0x800706BE`). Classic `SUM(Fact_Grocery[Total])` + `IF(NOT(ISBLANK(...)))` works across every Excel version.

---

## Step 6: Why `CUBEVALUE`, Slicer Formula Names, `INDEX/MATCH`, `TEXT(NOW())`, and Formatting Details Matter
- **Why `CUBEVALUE` + `CUBERANKEDMEMBER` for KPI Cards instead of `SUM` or `SUBTOTAL`?**
  - On `KDPA New Employee Recovery`, the PivotTable only shows `53` meals (`INR 1,990`), yet the KPI card must show the **whole plant's** `Total Meal = INR 60,333` and `Meal Count = 1,607` so management sees the `37.54` rate basis. `CUBEVALUE("ThisWorkbookDataModel", "[Measures].[Total Exp]", Slicer_Month, Slicer_Year)` queries the Data Model directly and reacts live to every Slicer click without ever double-counting PivotTable Grand Totals!
- **Why Slicer Formula Names (`Slicer_Month`, `Slicer_Year`) & `Report Connections` Matter**:
  - When you insert a Slicer, Excel may give it an internal formula name like `Slicer_Month1`. Unless you rename it under **Slicer → Slicer Settings → Name to use in formulas** to `Slicer_Month` and `Slicer_Year`, every `CUBEVALUE` and `CUBERANKEDMEMBER` formula on your sheets returns `#NAME?`.
  - Using **Report Connections** on a single shared `Slicer_Month` and `Slicer_Year` cache keeps Sheets 1–4 synchronized—clicking `Aug` on one sheet updates all 4 operational sheets simultaneously.
- **Why `Row Headers` Are Unchecked on Sheets 1 & 5, and Column Widths Are Fixed**:
  - On `Employee Attendance`, unchecking **Design → PivotTable Style Options → Row Headers** keeps `Department`, `Operator Code`, and `Operator Desc` clean black text on alternating white/gray rows instead of heavy blue fill; setting days `D:AH = 3.3` wide fits all 31 days onto 1 Landscape page without `###` overflow.
  - On `Summary Monthly Expense`, placing `Grocery` in `E1` instead of `D1` prevents `A1` (`MFG - Report generated at...`) from clipping across narrow `A:C` columns.
- **Why Grand Totals are OFF on `Summary Monthly Expense` but ON on the other 4 sheets**:
  - `Summary Monthly Expense` compares months (`Jan` to `Dec`) and shows `Meal Cost Per Head` (`30.60`..`39.00`). A bottom sum of monthly per-head rates would be meaningless, and `Dec 2026` (`INR 0`) shouldn't drag down an un-weighted sum, so Grand Totals are turned OFF.
  - On `Employee Attendance`, `KDPA Employee Recovery`, `KDPA New Employee Recovery`, and `Monthly Expense`, Grand Totals provide the exact monthly reconciliation checkpoints (`1,607` meals, `60,333` INR, `53` new-emp meals / `1,990` INR).
- **Why `INDEX/MATCH` + `TEXT(NOW(), "dd-mm-yy hh:mm")`?**
  - Management always asks *"How fresh is this PDF?"* `INDEX(tbl_Metadata[Value], MATCH(...))` pulls the ERP `Report generated at` timestamp (`16-Dec-2026 10:01 AM`) and the Grocery workbook's `Date modified` (`07-12-26 20:07`) dynamically from `Data_Staging`, while `TEXT(NOW(), ...)` stamps the exact Excel run time (`Last Run on`).

---

## Step 7: Conditional Formatting & `Stop If True` Unchecked
- Always write formula-based Conditional Formatting anchored to the **top-left `ActiveCell`** of the selected range (e.g., `=AND($AI4>=45, $A4<>"Total", $A4<>"")` for range `A4:AI150`), using `$` only on the column (`$AI4`, `$A4`) so the row number shifts dynamically across rows `4..150`.
- Always **uncheck `Stop If True`** so multiple rules (such as high-meal-count highlight + zebra shading or bold thresholds) stack cleanly without blocking each other.

---

## Step 8: Why Each Slicer Exists for Management
| Slicer | Sheets | Why Management Needs It |
| :--- | :--- | :--- |
| `Month` | Sheets 1–4 | Switch all 4 operational tabs simultaneously from `Aug` to any month without touching PivotTable dropdowns. |
| `Year` | Sheets 1–5 | Compare `2025` vs `2026` (`Summary Monthly Expense` restricts cleanly to `2024–2026`). |
| `Department` | Sheets 1–2 | Isolate cost centers (`TLROOM`, `KOFFICE`, `MISC`, `ScTLROOM`, etc.) for department head sign-off. |
| `Operator Desc` | Sheet 1 | Quickly audit an individual employee's daily 1–31 meal calendar during payroll disputes. |

---

## Step 9: Why Macro Buttons (`Page Up`, `Page Down`, `Download a PDF`) Are Added
- **What**: Three Form Control buttons placed on every sheet, wired to `modNavigation` (`Btn_PageUp`, `Btn_PageDown`, `Btn_DownloadPDF`), with **`PrintObject = False`** (Format Control → Properties → uncheck *Print object*).
- **Why**:
  - `Employee Attendance` (60+ rows × 35 columns) and `KDPA Employee Recovery` (60+ rows across 2 pages) require frequent scrolling; **Page Up / Page Down** give one-click navigation.
  - **Download a PDF** lets any manager export a crisp, Landscape-fitted PDF of the active tab with one click—and because **`PrintObject = False`**, the buttons remain clickable on screen without ever cluttering the exported PDF!
- **How to add the VBA code** *(if Trust Center blocks COM injection)*:
  1. Press `Alt + F11` in Excel → `Insert` → `Module`.
  2. Paste the `modNavigation` code (from `README.md`) and save as `.xlsm`.
  3. All 15 buttons (`3 per sheet × 5 sheets`) are already assigned to `Btn_PageUp`, `Btn_PageDown`, and `Btn_DownloadPDF`.

---

## Common Student Mistakes Checklist
- [ ] Hardcoding `"1.INPUT - MFG"` with a normal space instead of handling the non-breaking space (`\u00A0`).
- [ ] Forgetting to filter out `~$` temporary Excel lock files in `Folder.Files`.
- [ ] Deduplicating on `(Date, Operator Code)` alone and accidentally deleting valid `E0154` rows that differ by `Detail_Remarks`.
- [ ] Forgetting `Number.RoundDown` on `Finished Item qty` (leaving `1.002`, `2.02`, `2.2`, `1.22` decimals in meal counts).
- [ ] Filtering `Fact_Meal_KDPA` on Attendance `Site` instead of ERP `Site Code = "SMJ_KDP"` (dropping `NBKS` & `SMJ_KDP_U3` staff).
- [ ] Leaving `"VEG/N VEG "` trailing space un-trimmed or keeping future empty rows up to 2029 in `Fact_Grocery`.
- [ ] Using `ALLEXCEPT(Fact_Meal_KDPA, Fact_Meal_KDPA[Date])` in `[Meal Cost Per Head]` (causing `INR 1.90` instead of `INR 37.54`).
- [ ] Forgetting to set `Name to use in formulas` (`Slicer_Month`, `Slicer_Year`) in Slicer Settings or forgetting `Report Connections` across Sheets 1–4.
- [ ] Leaving `Row Headers` checked on `Employee Attendance` / `Summary Monthly Expense` or leaving days `D:AH` too narrow/wide so columns clip or spill onto 2 pages.
- [ ] Leaving `PrintObject` checked on macro buttons so buttons print over the PDF.
- [ ] Forgetting to uncheck `Stop If True` or locking row `$A$4` instead of `$A4` in Conditional Formatting.
