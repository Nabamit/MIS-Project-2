# Meal Report — Junior MIS Executive Step-by-Step GUI Manual

This manual is written for Excel users who know basic formulas and formatting and want to build the complete **Meal Report** workbook (`Output\Meal Report.xlsm`) using **only Excel Ribbon menus, clicks, and wizards**—no Power Query M coding required!

---

## 1. Plain-English Overview of Your Input Files

Before touching Excel, understand the three folders inside `Meal Report\`:

1. **`1.INPUT - MFG\`** (21 monthly Excel files):
   - Every time employees eat at the factory canteen, the ERP system logs one row per person per day in `Sheet0`.
   - `Information` tells you when the ERP report was generated; `Filters` shows which sites were exported (`SMJ_KDP`, `SMJ_AMTA`, `SMJ_BRLI`).
   - **Plain-English Columns in `Sheet0`**:
     - `Site Code`: Plant code (`SMJ_KDP` = Kadapara, `SMJ_AMTA` = Amta, `SMJ_BRLI` = Borali).
     - `Start Date` / `End Date` / `Date`: Date the meal was served.
     - `Job Order Code` / `Job Card No`: Daily canteen tracking numbers.
     - `Finished Item Code`: Always `MEAL`.
     - `Finished Item qty`: Number of meals taken (`1`, `2`, etc. — occasionally typed as `1.002` or `2.02` by mistake).
     - `Operator Code` / `Operator Desc`: Employee ID (e.g., `E0013`) and Name (e.g., `ASHOK KUMAR DAS`).
     - `Detail_Remarks`: Extra worker name when a temporary/new worker eats under the shared code `E0154` (`NEWEMPLOYEE KADAPARA`).

2. **`2. INPUT ATTENDANCE\ATTENDANCE SHEET HRMS PQ - 5.xlsx`** (Employee Master):
   - Contains 583 employees with their HR `Code`, `Site` (e.g., `NBKS`, `SMJ_KDP_U2`, `SMJ_KDP_U3`), `Department` (`KOFFICE`, `TLROOM`, `MISC`, etc.), `Name`, `Employee Status`, `Designation Name`, and `Reporting Head`.
   - We use this table to look up each employee's **`Department`** and HR **`Site`**.

3. **`3.INPUT GROCERY - KDPA\Meal Details Kdpa.xlsx`** (Daily Kitchen Expense):
   - `Data_New` records how much money (in INR) was spent each day on **`VEG/N VEG`** (vegetables, fish, meat) and **`GROCERY`** (rice, oil, spices), plus **`Total`**.

---

## 2. Step-by-Step Setup Using Pure Excel Menus (Zero M-Code)

### Step A: Load & Clean the Attendance Master (`PQ_Attendance_Master`)
1. Open a blank Excel workbook and save it as **`Output\Meal Report.xlsm`** (Excel Macro-Enabled Workbook).
2. Click **Data** → **Get Data** → **From File** → **From Excel Workbook** → select `2. INPUT ATTENDANCE\ATTENDANCE SHEET HRMS PQ - 5.xlsx`.
3. Select **`Sheet0`** → click **Transform Data**.
4. In Power Query Editor:
   - Click **Choose Columns** → keep only: `Code`, `Site`, `Department`, `Name`, `Employee Status`, `Designation Name`, `Department Desc`, `Employee Category`, `Reporting Head`.
   - Right-click **`Code`** → **Remove Empty** → right-click **`Code`** again → **Remove Duplicates**.
   - Select text columns → **Transform** → **Format** → **Trim**.
5. Click **Home** → **Close & Load** → **Close & Load To...** → choose **Only Create Connection** → **OK**.

### Step B: Combine & Clean All 21 Meal Files (`PQ_MFG_Master`)
1. Click **Data** → **Get Data** → **From File** → **From Folder** → browse to `1.INPUT - MFG` → click **Open** → click **Combine & Transform Data**.
2. Select **`Sheet0`** as the sample object → click **OK**.
3. Remove the first `Source.Name` column if not needed.
4. Click the filter arrow on **`Site Code`** → uncheck `(null)`, `(blank)`, and `Grand Total` → **OK**.
5. Click the **`123` / `ABC`** icon on **`Start Date`**, **`End Date`**, **`Date`** → choose **Date**. Set **`Finished Item qty`** to **Decimal Number**.
6. Fix fractional quantity typos without typing formulas: click **`Finished Item qty`** → **Transform** ribbon → **Rounding** → **Round Down** → rename or add a column **Add Column** → **Standard** (or change data type to **Whole Number**) named `Meal_Count`.
7. Replace `null` in **`Detail_Remarks`** with blank `""` (**Transform** → **Replace Values**: leave *Value To Find* = `null`, *Replace With* empty).
8. Hold `Ctrl` and select **`Site Code`**, **`Date`**, **`Operator Code`**, **`Finished Item qty`**, and **`Detail_Remarks`** → **Home** → **Remove Rows** → **Remove Duplicates** (this removes accidental double-entries so Aug 2026 equals `1,607`!).
9. Click **Close & Load To...** → **Only Create Connection** → **OK**.

### Step C: Create Report Staging Tables & Add to Data Model
1. Open **Data** → **Queries & Connections** right pane.
2. Right-click `PQ_MFG_Master` → **Reference** → rename to **`Fact_Meal_KDPA`**:
   - Filter **`Site Code`** = `SMJ_KDP`.
   - Click **Home** → **Merge Queries** → choose `PQ_Attendance_Master` → click `Operator Code` on top and `Code` on bottom → Join Kind: **Left Outer** → **OK**.
   - Click the expand icon (`↔`) on the new `Att` column → check **`Site`** and **`Department`** (uncheck *Use original column name as prefix*) → **OK**.
   - **Close & Load To...** → choose **Table**, **Existing worksheet** (`Data_Staging!$F$1`), and check **Add this data to the Data Model**!
3. Right-click `Fact_Meal_KDPA` → **Reference** → rename to **`Fact_New_Employee`**:
   - Filter `Operator Code` = `E0154` and `Detail_Remarks` ≠ blank.
   - Keep `Site`, `Operator Desc`, `Detail_Remarks`, `Date`, `Meal_Count` → **Close & Load To...** → **Table** on `Data_Staging!$Q$1` + **Add this data to the Data Model**.
4. Click **Data** → **Get Data** → **From File** → **From Excel Workbook** → select `Meal Details Kdpa.xlsx` → **`Data_New`** → **Transform Data**:
   - Keep only `DATE`, `VEG/N VEG `, `GROCERY`, `Total`.
   - Rename `DATE` to `Date`, `VEG/N VEG ` (remove trailing space) to `VEG/N VEG`.
   - Set `Date` = Date, others = Decimal/Whole Number.
   - Filter out rows where both `VEG/N VEG` and `GROCERY` are null/0; replace remaining nulls with `0`.
   - **Close & Load To...** → **Table** on `Data_Staging!$Z$1` + **Add this data to the Data Model** (name it `Fact_Grocery`).
5. Create a Calendar table (`Dim_Date`) in Excel (`2023-01-01` to `2034-12-31`, columns `Date`, `Year`, `MonthNum`, `Month`, `Day`, `DayName`), press **`Ctrl + T`** to turn it into an Excel Table named `Dim_Date`, and click **Power Pivot** → **Add to Data Model**.
6. Create `Summary_Monthly` by referencing/merging monthly grouped `Fact_Meal_KDPA` and `Fact_Grocery` (**Home** → **Group By** on `Year` and `Month`, then **Merge Queries** with **Full Outer** join) and load to `Data_Staging` + Data Model.
7. Right-click the `Data_Staging` sheet tab → **Hide**.

### Step D: Power Pivot Diagram View & Measures
1. Click **Power Pivot** ribbon → **Manage** → **Diagram View**.
2. Drag and drop **`Date`** from `Dim_Date` onto **`Date`** in each of these three tables to create 1-to-Many relationships:
   - `Dim_Date[Date]` → `Fact_Meal_KDPA[Date]`
   - `Dim_Date[Date]` → `Fact_New_Employee[Date]`
   - `Dim_Date[Date]` → `Fact_Grocery[Date]`
3. Switch to **Data View** → `Dim_Date` → click `Month` column → **Home** → **Sort by Column** → select **`MonthNum`** (so `Jan..Dec` always sorts chronologically!).
4. Click **Power Pivot** → **Measures** → **New Measure** to create:
   - `Meal Count`: `=SUM(Fact_Meal_KDPA[Meal_Count])`
   - `Veg_NonVeg_Exp`: `=SUM(Fact_Grocery[VEG/N VEG])`
   - `Grocery_Exp`: `=SUM(Fact_Grocery[GROCERY])`
   - `Total Exp`: `=SUM(Fact_Grocery[Total])`
   - `Meal Cost Per Head`: `=DIVIDE([Total Exp], CALCULATE([Meal Count], ALL(Fact_Meal_KDPA[Site Code]), ALL(Fact_Meal_KDPA[Site]), ALL(Fact_Meal_KDPA[Department]), ALL(Fact_Meal_KDPA[Operator Code]), ALL(Fact_Meal_KDPA[Operator Desc]), ALL(Fact_Meal_KDPA[Detail_Remarks])), 0)`
   - `Recovery`: `=IF(NOT(ISBLANK([Meal Count])), [Meal Count] * [Meal Cost Per Head])`
   - `New Emp Meal Count`: `=SUM(Fact_New_Employee[Meal_Count])`
   - `New Emp Recovery`: `=IF(NOT(ISBLANK([New Emp Meal Count])), [New Emp Meal Count] * [Meal Cost Per Head])`
   - `Summary Meal Count`, `Summary Total Exp`, `Summary Meal Cost Per Head` on `Summary_Monthly`.

### Step E: Create the 3 Macro Buttons on Every Sheet (`Page Up`, `Page Down`, `Download a PDF`)
1. Enable the **Developer** tab (`File` → `Options` → `Customize Ribbon` → check **Developer**).
2. Press **`Alt + F11`** → **Insert** → **Module** → paste the `modNavigation` VBA code (`Btn_PageUp`, `Btn_PageDown`, `Btn_DownloadPDF` from `README.md`) → close VBA Editor.
3. On each of the 5 report sheets:
   - Click **Developer** → **Insert** → **Button (Form Control)** (top-left icon under Form Controls).
   - Draw 3 buttons neatly below/beside your slicers.
   - Assign macro **`Btn_PageUp`** and type **`Page Up`**; assign **`Btn_PageDown`** and type **`Page Down`**; assign **`Btn_DownloadPDF`** and type **`Download a PDF`**.
   - Right-click each button → **Format Control** → **Properties** tab → **uncheck `Print object`** so buttons never appear when exporting PDFs!

---

## 3. Sheet-by-Sheet Build & Output Reference

---

### Sheet 1: `Employee Attendance`

1. **Sheet Header & Top KPI Bar Formulas / Totals**:
   - `A1`: `="MFG - Report generated at " & INDEX(tbl_Metadata[Value], MATCH("MFG_Generated_At", tbl_Metadata[Key], 0))` → `MFG - Report generated at 16-Dec-2026 10:01 AM`
   - `N1`: `="Grocery - " & INDEX(tbl_Metadata[Value], MATCH("Grocery_Modified_At", tbl_Metadata[Key], 0))` → `Grocery - 07-12-26 20:07`
   - `V1`: `="Last Run on - " & TEXT(NOW(), "dd-mm-yy hh:mm")` (Purple font)
   - `AP1`: `=IF(CUBESETCOUNT(Slicer_Month)=1,CUBERANKEDMEMBER("ThisWorkbookDataModel",Slicer_Month,1),"All")&"'"&IF(CUBESETCOUNT(Slicer_Year)=1,CUBERANKEDMEMBER("ThisWorkbookDataModel",Slicer_Year,1),"All")` → `Aug'2026`
   - **KPI Box (`AK2:AM5`)**: `Month` = `Aug` (`CUBERANKEDMEMBER`), `Year` = `2026`, `Meal Cost Per Head` = **`INR 37.54`**, `Total Meal` = **`INR 60,333`**, `Meal Count` = **`1607`**.
2. **Reason from Main Input Data Why This PivotTable Is Created**:
   - Management needs a day-by-day attendance matrix (`1` to `31`) for every Kadapara (`SMJ_KDP`) employee grouped by `Department` so supervisors can spot double-meals (`2`), missing punches (`0`), and weekend staffing at a glance.
3. **Step-by-Step GUI PivotTable Build & Visual Formatting**:
   - **Insert** → **PivotTable** → **From Data Model** → place at `Employee Attendance!$A$2`.
   - Drag `Fact_Meal_KDPA[Department]`, `Operator Code`, `Operator Desc` to **Rows**; `Dim_Date[Day]`, `Dim_Date[DayName]` to **Columns**; `Meal Count` to **Values**.
   - **Design** tab → **Report Layout** → **Show in Tabular Form** & **Repeat All Item Labels**; **Subtotals** → **Do Not Show Subtotals**; **Grand Totals** → **On for Rows and Columns**; choose **Pivot Style Medium 2** and uncheck **Row Headers**; rename `Grand Total` cell to `Total`.
   - Right-click inside PivotTable → **PivotTable Options** → check **For empty cells show: `0`**.
   - Select `A4:AI150` → **Home** → **Conditional Formatting** → **New Rule** → **Use a formula**: `=AND($AI4>=45, $A4<>"Total", $A4<>"")`, apply soft fill, and uncheck **Stop If True**.
   - **Page Layout** → **Orientation: Landscape**, **Width: 1 page**, **Height: 1 page**. Add the 3 non-printing macro buttons below the slicers.
4. **Exact Slicers Added**:
   - `Month` (2 cols: `Jan`–`Dec`) — switch report month.
   - `Year` (2 cols: `2023`–`2034`) — switch financial/calendar year.
   - `Department` (3 cols: 16 KDPA departments) — filter by cost center (`KOFFICE`, `TLROOM`, etc.).
   - `Operator Desc` (2 cols: employee names) — inspect individual staff meal logs.
5. **PivotTable Output Preview (Exact Headers & Top 5 Output Rows — Aug 2026)**:
   | Department | Operator Code | Operator Desc | 1 (Sa) | 2 (Su) | 3 (Mo) | 4 (Tu) | 5 (We) | ... | 31 (Mo) | Total |
   | :--- | :--- | :--- | ---: | ---: | ---: | ---: | ---: | ---: | ---: | ---: |
   | `BOFFICE` | `E0172` | `TANMAY SEN` | 0 | 0 | 0 | 0 | 0 | ... | 0 | 1 |
   | `KOFFICE` | `E0013` | `ASHOK KUMAR DAS` | 1 | 0 | 0 | 1 | 1 | ... | 0 | 17 |
   | `KOFFICE` | `E0031` | `JOYDEV SADHUKHAN` | 1 | 0 | 1 | 1 | 1 | ... | 1 | 24 |
   | `KOFFICE` | `E0042` | `PRAHLLAD DAS` | 1 | 0 | 1 | 1 | 1 | ... | 1 | 25 |
   | `KOFFICE` | `E0154` | `NEWEMPLOYEE KADAPARA` | 1 | 2 | 2 | 2 | 2 | ... | 2 | 53 |
   *(Bottom `Total` row: `50 | 29 | 62 | 67 | 69 | ... | 61 | 1607`)*
6. **Column-by-Column Description**:
   - `Department`: HR department from Attendance Sheet; enables department-level attendance audits.
   - `Operator Code`: Unique HRMS employee ID; prevents confusion between employees with identical names (e.g., two `BISWAJIT MONDAL`s).
   - `Operator Desc`: Employee full name for human readability.
   - `1..31` / `Sa..Mo`: Calendar day number and weekday name; highlights weekday vs Sunday meal counts.
   - `Total`: Row-wise total meals per employee and column-wise daily canteen headcount (`1,607`).

---

### Sheet 2: `KDPA Employee Recovery`

1. **Sheet Header & Top KPI Bar Formulas / Totals**:
   - `A1` (`MFG - Report generated at ...`), `E1` (`Grocery - ...`), `G1` (`Last Run on - ...`), `K1` (`Aug'2026`).
   - **KPI Box (`G2:I5`)**: `Month = Aug`, `Year = 2026`, `Meal Cost Per Head = INR 37.54`, `Total Meal = INR 60,333`, `Meal Count = 1607`.
2. **Reason from Main Input Data Why This PivotTable Is Created**:
   - Payroll needs a clean per-employee monthly deduction summary multiplying each KDPA diner's `Meal count` by the plant's monthly per-head meal cost (`INR 37.54387...`) so total deductions reconcile to the exact grocery spend (`INR 60,333`).
3. **Step-by-Step GUI PivotTable Build & Visual Formatting**:
   - **Insert** → **PivotTable** → **From Data Model** at `KDPA Employee Recovery!$A$2`.
   - Drag `Site Code`, `Department`, `Operator Code`, `Operator Desc` to **Rows**; `Meal Count` (rename `Meal count`, format `0`) and `Recovery` (format `0`) to **Values**.
   - **Design** → **Tabular Form**, **Repeat All Item Labels**, **Subtotals: Do Not Show**, **Grand Totals: On for Columns Only**, **Pivot Style Medium 2**.
   - **Page Layout** → **Landscape**, **Width: 1 page**, **Height: Automatic**, **Print Titles → Rows to repeat at top: `$1:$2`**. Place 3 non-printing macro buttons below slicers.
4. **Exact Slicers Added**:
   - `Month` (2 cols), `Year` (1 col), `Department` (1 col) — synced with Sheet 1 so HR/Payroll can filter by month or department and export department-wise recovery slips.
5. **PivotTable Output Preview (Exact Headers & Top 5 Output Rows — Aug 2026)**:
   | Site Code | Department | Operator Code | Operator Desc | Meal count | Recovery |
   | :--- | :--- | :--- | :--- | ---: | ---: |
   | `SMJ_KDP` | `BOFFICE` | `E0172` | `TANMAY SEN` | 1 | 38 |
   | `SMJ_KDP` | `KOFFICE` | `E0013` | `ASHOK KUMAR DAS` | 17 | 638 |
   | `SMJ_KDP` | `KOFFICE` | `E0031` | `JOYDEV SADHUKHAN` | 24 | 901 |
   | `SMJ_KDP` | `KOFFICE` | `E0042` | `PRAHLLAD DAS` | 25 | 939 |
   | `SMJ_KDP` | `KOFFICE` | `E0154` | `NEWEMPLOYEE KADAPARA` | 53 | 1990 |
   *(Grand Total: `1607` meals, `60333` Recovery)*
6. **Column-by-Column Description**:
   - `Site Code`: ERP plant filter (`SMJ_KDP`) confirming Kadapara canteen scope.
   - `Department`: Cost center for payroll posting.
   - `Operator Code`: Unique payroll employee ID.
   - `Operator Desc`: Employee name.
   - `Meal count`: Total meals eaten by that employee in the selected month.
   - `Recovery`: INR amount to deduct (`Meal count × Meal Cost Per Head`), summing to `60,333`.

---

### Sheet 3: `KDPA New Employee Recovery`

1. **Sheet Header & Top KPI Bar Formulas / Totals**:
   - `A1` (`MFG - ...`), `D1` (`Grocery - ...`), `G1` (`Last Run on - ...`), `M1` (`Aug'2026`).
   - **KPI Box (`G2:I5`)**: `Aug | 2026 | INR 37.54 | INR 60,333 | 1607`.
2. **Reason from Main Input Data Why This PivotTable Is Created**:
   - On Sheet 2, `E0154 NEWEMPLOYEE KADAPARA` appears as one lump-sum row (`53` meals / `INR 1,990`). Because temporary/new hires haven't received individual IDs yet, their actual names are typed into `Detail_Remarks`—this sheet splits that `53`-meal lump sum into individual workers for contractor/new-hire recovery.
3. **Step-by-Step GUI PivotTable Build & Visual Formatting**:
   - **Insert** → **PivotTable** → **From Data Model** at `KDPA New Employee Recovery!$A$2`.
   - Drag `Fact_New_Employee[Site]`, `Operator Desc`, `Detail_Remarks` to **Rows**; `New Emp Meal Count` (`Meal Count`) and `New Emp Recovery` (`Recovery`) to **Values**.
   - **Design** → **Tabular Form**, **Repeat All Item Labels**, **Subtotals OFF**, **Grand Totals: On for Columns Only**, **Pivot Style Medium 2**.
   - **Page Layout** → Landscape, 1 page wide × 1 page tall. Place 3 non-printing macro buttons below the KPI box.
4. **Exact Slicers Added**:
   - `Month` (2 cols) and `Year` (1 col) — synced with Sheets 1–2 so HR can inspect temporary worker meal splits for any selected month.
5. **PivotTable Output Preview (Exact Headers & All Output Rows — Aug 2026)**:
   | Site | Operator Desc | Detail_Remarks | Meal Count | Recovery |
   | :--- | :--- | :--- | ---: | ---: |
   | `NBKS` | `NEWEMPLOYEE KADAPARA` | `AMAL MISTRI` | 1 | 38 |
   | `NBKS` | `NEWEMPLOYEE KADAPARA` | `TUSHAR KANTI JANA` | 51 | 1915 |
   | `NBKS` | `NEWEMPLOYEE KADAPARA` | `WOOD MISTRI` | 1 | 38 |
   | **Grand Total** | | | **53** | **1990** |
6. **Column-by-Column Description**:
   - `Site`: HR site from Attendance Sheet (`NBKS`) identifying the contractor/new-hire entity for `E0154`.
   - `Operator Desc`: Confirms all rows belong to the shared `NEWEMPLOYEE KADAPARA` bucket.
   - `Detail_Remarks`: Actual worker/contractor name captured at the canteen counter.
   - `Meal Count`: Meals eaten by that temporary worker (`53` total).
   - `Recovery`: INR recovery per worker using the plant-wide `37.54` rate (`1,990` total).

---

### Sheet 4: `Monthly Expense`

1. **Sheet Header & Top KPI Bar Formulas / Totals**:
   - `A1` (`MFG - ...`), `E1` (`Grocery - ...`), `I1` (`Last Run on - ...`).
   - **KPI Box (`F2:G5`)**: `Total Meal = INR 60,333`, `Year = 2026`, `Month = Aug`, `Meal Cost Per Head = INR 37.54`.
2. **Reason from Main Input Data Why This PivotTable Is Created**:
   - Finance needs a date-by-date kitchen purchase audit splitting daily expenses between `VEG/N VEG` (perishables) and `GROCERY` (dry staples), excluding non-purchase dates and sorting latest purchases at the top.
3. **Step-by-Step GUI PivotTable Build & Visual Formatting**:
   - **Insert** → **PivotTable** → **From Data Model** at `Monthly Expense!$A$2`.
   - Drag `Dim_Date[Date]` to **Rows** (format `dd-mm-yy`; click filter arrow → **Sort Z to A / Newest to Oldest**).
   - Drag `Veg_NonVeg_Exp` (rename `VEG/N VEG`), `Grocery_Exp` (rename `GROCERY`), and `Total Exp` (rename `Total`) to **Values** (format `0`).
   - **PivotTable Options** → **For empty cells show: `0`**. **Design** → **Tabular Form**, **Grand Totals: On for Columns Only**, **Pivot Style Medium 2** + **Home** → **Borders** → **All Borders**.
   - **Page Layout** → Landscape, 1 page wide × 1 page tall. Add 3 non-printing macro buttons below KPI card.
4. **Exact Slicers Added**:
   - `Month` (2 cols) and `Year` (1 col) — lets Finance view daily kitchen bills for any month/year while keeping the `Meal Cost Per Head` KPI updated.
5. **PivotTable Output Preview (Exact Headers & Top 5 Output Rows — Aug 2026)**:
   | Date | VEG/N VEG | GROCERY | Total |
   | :--- | ---: | ---: | ---: |
   | `31-08-26` | 17125 | 0 | 17125 |
   | `30-08-26` | 360 | 0 | 360 |
   | `28-08-26` | 900 | 0 | 900 |
   | `26-08-26` | 800 | 0 | 800 |
   | `25-08-26` | 0 | 5352 | 5352 |
   *(Grand Total: `VEG/N VEG = 30735 | GROCERY = 29598 | Total = 60333`)*
6. **Column-by-Column Description**:
   - `Date`: Purchase date in `dd-mm-yy` format, sorted descending so recent bills appear first.
   - `VEG/N VEG`: Daily perishable food purchase amount (`30,735` total).
   - `GROCERY`: Daily dry-ration/staple purchase amount (`29,598` total).
   - `Total`: Daily combined kitchen expenditure (`60,333` total).

---

### Sheet 5: `Summary Monthly Expense`

1. **Sheet Header & Top KPI Bar Formulas / Totals**:
   - `A1` (`MFG - ...`), `E1` (`Grocery - ...`), `H1` (`Last Run on - ...`). (No side KPI box—the PivotTable itself serves as the annual executive scorecard.)
2. **Reason from Main Input Data Why This PivotTable Is Created**:
   - Senior management needs a 12-month trend view (`Jan`–`Dec`) comparing canteen volume (`Meal Count`), total spend (`Total Exp`), and unit inflation (`Meal Cost Per Head`) across the entire year on one compact table.
3. **Step-by-Step GUI PivotTable Build & Visual Formatting**:
   - **Insert** → **PivotTable** → **From Data Model** at `Summary Monthly Expense!$A$2`.
   - Drag `Summary_Monthly[Year]` and `Summary_Monthly[Month]` to **Rows**; `Summary Meal Count` (`Meal Count`, format `0`), `Summary Total Exp` (`Total Exp`, custom format `"INR "#,##0`), and `Summary Meal Cost Per Head` (`Meal Cost Per Head`, format `0.00`) to **Values**.
   - **Design** → **Tabular Form**, **Repeat All Item Labels**, **Subtotals OFF**, **Grand Totals: Off for Rows and Columns**, **Pivot Style Medium 15** (charcoal/black header), uncheck **Row Headers**.
   - Sort `Month` chronologically (`Jan`–`Dec`). Select `A3:E20` → **Conditional Formatting** → **Use a formula**: `=AND($E3>=37, $A3<>"")`, Bold font, uncheck **Stop If True**.
   - **Page Layout** → Landscape, 1 page wide × 1 page tall. Place 3 non-printing macro buttons below the `Year` slicer.
4. **Exact Slicers Added**:
   - `Year` (1 col: `2024`, `2025`, `2026`, selected `2026`) — switches the annual trend scorecard between years cleanly without showing empty future years.
5. **PivotTable Output Preview (Exact Headers & Top 5 Output Rows — 2026)**:
   | Year | Month | Meal Count | Total Exp | Meal Cost Per Head |
   | ---: | :--- | ---: | ---: | ---: |
   | 2026 | `Jan` | 1510 | INR 46,211 | 30.60 |
   | 2026 | `Feb` | 1417 | INR 44,770 | 31.59 |
   | 2026 | `Mar` | 1532 | INR 49,334 | 32.20 |
   | 2026 | `Apr` | 1459 | INR 53,383 | 36.59 |
   | 2026 | `May` | 1591 | INR 54,460 | 34.23 |
   *(Through `Aug: 1607 | INR 60,333 | 37.54` ... `Nov: 1504 | INR 57,013 | 37.91` ... `Dec: 734 | INR 0 | 0.00`)*
6. **Column-by-Column Description**:
   - `Year`: Calendar year (`2026`) repeated for clean row reading.
   - `Month`: Chronological 3-letter month (`Jan`–`Dec`) for seasonal comparison.
   - `Meal Count`: Total KDPA meals served that month (`1,510` in Jan, `1,607` in Aug, `734` in Dec).
   - `Total Exp`: Total monthly kitchen spend formatted in `INR` (`INR 46,211` in Jan, `INR 60,333` in Aug, `INR 0` in Dec before grocery upload).
   - `Meal Cost Per Head`: Unit cost per meal (`Total Exp ÷ Meal Count`), allowing management to track food cost inflation from `30.60` (Jan) to `39.00` (Oct).
