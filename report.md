# Meal Report — Complete A-to-Z Beginner Manual (Pure Excel Menus, Zero M-Code)

Welcome! This manual is written for anyone with **basic Excel skills** (typing formulas, changing cell colors, adjusting column widths) and **zero prior knowledge of Power Query, Power Pivot, or VBA**.

If you follow every click from **Part 1 to Part 5**, you will build the exact **`Output\Meal Report.xlsm`** workbook from scratch, matching all 5 reference PDFs.

---

## Part 1: Plain-English Overview of Your Input Files

Inside your `Meal Report` folder, you have three input folders:

1. **`1.INPUT - MFG\`** *(21 monthly Excel files, e.g., `202504 MEAL REPORT - NORMAL.xlsx` through `MEAL REPORT - NORMAL.xlsx`)*
   - Every time an employee eats at the canteen, the ERP system saves one row inside **`Sheet0`**.
   - **`Information`** holds the timestamp of when the report was downloaded (`Report generated at`).
   - **`Filters`** records the ERP filters used (`Site Code = SMJ_KDP,SMJ_AMTA,SMJ_BRLI`).
   - **What each column in `Sheet0` means:**
     - `Site Code`: Plant name (`SMJ_KDP` = Kadapara, `SMJ_AMTA` = Amta, `SMJ_BRLI` = Borali).
     - `Start Date`, `End Date`, `Date`: Date the meal was served.
     - `Job Order Code`, `Job Card No`: Daily meal job reference numbers.
     - `Finished Item Code`: Always `MEAL`.
     - `Finished Item qty`: Meals taken (`1`, `2`, etc.; a few typing errors like `1.002` or `2.02` need rounding down).
     - `Operator Code`, `Operator Desc`: Employee ID (e.g., `E0013`) and Employee Name (e.g., `ASHOK KUMAR DAS`).
     - `Detail_Remarks`: Holds the actual worker's name when temporary workers eat under the shared ID `E0154` (`NEWEMPLOYEE KADAPARA`).

2. **`2. INPUT ATTENDANCE\ATTENDANCE SHEET HRMS PQ - 5.xlsx`** *(Employee Master — 583 employees)*
   - Lists every employee's HR `Code` (matches `Operator Code`), HR `Site` (e.g., `NBKS`, `SMJ_KDP_U2`, `SMJ_KDP_U3`), `Department` (`KOFFICE`, `TLROOM`, `MISC`, etc.), `Name`, `Employee Status`, `Designation Name`, and `Reporting Head`.
   - **`Sheet0` in `1.INPUT - MFG` does NOT have `Department`**, so we look it up from this file.

3. **`3.INPUT GROCERY - KDPA\Meal Details Kdpa.xlsx`** *(Kitchen Daily Expense)*
   - **`Data_New`** sheet records daily kitchen spending in INR: `DATE`, `VEG/N VEG ` (perishables — note the trailing space in the header), `GROCERY` (dry staples), and `Total`.

---

## Part 2: Preparing & Loading Data Using Pure Excel Menus (Step-by-Step)

### Step 2.1: Create the Workbook and Staging Tab
1. Open a blank Excel workbook.
2. Click **File** → **Save As** → browse to your `Output\` folder → name it **`Meal Report`** → change **Save as type** to **`Excel Macro-Enabled Workbook (*.xlsm)`** → click **Save**.
3. Double-click the `Sheet1` tab at the bottom and rename it to **`Data_Staging`**.

---

### Step 2.2: Load the Employee Master (`PQ_Attendance_Master`)
1. Go to the **Data** tab on the Ribbon → **Get Data** → **From File** → **From Excel Workbook**.
2. Open `2. INPUT ATTENDANCE\ATTENDANCE SHEET HRMS PQ - 5.xlsx`.
3. In the Navigator window, click **`Sheet0`** → click **Transform Data** (bottom right).
4. Inside Power Query Editor:
   - Click **Home** → **Choose Columns** → **Choose Columns**.
   - Uncheck *(Select All Columns)*, then check **only** these 9 columns: `Code`, `Site`, `Department`, `Name`, `Employee Status`, `Designation Name`, `Department Desc`, `Employee Category`, `Reporting Head` → click **OK**.
   - Click the dropdown arrow on **`Code`** → **Remove Empty**.
   - Right-click the **`Code`** column header → **Remove Duplicates**.
   - Select all 9 columns (`Ctrl + A`) → **Transform** tab → **Format** → **Trim**.
5. Click **Home** → **Close & Load** (click the bottom arrow) → **Close & Load To...**
6. Choose **Only Create Connection** → click **OK**.
7. In the right-hand **Queries & Connections** pane, right-click `Sheet0` → **Rename** → type **`PQ_Attendance_Master`**.

---

### Step 2.3: Combine & Clean All 21 Meal Files (`PQ_MFG_Master`)
1. Click **Data** → **Get Data** → **From File** → **From Folder**.
2. Browse to **`1.INPUT - MFG`** → click **Open**.
3. In the file preview window, click **Combine** (dropdown) → **Combine & Transform Data**.
4. In the Combine Files window, click **`Sheet0`** → click **OK**.
5. Inside Power Query Editor:
   - Right-click the first column (`Source.Name`) → **Remove**.
   - Click the filter arrow on **`Site Code`** → uncheck `(null)`, `(blank)`, and `Grand Total` → click **OK**.
   - Hold `Ctrl` and select **`Start Date`**, **`End Date`**, and **`Date`** → **Home** → **Data Type** → **Date**.
   - Click **`Finished Item qty`** → **Home** → **Data Type** → **Decimal Number**.
   - Fix decimal typos: with **`Finished Item qty`** still selected, click **Add Column** tab → **Rounding** → **Round Down**. Rename this new column to **`Meal_Count`** and set its Data Type to **Whole Number** (`123`).
   - Select all text columns (`Site Code`, `Job Order Code`, `Job Card No`, `Finished Item Code`, `Operator Code`, `Operator Desc`, `Detail_Remarks`) → **Transform** → **Format** → **Trim**.
   - Click **`Detail_Remarks`** → **Transform** → **Replace Values** → leave *Value To Find* as `null`, leave *Replace With* blank → click **OK**.
   - Remove accidental double-punches: hold `Ctrl` and click these 5 column headers in order: **`Site Code`**, **`Date`**, **`Operator Code`**, **`Finished Item qty`**, **`Detail_Remarks`** → click **Home** → **Remove Rows** → **Remove Duplicates**.
6. Click **Home** → **Close & Load** → **Close & Load To...** → choose **Only Create Connection** → click **OK**.
7. Rename this query to **`PQ_MFG_Master`**.

---

### Step 2.4: Create Kadapara Meal Table (`Fact_Meal_KDPA`)
1. In the **Queries & Connections** pane, right-click **`PQ_MFG_Master`** → **Reference**.
2. Rename the new query to **`Fact_Meal_KDPA`**.
3. Click the filter arrow on **`Site Code`** → uncheck everything except **`SMJ_KDP`** → click **OK**.
4. Join `Department` and HR `Site` from Attendance:
   - Click **Home** → **Merge Queries**.
   - In the bottom dropdown, choose **`PQ_Attendance_Master`**.
   - Click **`Operator Code`** in the top table, then click **`Code`** in the bottom table.
   - Leave *Join Kind* as **Left Outer** → click **OK**.
   - Click the double-arrow expand icon (`↔`) on the new **`PQ_Attendance_Master`** column header.
   - Uncheck *(Select All Columns)*, check **`Site`** and **`Department`**, and **uncheck** *Use original column name as prefix* → click **OK**.
5. Click **Home** → **Choose Columns** → keep only: `Site Code`, `Site`, `Department`, `Operator Code`, `Operator Desc`, `Date`, `Detail_Remarks`, `Meal_Count` → **OK**.
6. Click **Home** → **Close & Load** → **Close & Load To...**:
   - Select **Table**
   - Select **Existing worksheet**: **`=Data_Staging!$F$1`**
   - **Check** **`Add this data to the Data Model`** → click **OK**.

---

### Step 2.5: Create Temporary/New Employee Meal Table (`Fact_New_Employee`)
1. In **Queries & Connections**, right-click **`Fact_Meal_KDPA`** → **Reference**.
2. Rename it to **`Fact_New_Employee`**.
3. Click the filter arrow on **`Operator Code`** → select only **`E0154`** → **OK**.
4. Click the filter arrow on **`Detail_Remarks`** → **Text Filters** → **Does Not Equal** → leave blank → **OK** (removes rows with empty remarks).
5. Click **Home** → **Choose Columns** → keep: `Site`, `Operator Desc`, `Detail_Remarks`, `Date`, `Meal_Count` → **OK**.
6. **Close & Load To...** → **Table** → **Existing worksheet**: **`=Data_Staging!$Q$1`** → **Check** **`Add this data to the Data Model`** → **OK**.

---

### Step 2.6: Create Daily Kitchen Expense Table (`Fact_Grocery`)
1. Click **Data** → **Get Data** → **From File** → **From Excel Workbook** → open `3.INPUT GROCERY - KDPA\Meal Details Kdpa.xlsx`.
2. Select **`Data_New`** → click **Transform Data**. Rename query to **`Fact_Grocery`**.
3. Click **Home** → **Choose Columns** → keep only `DATE`, `VEG/N VEG `, `GROCERY`, `Total` (removes blank columns `E:J`).
4. Double-click `DATE` header → rename to **`Date`**. Double-click `VEG/N VEG ` → remove the trailing space so it is **`VEG/N VEG`**.
5. Set `Date` to **Date** type; set `VEG/N VEG`, `GROCERY`, and `Total` to **Decimal Number**.
6. Filter out empty/future rows: click the filter arrow on **`Total`** → **Number Filters** → **Greater Than** → `0` → **OK** (and uncheck `null`).
7. Hold `Ctrl` and select **`VEG/N VEG`** and **`GROCERY`** → **Transform** → **Replace Values** → *Value To Find*: `null`, *Replace With*: `0` → **OK**.
8. **Close & Load To...** → **Table** → **Existing worksheet**: **`=Data_Staging!$Z$1`** → **Check** **`Add this data to the Data Model`** → **OK**.

---

### Step 2.7: Create the Calendar Dimension Table (`Dim_Date`) Using Excel Formulas + `Ctrl + T`
1. Go to **`Data_Staging`** sheet and click cell **`AH1`**.
2. Type these 6 headers in **`AH1:AM1`**:
   - `AH1`: `Date` | `AI1`: `Year` | `AJ1`: `MonthNum` | `AK1`: `Month` | `AL1`: `Day` | `AM1`: `DayName`
3. In **`AH2`**, type `01-01-2023`. In **`AH3`**, type `=AH2+1`. Copy `AH3` down to row `4384` (which ends at `31-12-2034`).
4. Type these Excel formulas in row 2 and double-click the fill handle to copy down to row `4384`:
   - `AI2` (`Year`): `=YEAR(AH2)`
   - `AJ2` (`MonthNum`): `=MONTH(AH2)`
   - `AK2` (`Month`): `=LEFT(TEXT(AH2,"mmm"),3)` *(so September becomes `Sep` instead of `Sept`)*
   - `AL2` (`Day`): `=DAY(AH2)`
   - `AM2` (`DayName`): `=LEFT(TEXT(AH2,"ddd"),2)` *(gives `Su, Mo, Tu, We, Th, Fr, Sa`)*
5. Click inside `AH1:AM4384`, press **`Ctrl + T`**, check *My table has headers*, click **OK**.
6. On the **Table Design** tab (far left), change **Table Name** to **`Dim_Date`**.
7. Click the **Power Pivot** tab on the Ribbon → click **Add to Data Model**.

---

### Step 2.8: Create Monthly Summary Table (`Summary_Monthly`)
1. In **Queries & Connections**, right-click `Fact_Meal_KDPA` → **Reference** → rename to `Temp_Meals_Monthly`:
   - Click `Date` → **Add Column** → **Date** → **Year** → **Year** (`Year`).
   - Click `Date` → **Add Column** → **Date** → **Month** → **Name of Month** → **Transform** → **Extract** → **First Characters** → `3` (`Month`).
   - **Home** → **Group By** → **Advanced** → group by `Year` and `Month` → New column **`Meal_Count`**, Operation: **Sum**, Column: `Meal_Count` → **OK**. Close & Load To **Only Create Connection**.
2. Right-click `Fact_Grocery` → **Reference** → rename to `Temp_Groc_Monthly`:
   - Add `Year` and 3-letter `Month` the exact same way, then **Group By** `Year` and `Month` → Sum of `Total` named **`Total_Exp`**. Close & Load To **Only Create Connection**.
3. Click **Data** → **Get Data** → **Combine Queries** → **Merge**:
   - Top table: `Temp_Meals_Monthly` (select `Year`, then `Ctrl`-click `Month`).
   - Bottom table: `Temp_Groc_Monthly` (select `Year`, then `Ctrl`-click `Month`).
   - Join Kind: **Full Outer (all rows from both)** → **OK**.
   - Expand `Temp_Groc_Monthly` (`Year`, `Month`, `Total_Exp`), merge `Year` & `Month` if null (using **Add Column** → **Conditional Column**: if `Year` is `null` then `G_Year` else `Year`), replace `null` with `0` in `Meal_Count` and `Total_Exp`, keep `Year`, `Month`, `Meal_Count`, `Total_Exp`.
   - Rename to **`Summary_Monthly`** → **Close & Load To...** → **Table** on **`Data_Staging!$AQ$1`** + **Check** **`Add this data to the Data Model`**.

---

### Step 2.9: Create the Metadata Timestamp Table (`tbl_Metadata`) & Hide `Data_Staging`
1. On **`Data_Staging`**, in **`A1:B4`**, create a 3-row metadata table (`Key` in `A1`, `Value` in `B1`):
   - Row 2: `A2` = `MFG_Generated_At` | `B2` = `16-Dec-2026 10:01 AM` *(auto-updated via `PQ_Metadata` from the latest file's `Information` sheet)*
   - Row 3: `A3` = `Grocery_Modified_At` | `B3` = `07-12-26 20:07`
   - Row 4: `A4` = `Attendance_Generated_At` | `B4` = `22-Dec-2026 03:15 PM`
2. Select `A1:B4` → press **`Ctrl + T`** → name the table **`tbl_Metadata`**.
3. Right-click the **`Data_Staging`** sheet tab at the bottom → click **Hide**.

---

## Part 3: Power Pivot Diagram View & DAX Measures (Pure GUI)

1. Click **Power Pivot** tab → **Manage** (opens the Power Pivot window).
2. Click **Home** → **View** → **Diagram View** (top right).
3. **Drag and drop** to connect dates:
   - Drag `Date` from `Dim_Date` and drop onto `Date` in `Fact_Meal_KDPA`.
   - Drag `Date` from `Dim_Date` and drop onto `Date` in `Fact_New_Employee`.
   - Drag `Date` from `Dim_Date` and drop onto `Date` in `Fact_Grocery`.
   *(Each line shows `1` next to `Dim_Date` and `*` next to the Fact table.)*
4. Switch back to **Data View** (top right) → click **`Dim_Date`** tab at bottom:
   - Click the **`Month`** column → **Home** → **Sort by Column** → **Sort by Column** → choose **`MonthNum`** → **OK**. *(This makes `Jan, Feb, Mar, ..., Dec` sort chronologically in every PivotTable and Slicer!)*
5. Close the Power Pivot window. Back in Excel, click **Power Pivot** → **Measures** → **New Measure...** and add each measure one by one:

| Table Name | Measure Name | Formula (Paste into Formula box) | Formatting Category |
| :--- | :--- | :--- | :--- |
| `Fact_Meal_KDPA` | `Meal Count` | `=SUM(Fact_Meal_KDPA[Meal_Count])` | Number → Whole Number (`0` decimals) |
| `Fact_Grocery` | `Veg_NonVeg_Exp` | `=SUM(Fact_Grocery[VEG/N VEG])` | Number → Whole Number (`0` decimals) |
| `Fact_Grocery` | `Grocery_Exp` | `=SUM(Fact_Grocery[GROCERY])` | Number → Whole Number (`0` decimals) |
| `Fact_Grocery` | `Total Exp` | `=SUM(Fact_Grocery[Total])` | Number → Whole Number, Use 1000 separator |
| `Fact_Meal_KDPA` | `Meal Cost Per Head` | `=DIVIDE([Total Exp], CALCULATE([Meal Count], ALL(Fact_Meal_KDPA[Site Code]), ALL(Fact_Meal_KDPA[Site]), ALL(Fact_Meal_KDPA[Department]), ALL(Fact_Meal_KDPA[Operator Code]), ALL(Fact_Meal_KDPA[Operator Desc]), ALL(Fact_Meal_KDPA[Detail_Remarks])), 0)` | Number → Decimal (`2` decimals) |
| `Fact_Meal_KDPA` | `Recovery` | `=IF(NOT(ISBLANK([Meal Count])), [Meal Count] * [Meal Cost Per Head])` | Number → Whole Number (`0` decimals) |
| `Fact_New_Employee` | `New Emp Meal Count` | `=SUM(Fact_New_Employee[Meal_Count])` | Number → Whole Number (`0` decimals) |
| `Fact_New_Employee` | `New Emp Recovery` | `=IF(NOT(ISBLANK([New Emp Meal Count])), [New Emp Meal Count] * [Meal Cost Per Head])` | Number → Whole Number (`0` decimals) |
| `Summary_Monthly` | `Summary Meal Count` | `=SUM(Summary_Monthly[Meal_Count])` | Number → Whole Number (`0` decimals) |
| `Summary_Monthly` | `Summary Total Exp` | `=SUM(Summary_Monthly[Total_Exp])` | Number → Whole Number, Use 1000 separator |
| `Summary_Monthly` | `Summary Meal Cost Per Head` | `=DIVIDE([Summary Total Exp], [Summary Meal Count], 0)` | Number → Decimal (`2` decimals) |

---

## Part 4: Setting Up the 3 Navigation & PDF Macro Buttons

Before building the 5 sheets, add the 3 macros once so every sheet's buttons work immediately:

1. If you don't see the **Developer** tab on the Ribbon: right-click anywhere on the Ribbon → **Customize the Ribbon...** → check **`Developer`** on the right → **OK**.
2. Press **`Alt + F11`** to open the VBA Editor.
3. Click **Insert** → **Module**.
4. Paste this code into the white code window:
   ```vb
   Option Explicit

   Public Sub Btn_PageUp()
       On Error Resume Next
       ActiveWindow.LargeScroll Up:=1
   End Sub

   Public Sub Btn_PageDown()
       On Error Resume Next
       ActiveWindow.LargeScroll Down:=1
   End Sub

   Public Sub Btn_DownloadPDF()
       On Error GoTo ErrHandler
       Dim defaultName As String
       Dim savePath As Variant
       defaultName = ThisWorkbook.Path & "\" & ActiveSheet.Name & "_" & Format(Now, "yyyymmdd_hhmm") & ".pdf"
       savePath = Application.GetSaveAsFilename( _
           InitialFileName:=defaultName, _
           FileFilter:="PDF Files (*.pdf), *.pdf", _
           Title:="Save " & ActiveSheet.Name & " as PDF")
       If VarType(savePath) = vbBoolean Then Exit Sub
       ActiveSheet.ExportAsFixedFormat _
           Type:=xlTypePDF, _
           Filename:=CStr(savePath), _
           Quality:=xlQualityStandard, _
           IncludeDocProperties:=True, _
           IgnorePrintAreas:=False, _
           OpenAfterPublish:=True
       Exit Sub
   ErrHandler:
       MsgBox "Could not export PDF: " & Err.Description, vbExclamation, "Download PDF"
   End Sub
   ```
5. Close the VBA Editor (`Alt + Q`).
6. **How to draw the 3 buttons on ANY sheet** *(you will repeat this at the end of each sheet below)*:
   - Click **Developer** → **Insert** → under **Form Controls**, click **Button** (top-left icon).
   - Draw 3 small buttons side-by-side (`width ~78 pt, height ~22 pt`) below/beside the slicers:
     1. Draw Button 1 → select **`Btn_PageUp`** → **OK** → right-click text → edit caption to **`Page Up`**.
     2. Draw Button 2 → select **`Btn_PageDown`** → **OK** → edit caption to **`Page Down`**.
     3. Draw Button 3 → select **`Btn_DownloadPDF`** → **OK** → edit caption to **`Download a PDF`**.
   - **Important (keep PDFs clean!):** Hold `Ctrl` and click all 3 buttons → right-click one → **Format Control...** → **Properties** tab → **uncheck `Print object`** → **OK**. Now the buttons stay clickable on screen, and **never print** onto PDFs!

---

## Part 5: Complete A-to-Z Build Guide for Each of the 5 Report Sheets

> **Tip:** Create all 5 blank tabs first in this exact order before `Data_Staging`:
> 1. `Employee Attendance`
> 2. `KDPA Employee Recovery`
> 3. `KDPA New Employee Recovery`
> 4. `Monthly Expense`
> 5. `Summary Monthly Expense`

---

### Sheet 1: `Employee Attendance` (Detailed A-to-Z Walkthrough)

#### 1.1 Why This Sheet Is Created
From `1.INPUT - MFG`, we have 26,218 KDPA meal punches across 21 months. Management needs a single **1-to-31 daily calendar grid** for the selected month showing each employee's Department, ID, Name, daily meal count (`0`, `1`, `2`), weekday (`Sa`, `Su`, `Mo`...), and monthly total (`1,607` in Aug 2026) so supervisors can verify attendance and catch double meals.

#### 1.2 Step-by-Step: Insert & Configure the PivotTable (`A2`)
1. Click cell **`A2`** on the **`Employee Attendance`** sheet.
2. Click **Insert** → **PivotTable** → **From Data Model** → verify Existing Worksheet = `='Employee Attendance'!$A$2` → click **OK**.
3. In the **PivotTable Fields** pane on the right, expand the tables and drag fields into the 4 bottom boxes **exactly like this**:

   | PivotTable Box | Source Table | Exact Field to Drag |
   | :--- | :--- | :--- |
   | **Rows** *(top to bottom)* | `Fact_Meal_KDPA` | 1. **`Department`**<br>2. **`Operator Code`**<br>3. **`Operator Desc`** |
   | **Columns** *(top to bottom)* | `Dim_Date` | 1. **`Day`**<br>2. **`DayName`** |
   | **Values** | `Fact_Meal_KDPA` | **`Meal Count`** *(fx measure)* |
   | **Filters** | *(leave empty)* | *(controlled via Slicers below!)* |

4. **Make it look clean and visible (exact formatting clicks):**
   - Click anywhere inside the PivotTable → go to the **Design** tab on the Ribbon:
     - **Report Layout** → **Show in Tabular Form**.
     - **Report Layout** → **Repeat All Item Labels** *(repeats `KOFFICE`, `MISC`, `TLROOM` on every row)*.
     - **Subtotals** → **Do Not Show Subtotals** *(removes clutter subtotal rows/columns between every department and day)*.
     - **Grand Totals** → **On for Rows and Columns**.
     - In **PivotTable Styles**, click the gallery and pick **Pivot Style Medium 2** (dark blue header, clean rows).
     - In **PivotTable Style Options** (left of Design tab), **uncheck `Row Headers`** *(turns columns A:C from dark blue fill into clean white/gray text so employee names are super easy to read!)*, and keep **`Column Headers`**, **`Banded Rows`** checked.
   - Click cell `A2` (`Meal Count` header), type a single space **` `**, and press `Enter` so the top-left corner of the dark blue banner looks spotless.
   - Click the cell that says **`Grand Total`** in column **`AI`** (row 3) and type **`Total`**.
   - Right-click any number inside the PivotTable → **PivotTable Options...**:
     - On **Layout & Format** tab: check **`For empty cells show:`** and type **`0`**.
     - On **Display** tab: keep **`Display field captions and filter drop downs`** checked (so `Department`, `Operator Code`, `Operator Desc` headers show cleanly on row 4!).
     - Click **OK**.
   - Right-click any number inside the PivotTable → **Number Format...** → **Number** → Decimal places: **`0`** → **OK**.

5. **Set exact column widths so all 31 days fit onto ONE page (no `###` clipping!):**
   - Column `A` (`Department`): right-click header `A` → **Column Width** → **`12`**.
   - Column `B` (`Operator Code`): **Column Width** → **`13`**.
   - Column `C` (`Operator Desc`): **Column Width** → **`28`**.
   - Select columns `D` through `AH` (days `1` to `31`): right-click → **Column Width** → **`3.3`**.
   - Column `AI` (`Total`): **Column Width** → **`5.5`**.
   - Column `AJ` (blank spacer between PivotTable and KPI card): **Column Width** → **`2`**.
   - Columns `AK`, `AL`, `AM` (KPI Card & Slicers): `AK = 11`, `AL = 11`, `AM = 16`.

#### 1.3 Step-by-Step: Insert & Sync the 4 Slicers (Required BEFORE KPI Formulas!)
1. Click inside the PivotTable → **PivotTable Analyze** tab → **Insert Slicer**.
2. Check these 4 fields (expand **`Dim_Date`** and **`Fact_Meal_KDPA`**):
   - From `Dim_Date`: **`Month`**, **`Year`**
   - From `Fact_Meal_KDPA`: **`Department`**, **`Operator Desc`**
   - Click **OK**.
3. **CRITICAL — Set exact formula names on `Month` and `Year` slicers so KPI formulas work:**
   - Click the **`Month`** slicer → **Slicer** tab → **Slicer Settings** → set **`Name to use in formulas:`** to **`Slicer_Month`** → **OK**.
   - Click the **`Year`** slicer → **Slicer** tab → **Slicer Settings** → set **`Name to use in formulas:`** to **`Slicer_Year`** → **OK**.
4. **Filter the workbook to `Aug` and `2026`:**
   - On the **`Month`** slicer, click **`Aug`**.
   - On the **`Year`** slicer, click **`2026`**.
5. **Arrange the 4 slicers neatly to the right of column `AJ` (`AK6` downwards):**
   - **`Month`** slicer: Click it → **Slicer** tab → **Columns = `2`**, Width = `115`, Height = `165` → place at `AK7`.
   - **`Year`** slicer: **Columns = `2`**, Width = `115`, Height = `165` → place beside Month at `AL7`.
   - **`Department`** slicer: **Columns = `3`**, Width = `237`, Height = `155` → place right below Month/Year.
   - **`Operator Desc`** slicer: **Columns = `2`**, Width = `237`, Height = `220` → place right below Department.

#### 1.4 Step-by-Step: Build the Row 1 Metadata Bar & Top-Right KPI Card
1. **Row 1 Metadata Header** (set **Row 1 Height = `18`**, **Font = Calibri 9pt Bold**):
   - Cell **`A1`**: `="MFG - Report generated at " & INDEX(tbl_Metadata[Value], MATCH("MFG_Generated_At", tbl_Metadata[Key], 0))`
   - Cell **`N1`**: `="Grocery - " & INDEX(tbl_Metadata[Value], MATCH("Grocery_Modified_At", tbl_Metadata[Key], 0))`
   - Cell **`V1`**: `="Last Run on - " & TEXT(NOW(), "dd-mm-yy hh:mm")` → change font color to **Purple** (`#7030A0`).
   - Cell **`AP1`**: `=IF(CUBESETCOUNT(Slicer_Month)=1,CUBERANKEDMEMBER("ThisWorkbookDataModel",Slicer_Month,1),"All")&"'"&IF(CUBESETCOUNT(Slicer_Year)=1,CUBERANKEDMEMBER("ThisWorkbookDataModel",Slicer_Year,1),"All")` → **Align Right**.
2. **KPI Card in `AK2:AM5`** (select `AK2:AM5`, set **Font = Calibri 9pt Bold White**):
   - **Row 2 headers** (Fill: Dark Teal-Navy `#205076`):
     - `AK2`: `Month` | `AL2`: `Year` | `AM2`: `Meal Cost Per Head`
   - **Row 3 formulas** (Fill: Deep Navy `#16365C`):
     - `AK3`: `=IF(CUBESETCOUNT(Slicer_Month)=1,CUBERANKEDMEMBER("ThisWorkbookDataModel",Slicer_Month,1),"All")` → shows **`Aug`**
     - `AL3`: `=IF(CUBESETCOUNT(Slicer_Year)=1,CUBERANKEDMEMBER("ThisWorkbookDataModel",Slicer_Year,1),"All")` → shows **`2026`**
     - `AM3`: `=CUBEVALUE("ThisWorkbookDataModel","[Measures].[Meal Cost Per Head]",Slicer_Month,Slicer_Year)` → press `Ctrl + 1` → **Custom** → `"INR "#,##0.00` → shows **`INR 37.54`**
   - **Row 4 headers** (Fill: Dark Teal-Navy `#205076`):
     - `AK4`: `Total Meal` | `AL4`: `Meal Count`
   - **Row 5 formulas** (Fill: Deep Navy `#16365C`):
     - `AK5`: `=CUBEVALUE("ThisWorkbookDataModel","[Measures].[Total Exp]",Slicer_Month,Slicer_Year)` → press `Ctrl + 1` → **Custom** → `"INR "#,##0` → shows **`INR 60,333`**
     - `AL5`: `=CUBEVALUE("ThisWorkbookDataModel","[Measures].[Meal Count]",Slicer_Month,Slicer_Year)` → press `Ctrl + 1` → **Custom** → `0` → shows **`1607`**

#### 1.5 Conditional Formatting, Macro Buttons & Page Setup
1. **Conditional Formatting:** Select `A4:AI150` starting from **`A4`** → **Home** → **Conditional Formatting** → **New Rule** → **Use a formula**:
   - Formula (anchored on `A4`): `=AND($AI4>=45, $A4<>"Total", $A4<>"")`
   - **Format...** → **Fill** → soft light tint → **OK** → **OK**.
   - **Manage Rules** → **uncheck `Stop If True`** → **OK**.
2. **Macro Buttons:** Below the `Operator Desc` slicer (around `AK44`), insert the 3 non-printing buttons (**`Page Up`**, **`Page Down`**, **`Download a PDF`**) as taught in Part 4.
3. **Page Setup:** **Page Layout** tab → **Orientation: Landscape** → **Size: A4** → **Margins: Narrow** → **Scale to Fit: Width = `1 page`, Height = `1 page`**.

#### 1.6 Output Preview (Exact Headers & Top 5 Output Rows — Aug 2026)
| Department | Operator Code | Operator Desc | 1 (Sa) | 2 (Su) | 3 (Mo) | 4 (Tu) | 5 (We) | ... | 31 (Mo) | Total |
| :--- | :--- | :--- | ---: | ---: | ---: | ---: | ---: | ---: | ---: | ---: |
| `BOFFICE` | `E0172` | `TANMAY SEN` | 0 | 0 | 0 | 0 | 0 | ... | 0 | 1 |
| `KOFFICE` | `E0013` | `ASHOK KUMAR DAS` | 1 | 0 | 0 | 1 | 1 | ... | 0 | 17 |
| `KOFFICE` | `E0031` | `JOYDEV SADHUKHAN` | 1 | 0 | 1 | 1 | 1 | ... | 1 | 24 |
| `KOFFICE` | `E0042` | `PRAHLLAD DAS` | 1 | 0 | 1 | 1 | 1 | ... | 1 | 25 |
| `KOFFICE` | `E0154` | `NEWEMPLOYEE KADAPARA` | 1 | 2 | 2 | 2 | 2 | ... | 2 | 53 |
*(Bottom `Total` row: `50 | 29 | 62 | 67 | 69 | ... | 61 | 1607`)*

#### 1.7 Column-by-Column Description
- `Department`: Employee's HR department from Attendance Master (`BOFFICE`, `KOFFICE`, etc.).
- `Operator Code`: Unique HRMS employee ID (`E0172`, `E0013`, ...); prevents mixing up employees with identical names.
- `Operator Desc`: Employee name for supervisor readability.
- `1..31` + `Sa..Mo`: Day of month and 2-letter weekday; highlights daily and weekend canteen demand.
- `Total`: Row total per employee (used by Payroll/HR) and column total per day (`1,607` total meals in Aug 2026).

---

### Sheet 2: `KDPA Employee Recovery` (Detailed A-to-Z Walkthrough)

#### 2.1 Why This Sheet Is Created
Payroll needs a clean monthly deduction sheet showing how much INR to recover from each Kadapara (`SMJ_KDP`) employee (`Meal count × Meal Cost Per Head = Recovery`), reconciling exactly to the kitchen's monthly spend (`INR 60,333`).

#### 2.2 Step-by-Step: Insert & Configure the PivotTable (`A2`)
1. Click **`A2`** on **`KDPA Employee Recovery`** → **Insert** → **PivotTable** → **From Data Model** → **OK**.
2. Drag fields into the PivotTable Field List:
   - **Rows**: 1. `Fact_Meal_KDPA[Site Code]`, 2. `Fact_Meal_KDPA[Department]`, 3. `Fact_Meal_KDPA[Operator Code]`, 4. `Fact_Meal_KDPA[Operator Desc]`
   - **Values**: 1. `Meal Count` (click field → **Value Field Settings** → Custom Name: **`Meal count`**, **Number Format**: `0`), 2. `Recovery` (**Number Format**: `0`)
3. **Design & Formatting Clicks:**
   - **Design** → **Report Layout** → **Show in Tabular Form** + **Repeat All Item Labels**.
   - **Subtotals** → **Do Not Show Subtotals**.
   - **Grand Totals** → **On for Columns Only** *(bottom `Grand Total` row ON, no right-side row total)*.
   - **Pivot Style Medium 2** (keep `Row Headers` checked here so `Site Code` stands out in blue, matching the PDF!).
   - Set column widths: `A = 10`, `B = 12`, `C = 13`, `D = 28`, `E = 11`, `F = 11`, `G = 12`, `H = 12`, `I = 16`.

#### 2.3 Top Header, KPI Card, Slicers & Macro Buttons
1. **Row 1 Header:** `A1` = MFG formula, `E1` = Grocery formula, `G1` = Last Run formula (Purple), `K1` = `Aug'2026` formula.
2. **KPI Card (`G2:I5`):** Exact same 5 cells & formulas as Sheet 1 (`G2:I2` = `Month | Year | Meal Cost Per Head`, `G3:I3` = `Aug | 2026 | INR 37.54`, `G4:H4` = `Total Meal | Meal Count`, `G5:H5` = `INR 60,333 | 1607`).
3. **Sync Slicers (Do NOT create duplicate Month/Year slicers!):**
   - Go back to Sheet 1 (`Employee Attendance`) → click **`Month`** slicer → **Slicer** tab → **Report Connections** → check **`pt_EmpRecovery`** → **OK**. Copy (`Ctrl + C`) the `Month` slicer and paste (`Ctrl + V`) onto Sheet 2 below `G6` (set **Columns = `2`**, Width = `130`, Height = `165`).
   - Do the same for **`Year`** (**Columns = `1`**, Width = `105`, Height = `165`, placed in `H7`) and **`Department`** (**Columns = `1`**, Width = `135`, Height = `220`, placed in `I7`).
4. **Macro Buttons:** Place **`Page Up`**, **`Page Down`**, **`Download a PDF`** below the slicers at `G20` (`Print object` unchecked).
5. **Page Setup (2-page clean print):** **Landscape**, **A4**, **Width = `1 page`**, **Height = `Automatic`**, **Print Titles** → **Rows to repeat at top:** **`$1:$2`** (so the blue header repeats on Page 2!).

#### 2.4 Output Preview (Exact Headers & Top 5 Output Rows — Aug 2026)
| Site Code | Department | Operator Code | Operator Desc | Meal count | Recovery |
| :--- | :--- | :--- | :--- | ---: | ---: |
| `SMJ_KDP` | `BOFFICE` | `E0172` | `TANMAY SEN` | 1 | 38 |
| `SMJ_KDP` | `KOFFICE` | `E0013` | `ASHOK KUMAR DAS` | 17 | 638 |
| `SMJ_KDP` | `KOFFICE` | `E0031` | `JOYDEV SADHUKHAN` | 24 | 901 |
| `SMJ_KDP` | `KOFFICE` | `E0042` | `PRAHLLAD DAS` | 25 | 939 |
| `SMJ_KDP` | `KOFFICE` | `E0154` | `NEWEMPLOYEE KADAPARA` | 53 | 1990 |
*(Grand Total on Page 2: `1607` meals, `60333` Recovery)*

#### 2.5 Column-by-Column Description
- `Site Code`: ERP plant (`SMJ_KDP`) confirming Kadapara canteen scope.
- `Department`: Cost center for accounting/payroll allocation.
- `Operator Code`: Unique HRMS employee ID for payroll deduction matching.
- `Operator Desc`: Employee name.
- `Meal count`: Total meals taken in the month.
- `Recovery`: Monthly deduction (`Meal count × 37.54387...`), formatted to whole INR (`60,333` total).

---

### Sheet 3: `KDPA New Employee Recovery` (Detailed A-to-Z Walkthrough)

#### 3.1 Why This Sheet Is Created
On Sheet 2, `E0154 NEWEMPLOYEE KADAPARA` shows one combined total (`53` meals / `INR 1,990`). Because new/temporary workers share `E0154` with their real names stored in `Detail_Remarks`, HR needs this breakdown to charge each worker/contractor individually.

#### 3.2 Step-by-Step: Insert & Configure the PivotTable (`A2`)
1. Click **`A2`** on **`KDPA New Employee Recovery`** → **Insert** → **PivotTable** → **From Data Model** → **OK**.
2. Drag fields:
   - **Rows**: 1. `Fact_New_Employee[Site]`, 2. `Fact_New_Employee[Operator Desc]`, 3. `Fact_New_Employee[Detail_Remarks]`
   - **Values**: 1. `New Emp Meal Count` (Custom Name: **`Meal Count`**, Format: `0`), 2. `New Emp Recovery` (Custom Name: **`Recovery`**, Format: `0`)
3. **Design:** **Tabular Form**, **Repeat All Item Labels**, **Subtotals: Do Not Show**, **Grand Totals: On for Columns Only**, **Pivot Style Medium 2**.
4. **Column Widths:** `A = 8`, `B = 24`, `C = 24`, `D = 11`, `E = 11`, `F = 3`, `G = 12`, `H = 12`, `I = 16`, `J = 3`.

#### 3.3 Top Header, KPI Card, Slicers & Macro Buttons
1. **Row 1 Header:** `A1` = MFG formula, `D1` = Grocery formula, `G1` = Last Run formula (Purple), `M1` = `Aug'2026` formula.
2. **KPI Card (`G2:I5`):** Same 5 KPI cells (`Aug | 2026 | INR 37.54 | INR 60,333 | 1607`).
3. **Slicers:** Connect `Slicer_Month` and `Slicer_Year` to `pt_NewEmpRecovery` via **Report Connections**, then copy-paste both slicers into columns **`K:L`** (row 2, to the right of the KPI box: `Month` = 2 cols, `Year` = 1 col).
4. **Macro Buttons:** Place **`Page Up`**, **`Page Down`**, **`Download a PDF`** cleanly at **`G7`** (right below the KPI box, `Print object` unchecked).
5. **Page Setup:** **Landscape**, **A4**, **Width = `1 page`**, **Height = `1 page`**.

#### 3.4 Output Preview (Exact Headers & All Output Rows — Aug 2026)
| Site | Operator Desc | Detail_Remarks | Meal Count | Recovery |
| :--- | :--- | :--- | ---: | ---: |
| `NBKS` | `NEWEMPLOYEE KADAPARA` | `AMAL MISTRI` | 1 | 38 |
| `NBKS` | `NEWEMPLOYEE KADAPARA` | `TUSHAR KANTI JANA` | 51 | 1915 |
| `NBKS` | `NEWEMPLOYEE KADAPARA` | `WOOD MISTRI` | 1 | 38 |
| **Grand Total** | | | **53** | **1990** |

#### 3.5 Column-by-Column Description
- `Site`: HR payroll site (`NBKS`) from the Attendance Master for `E0154`.
- `Operator Desc`: Shared ERP bucket (`NEWEMPLOYEE KADAPARA`).
- `Detail_Remarks`: Individual temporary worker name recorded at the canteen.
- `Meal Count`: Meals taken by that temporary worker (`53` total).
- `Recovery`: INR recovery (`Meal Count × 37.54387...`, `1,990` total).

---

### Sheet 4: `Monthly Expense` (Detailed A-to-Z Walkthrough)

#### 4.1 Why This Sheet Is Created
Finance needs a date-by-date purchase ledger from `Data_New` showing daily `VEG/N VEG` vs `GROCERY` bills (sorted newest-first, hiding zero-purchase days) alongside the plant's monthly cost-per-head KPI.

#### 4.2 Step-by-Step: Insert & Configure the PivotTable (`A2`)
1. Click **`A2`** on **`Monthly Expense`** → **Insert** → **PivotTable** → **From Data Model** → **OK**.
2. Drag fields:
   - **Rows**: `Dim_Date[Date]`
   - **Values**: 1. `Veg_NonVeg_Exp` (Custom Name: **`VEG/N VEG`**, Format: `0`), 2. `Grocery_Exp` (Custom Name: **`GROCERY`**, Format: `0`), 3. `Total Exp` (Custom Name: **`Total`**, Format: `0`)
3. **Sort & Format:**
   - Click the filter arrow on `Date` (`A2`) → **Sort Newest to Oldest** (`31-08-26` at top!).
   - Right-click a date → **Number Format...** → **Custom** → **`dd-mm-yy`** → **OK**.
   - **Design** → **Tabular Form**, **Grand Totals: On for Columns Only**, **Pivot Style Medium 2**.
   - **PivotTable Options** → **For empty cells show: `0`**.
   - Select the PivotTable (`A2:D25`) → **Home** → **Borders** → **All Borders** (thin black border around every cell, matching the reference PDF!).
   - **Column Widths:** `A = 12`, `B = 12`, `C = 12`, `D = 10`, `E = 3`, `F = 14`, `G = 18`, `H = 3`.

#### 4.3 Top Header, KPI Card (`F2:G5`), Slicers & Macro Buttons
1. **Row 1 Header:** `A1` = MFG formula, `E1` = Grocery formula, `I1` = Last Run formula (Purple).
2. **KPI Card (`F2:G5`, 2-column layout matching PDF):**
   - `F2`: `Total Meal` | `G2`: `Year` (Dark Teal-Navy `#205076`, White Bold)
   - `F3`: `=CUBEVALUE("ThisWorkbookDataModel","[Measures].[Total Exp]",Slicer_Month,Slicer_Year)` (`"INR "#,##0`) | `G3`: `=IF(CUBESETCOUNT(Slicer_Year)=1,CUBERANKEDMEMBER("ThisWorkbookDataModel",Slicer_Year,1),"All")` (Deep Navy `#16365C`, White Bold)
   - `F4`: `Month` | `G4`: `Meal Cost Per Head` (Dark Teal-Navy `#205076`, White Bold)
   - `F5`: `=IF(CUBESETCOUNT(Slicer_Month)=1,CUBERANKEDMEMBER("ThisWorkbookDataModel",Slicer_Month,1),"All")` | `G5`: `=CUBEVALUE("ThisWorkbookDataModel","[Measures].[Meal Cost Per Head]",Slicer_Month,Slicer_Year)` (`"INR "#,##0.00`) (Deep Navy `#16365C`, White Bold)
3. **Slicers:** Connect `Slicer_Month` and `Slicer_Year` to `pt_MonthlyExpense` via **Report Connections**, and copy-paste them into **`I2:J12`** (`Month` = 2 cols, `Year` = 1 col).
4. **Macro Buttons:** Place **`Page Up`**, **`Page Down`**, **`Download a PDF`** at **`F7`** below the KPI box (`Print object` unchecked).
5. **Page Setup:** **Landscape**, **A4**, **Width = `1 page`**, **Height = `1 page`**.

#### 4.4 Output Preview (Exact Headers & Top 5 Output Rows — Aug 2026)
| Date | VEG/N VEG | GROCERY | Total |
| :--- | ---: | ---: | ---: |
| `31-08-26` | 17125 | 0 | 17125 |
| `30-08-26` | 360 | 0 | 360 |
| `28-08-26` | 900 | 0 | 900 |
| `26-08-26` | 800 | 0 | 800 |
| `25-08-26` | 0 | 5352 | 5352 |
*(Grand Total: `VEG/N VEG = 30735 | GROCERY = 29598 | Total = 60333`)*

#### 4.5 Column-by-Column Description
- `Date`: Expense date (`dd-mm-yy`), sorted descending so newest bills appear first.
- `VEG/N VEG`: Daily perishable items spend (`30,735` total in Aug 2026).
- `GROCERY`: Daily dry-ration spend (`29,598` total in Aug 2026).
- `Total`: Daily combined kitchen expenditure (`60,333` total).

---

### Sheet 5: `Summary Monthly Expense` (Detailed A-to-Z Walkthrough)

#### 5.1 Why This Sheet Is Created
Senior management wants a 12-month executive scorecard (`Jan`–`Dec`) for a selected year showing monthly meal count, total spend, and meal cost per head side-by-side to track cost trends over the year.

#### 5.2 Step-by-Step: Insert & Configure the PivotTable (`A2`)
1. Click **`A2`** on **`Summary Monthly Expense`** → **Insert** → **PivotTable** → **From Data Model** → **OK**.
2. Drag fields:
   - **Rows**: 1. `Summary_Monthly[Year]`, 2. `Summary_Monthly[Month]`
   - **Values**:
     1. `Summary Meal Count` → Custom Name: **`Meal Count`**, Number Format: `0`
     2. `Summary Total Exp` → Custom Name: **`Total Exp`**, Custom Number Format: **`"INR "#,##0`**
     3. `Summary Meal Cost Per Head` → Custom Name: **`Meal Cost Per Head`**, Number Format: **`0.00`**
3. **Design & Sorting Clicks:**
   - **Design** → **Tabular Form**, **Repeat All Item Labels**, **Subtotals: Do Not Show**, **Grand Totals: Off for Rows and Columns**.
   - **Pivot Style Medium 15** (charcoal/black header) and **uncheck `Row Headers`** so `2026` displays cleanly in black bold text.
   - Click the filter arrow on `Month` → **More Sort Options...** → **Ascending** (sorts chronologically `Jan..Dec` via Excel Custom Lists).
   - **Column Widths:** `A = 8`, `B = 8`, `C = 12`, `D = 14`, `E = 16`, `F = 3`.
4. **Conditional Formatting:** Select `A3:E20` starting from **`A3`** → **Home** → **Conditional Formatting** → **New Rule** → **Use a formula**: `=AND($E3>=37, $A3<>"")` → **Format** → Bold font → **OK** → **uncheck `Stop If True`**.

#### 5.3 Top Header, Slicer, Macro Buttons & Page Setup
1. **Row 1 Header:** `A1` = MFG formula, `E1` = Grocery formula *(placed in `E1` instead of `D1` so `A1` never gets clipped!)*, `H1` = Last Run formula (Purple).
2. **Slicer:** Click inside `pt_SummaryExpense` → **PivotTable Analyze** → **Insert Slicer** → check **`Summary_Monthly[Year]`** → **OK** → click **`2026`** → place in column **`G`** (`top = 25, width = 110, height = 140`, `Columns = 1`).
3. **Macro Buttons:** Place **`Page Up`**, **`Page Down`**, **`Download a PDF`** at **`G11`** right below the `Year` slicer (`Print object` unchecked).
4. **Page Setup:** **Landscape**, **A4**, **Width = `1 page`**, **Height = `1 page`**.

#### 5.4 Output Preview (Exact Headers & Top 5 Output Rows — 2026)
| Year | Month | Meal Count | Total Exp | Meal Cost Per Head |
| ---: | :--- | ---: | ---: | ---: |
| 2026 | `Jan` | 1510 | INR 46,211 | 30.60 |
| 2026 | `Feb` | 1417 | INR 44,770 | 31.59 |
| 2026 | `Mar` | 1532 | INR 49,334 | 32.20 |
| 2026 | `Apr` | 1459 | INR 53,383 | 36.59 |
| 2026 | `May` | 1591 | INR 54,460 | 34.23 |
*(Continues through `Aug: 1607 | INR 60,333 | 37.54`, `Nov: 1504 | INR 57,013 | 37.91`, `Dec: 734 | INR 0 | 0.00`)*

#### 5.5 Column-by-Column Description
- `Year`: Selected calendar year (`2026`) repeated on each row.
- `Month`: Chronological 3-letter month (`Jan`–`Dec`).
- `Meal Count`: Total monthly KDPA meals (`1,607` in Aug).
- `Total Exp`: Total monthly kitchen spend in INR (`INR 60,333` in Aug; `INR 0` in Dec before bills are entered).
- `Meal Cost Per Head`: Unit cost per meal (`Total Exp ÷ Meal Count`), allowing management to track food cost changes month-over-month (`30.60` to `39.00`).
