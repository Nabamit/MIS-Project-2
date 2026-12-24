# Meal Report MIS — Junior MIS Executive Manual (Pure Excel Menus)

This manual is designed for Excel users with **zero Power Query or Power Pivot coding knowledge**. Every step below uses **Excel Ribbon clicks, dialog boxes, and point-and-click menus**—no manual M code typing required.

---

## 1. Plain-English Overview of the Input Files

1. **Manufacturing Meal Exports (`1.INPUT - MFG\*.xlsx`, 21 files, 44,841 rows):**
   - `Sheet0` holds daily employee meal punches (`Site Code`, `Start Date`, `End Date`, `Job Order Code`, `Job Card No`, `Date`, `Finished Item Code`, `Finished Item qty`, `Operator Code`, `Operator Desc`, `Detail_Remarks`).
   - `Information` holds the ERP timestamp (`Report generated at`).
2. **Kitchen & Grocery Expense File (`3.INPUT GROCERY - KDPA\Meal Details Kdpa.xlsx`):**
   - `Data_New` holds daily kitchen bills (`DATE`, `VEG/N VEG `, `GROCERY`, `Total`), including `1,354` blank future date rows (`2027–2029`) that we filter out so only the `778` real expense rows remain.

---

## 2. One-Time Data Setup (Pure Excel Ribbon Steps)

1. **Load Timestamps (`PQ_Metadata`):** **Data → Get Data → From File → From Folder** (`1.INPUT - MFG`) → filter `.xlsx` and exclude `~$` → sort `Date modified` Descending → keep row 1 → expand `Information` → keep `"Report generated at"`. Repeat for `Meal Details Kdpa.xlsx` `Date modified`, combine into a 2-row table, and **Close & Load To… → Table → `Data_Staging!A1`**.
2. **Create Connection-Only Masters & Child Tables:**
   - **MFG Master (`Master_MFG_Raw`):** Connect to `1.INPUT - MFG` folder → expand `Sheet0` → filter blank/`"Site Code"` rows → set Date/Number/Text types → **Trim** text → **Close & Load To… → Only Create Connection**.
   - **KDPA Meals (`Fact_KDPA_Meals`):** Right-click `Master_MFG_Raw` → **Reference** → filter `Site Code = SMJ_KDP` → select `Site Code, Date, Operator Code, Finished Item qty, Detail_Remarks` → **Remove Duplicates** → **Round Down** `Finished Item qty` (`Meal_Qty`) → merge `Dim_Operator_Dept` (**Home → Merge Queries**, replacing `null` with `"Unassigned"`) → **Add Column → Conditional Column** (`Site`: if `Operator Code = E0154` then `"NBKS"` else `Site Code`; `Is_New_Employee`: if `Operator Code = E0154` and `Detail_Remarks` not blank then `"New Employee"` else `"Regular"`) → **Close & Load To… → Table → `Data_Staging!G1`** + **Add this data to the Data Model**.
   - **Grocery (`Master_Grocery_Raw` → `Fact_Grocery_Expense`):** Connect to `Meal Details Kdpa.xlsx` (`Data_New`) → **Use First Row as Headers** → trim `"VEG/N VEG "` → filter out rows where both expense columns are `null` → **Replace Values** (`null` → `0`) → recompute `Total_Amt` → **Close & Load To… → Only Create Connection**, then **Reference** to `Data_Staging!Q1` + **Add this data to the Data Model**.
   - **Dimension Tables (`Dim_Department`, `Dim_Calendar` `2023–2034`, `Fact_Monthly_Summary`):** Format any manual lookup with `Ctrl + T` (or load via Power Query) to `Data_Staging` + **Add this data to the Data Model**.
3. **Link Tables in Power Pivot Diagram View:** Open **Power Pivot → Manage → Diagram View** and drag:
   - `Dim_Calendar[Date]` → `Fact_KDPA_Meals[Date]`
   - `Dim_Calendar[Date]` → `Fact_Grocery_Expense[Date]`
   - `Dim_Department[Department]` → `Fact_KDPA_Meals[Department]`
4. Hide the `Data_Staging` tab.

---

## 3. Sheet 1: `Summary Monthly Expense`

### 3.1 Sheet Header & Top KPI Bar
- **`A1`:** `="MFG - Report generated at "&INDEX(Data_Staging!B:B,MATCH("MFG_Generated_At",Data_Staging!A:A,0))` (`16-Dec-2026 10:01 AM`)
- **`E1`:** `="Grocery - "&INDEX(Data_Staging!B:B,MATCH("Grocery_Modified_At",Data_Staging!A:A,0))` (`07-12-26 20:07`)
- **`G1`:** `="Last Run on - "&TEXT(NOW(),"dd-mm-yy hh:mm")` (Purple bold)
- *(No separate KPI card on this annual summary sheet.)*

### 3.2 Why This PivotTable Is Created
Combines monthly KDPA meal counts with monthly kitchen expenses into one 12-month management scorecard so leadership can track **Meal Cost Per Head** across `2024`, `2025`, and `2026`.

### 3.3 Step-by-Step GUI PivotTable Build & Visual Formatting
1. `A2` → **Insert → PivotTable → From Data Model** (`Fact_Monthly_Summary`).
2. Rows: `Year`, `Month` (sorted `Jan → Dec`). Values: `Sum Meal Count` (`0`), `Sum Total Exp` (`"INR "#,##0`), `Sum Cost Per Head` (`0.00`).
3. **PivotTable Design → Report Layout → Show in Tabular Form** + **Repeat All Item Labels**; **Subtotals → Do Not Show**; **Grand Totals → Off for Rows and Columns**.
4. Style `A2:E2` charcoal `#262626` white bold, **Wrap Text** on `E2`. Apply **Conditional Formatting → Use a formula** on `$A$3:$E$50` (**Stop If True unchecked**): even rows `#F2F2F2`, odd rows `#FFFFFF`, non-blank rows `#D9D9D9` border.
5. **Page Layout → Landscape**, Fit `1 × 1` page, hide Gridlines.

### 3.4 Exact Slicers Added on This Sheet
- **`Year` Slicer (`2024`, `2025`, `2026`, 1 column, default `2026`):** Lets executives switch years cleanly without crowding the screen.

### 3.5 PivotTable Output Preview (Exact Headers & Top 5 Output Rows)

| Year | Month | Meal Count | Total Exp | Meal Cost Per Head |
| :--- | :--- | ---: | ---: | ---: |
| **2026** | Jan | 1510 | INR 46,211 | 30.60 |
| **2026** | Feb | 1417 | INR 44,770 | 31.59 |
| **2026** | Mar | 1532 | INR 49,334 | 32.20 |
| **2026** | Apr | 1459 | INR 53,383 | 36.59 |
| **2026** | May | 1591 | INR 54,460 | 34.23 |

### 3.6 Column-by-Column Description
1. **`Year`:** Calendar year (`2024–2026`) from `Fact_Monthly_Summary` for year-over-year comparison.
2. **`Month`:** Chronological month (`Jan–Dec`) aligning meal counts and kitchen spend side by side.
3. **`Meal Count`:** Deduplicated `SMJ_KDP` meal count for that month.
4. **`Total Exp`:** Combined `Veg/N-Veg + Grocery` expenditure (`INR`).
5. **`Meal Cost Per Head`:** `Total Exp ÷ Meal Count` (`0.00`), measuring unit canteen cost.

---

## 4. Sheet 2: `Monthly Expense`

### 4.1 Sheet Header & Top KPI Bar
- **Row 1:** `A1` (`MFG` timestamp), `F1` (`Grocery` timestamp), `J1` (`Last Run on` purple).
- **KPI Card (`F2:G5`, backed by helper `PT_Monthly_KPI` on `Data_Staging!AJ1` with Grand Totals OFF):**
  - `Total Meal` (`F3`): `=SUBTOTAL(9,Data_Staging!AL2:AL100)` → **`INR 60,333`**
  - `Year` (`G3`): **`2026`**
  - `Month` (`F5`): **`Aug`**
  - `Meal Cost Per Head` (`G5`): `=IFERROR(F3/SUBTOTAL(9,Data_Staging!AM2:AM100),0)` → **`INR 37.54`**

### 4.2 Why This PivotTable Is Created
Breaks down each selected month into **day-by-day `VEG/N VEG` vs. `GROCERY` bills** so finance and kitchen supervisors can audit individual shopping dates and daily totals.

### 4.3 Step-by-Step GUI PivotTable Build & Visual Formatting
1. `A2` → **Insert → PivotTable → From Data Model**.
2. Rows: `Dim_Calendar[Date]` (`dd-mm-yy`, right-click → **Sort Newest to Oldest**). Values: `VEG/N VEG`, `GROCERY`, `Total` (`0`).
3. **Tabular Form**, **Subtotals OFF**, **Grand Totals → On for Columns Only**.
4. Style `A2:D2` dark navy (`#203764`) white bold; style KPI headers `#9BC2E6` and KPI values `#203764`. Apply CF on `$A$3:$D$40` (**Stop If True unchecked**) for crisp black borders and bold `Grand Total`.
5. **Page Layout → Landscape**, Fit `1 × 1` page, hide Gridlines.

### 4.4 Exact Slicers Added on This Sheet
1. **`Month` Slicer (2 columns, `Jan–Dec`, default `Aug`):** Selects any month's daily ledger and updates the KPI card.
2. **`Year` Slicer (1 column, all 12 years `2023–2034`, default `2026`):** Displays active years (`2024–2026`) alongside planning years (`2023`, `2027–2034`).

### 4.5 PivotTable Output Preview (Exact Headers & Top 5 Output Rows — Aug 2026)

| Date | VEG/N VEG | GROCERY | Total |
| :--- | ---: | ---: | ---: |
| 31-08-26 | 17125 | 0 | 17125 |
| 30-08-26 | 360 | 0 | 360 |
| 28-08-26 | 900 | 0 | 900 |
| 26-08-26 | 800 | 0 | 800 |
| 25-08-26 | 0 | 5352 | 5352 |

*(Bottom `Grand Total` row: `30735 | 29598 | 60333` across 22 active rows.)*

### 4.6 Column-by-Column Description
1. **`Date`:** Daily kitchen purchase date sorted newest-to-oldest (`31-08-26` → `01-08-26`).
2. **`VEG/N VEG`:** Daily spend on perishables (vegetables, fish, meat).
3. **`GROCERY`:** Daily spend on dry rations and bulk staples.
4. **`Total`:** Combined daily bill (`VEG/N VEG + GROCERY`), reconciling to `INR 60,333`.

---

## 5. Sheet 3: `Employee Attendance`

### 5.1 Sheet Header & Top KPI Bar
- **Row 1:** `A1` (`MFG` timestamp), `N1` (`Grocery` timestamp), `AA1` (`Last Run on`), `AR1` (`=AK4&"'"&AL4` → `Aug'2026`).
- **KPI Card (`AK3:AM6`):** `Month` (`Aug`), `Year` (`2026`), `Meal Cost Per Head` (`INR 37.54`), `Total Meal` (`INR 60,333`), `Meal Count` (`1607`).

### 5.2 Why This PivotTable Is Created
Provides HR and supervisors a **31-day attendance matrix** showing exactly how many meals (`0`, `1`, `2`, `4`) each KDPA employee took on every calendar day and weekday (`Sa`, `Su`, `Mo`…).

### 5.3 Step-by-Step GUI PivotTable Build & Visual Formatting
1. `A2` → **Insert → PivotTable → From Data Model**.
2. Rows: `Department`, `Operator Code`, `Operator Desc`. Columns: `Day` (`1..31`), `Weekday` (`Sa..Mo`). Values: `Meal Count` (`0`).
3. **Tabular Form**, **Repeat All Item Labels**, **Subtotals OFF**, **Grand Totals ON for Rows and Columns** (`GrandTotalName = "Total"`).
4. **PivotTable Options → For empty cells show: `0`**. Hide Row `2` field-header row so Days (`1..31`) sit cleanly above Weekdays (`Sa..Mo`). Style dark navy (`#203764`) headers, add CF rules (`Stop If True` unchecked) for light gridlines and bold `Total` row.
5. **Page Layout → Landscape**, Fit `1 × 1` page, hide Gridlines.

### 5.4 Exact Slicers Added on This Sheet
1. **`Month` (2 cols, `Jan–Dec`, `Aug`)** — selects reporting month.
2. **`Year` (2 cols, `2023–2034`, `2026`)** — selects reporting year.
3. **`Department` (3 cols, all 16 items from `Dim_Department`)** — filters by department (shows `AOFFICE`, `APLASTIC`, `ScP12B`, `ScSales`, `SubratM` grayed out).
4. **`Operator Desc` (2 cols)** — filters individual employees.

### 5.5 PivotTable Output Preview (Exact Headers & Top 5 Output Rows — Aug 2026)

| Department | Operator Code | Operator Desc | 1 (Sa) | 2 (Su) | 3 (Mo) | 4 (Tu) | 5 (We) | … | Total |
| :--- | :--- | :--- | ---: | ---: | ---: | ---: | ---: | :-: | ---: |
| **BOFFICE** | **E0172** | TANMAY SEN | 0 | 0 | 0 | 0 | 0 | … | 1 |
| **KOFFICE** | **E0013** | ASHOK KUMAR DAS | 1 | 0 | 0 | 1 | 1 | … | 17 |
| **KOFFICE** | **E0031** | JOYDEV SADHUKHAN | 1 | 0 | 1 | 1 | 1 | … | 24 |
| **KOFFICE** | **E0042** | PRAHLLAD DAS | 1 | 0 | 1 | 1 | 1 | … | 25 |
| **KOFFICE** | **E0154** | NEWEMPLOYEE KADAPARA | 1 | 2 | 2 | 2 | 4 | … | 53 |

### 5.6 Column-by-Column Description
1. **`Department`:** Employee department (`BOFFICE`, `KOFFICE`, `MISC`, etc.) for departmental grouping.
2. **`Operator Code`:** Unique ERP employee ID (`E0172`, `E0013`, etc.) to distinguish employees unambiguously.
3. **`Operator Desc`:** Employee full name for supervisor readability.
4. **`1`–`31` (`Sa`–`Mo`):** Calendar day number and 2-letter weekday showing daily meals consumed (`0` when absent).
5. **`Total`:** Monthly total meals consumed per employee (and daily column totals summing to `1607`).

---

## 6. Sheet 4: `KDPA Employee Recovery`

### 6.1 Sheet Header & Top KPI Bar
- **Row 1:** `A1` (`MFG`), `E1` (`Grocery`), `H1` (`Last Run on` purple), `L1` (`Aug'2026`).
- **KPI Card (`H3:J6`):** `Month` (`Aug`), `Year` (`2026`), `Meal Cost Per Head` (`INR 37.54`), `Total Meal` (`INR 60,333`), `Meal Count` (`1607`).

### 6.2 Why This PivotTable Is Created
Calculates the exact **payroll meal deduction (`Recovery`)** for every active KDPA employee by multiplying their monthly `Meal count` by the month's `Meal Cost Per Head`.

### 6.3 Step-by-Step GUI PivotTable Build & Visual Formatting
1. `A2` → **Insert → PivotTable → From Data Model**.
2. Rows: `Site Code`, `Department`, `Operator Code`, `Operator Desc`. Values: `Meal Count` (`Meal count`, `0`), `Recovery` (`0`).
3. **Tabular Form**, **Repeat All Item Labels**, **Subtotals OFF**, **Column Grand Totals ON**.
4. Style `A2:F2` dark navy (`#203764`) white bold; bold `Site Code` & `Department`; add CF (`Stop If True` unchecked) for light borders and bold `Grand Total`.
5. **Page Layout → Landscape**, Width = `1 page`, Height = `Automatic`, **Print Titles → Rows to repeat at top: `$2:$2`** (spans 2 pages cleanly).

### 6.4 Exact Slicers Added on This Sheet
1. **`Month` (2 cols, `Jan–Dec`, `Aug`)** — chooses payroll month.
2. **`Year` (1 col, `2023–2034`, `2026`)** — chooses payroll year.
3. **`Department` (1 col, all 16 items)** — filters recovery statement by department.

### 6.5 PivotTable Output Preview (Exact Headers & Top 5 Output Rows — Aug 2026)

| Site Code | Department | Operator Code | Operator Desc | Meal count | Recovery |
| :--- | :--- | :--- | :--- | ---: | ---: |
| **SMJ_KDP** | **BOFFICE** | E0172 | TANMAY SEN | 1 | 38 |
| **SMJ_KDP** | **KOFFICE** | E0013 | ASHOK KUMAR DAS | 17 | 638 |
| **SMJ_KDP** | **KOFFICE** | E0031 | JOYDEV SADHUKHAN | 24 | 901 |
| **SMJ_KDP** | **KOFFICE** | E0042 | PRAHLLAD DAS | 25 | 939 |
| **SMJ_KDP** | **KOFFICE** | E0154 | NEWEMPLOYEE KADAPARA | 53 | 1990 |

*(Bottom `Grand Total`: `1607 | 60333` across 60 employees.)*

### 6.6 Column-by-Column Description
1. **`Site Code`:** ERP plant code (`SMJ_KDP`) confirming Kadapara site scope.
2. **`Department`:** Department grouping for payroll cost-center allocation.
3. **`Operator Code`:** Unique employee ID used by HR payroll systems.
4. **`Operator Desc`:** Employee name on the recovery slip.
5. **`Meal count`:** Total deduplicated meals consumed in the selected month.
6. **`Recovery`:** `Meal count × Meal Cost Per Head` rounded to nearest rupee (`Grand Total = 60333`).

---

## 7. Sheet 5: `KDPA New Employee Recovery`

### 7.1 Sheet Header & Top KPI Bar
- **Row 1:** `A1` (`MFG`), `E1` (`Grocery`), `H1` (`Last Run on` purple), `K1` (`Aug'2026`).
- **KPI Card (`G2:I5`):** `Month` (`Aug`), `Year` (`2026`), `Meal Cost Per Head` (`INR 37.54`), `Total Meal` (`INR 60,333`), `Meal Count` (`1607`).

### 7.2 Why This PivotTable Is Created
Temporary/new contractor workers (`E0154 NEWEMPLOYEE KADAPARA`) are booked under one shared ERP code (`53` meals = `1,990` in Aug 2026). This sheet breaks down that `53`-meal lump sum by **`Detail_Remarks`** so each individual contractor/new worker can be billed accurately under `Site = NBKS`.

### 7.3 Step-by-Step GUI PivotTable Build & Visual Formatting
1. `A2` → **Insert → PivotTable → From Data Model**.
2. Rows: `Site`, `Operator Desc`, `Detail_Remarks`. Values: `New Emp Meal Count` (`Meal Count`, `0`), `New Emp Recovery` (`Recovery`, `0`).
3. **Tabular Form**, **Repeat All Item Labels**, **Subtotals OFF**, **Column Grand Totals ON**.
4. Style `A2:E2` dark navy (`#203764`) white bold; add CF (`Stop If True` unchecked) for borders and bold `Grand Total`.
5. **Page Layout → Landscape**, Fit `1 × 1` page, hide Gridlines.

### 7.4 Exact Slicers Added on This Sheet
1. **`Month` (2 cols, `Jan–Dec`, `Aug`)** — filters contractor meals by month.
2. **`Year` (1 col, `2023–2034`, `2026`)** — filters contractor meals by year.

### 7.5 PivotTable Output Preview (Exact Headers & All Output Rows — Aug 2026)

| Site | Operator Desc | Detail_Remarks | Meal Count | Recovery |
| :--- | :--- | :--- | ---: | ---: |
| **NBKS** | **NEWEMPLOYEE KADAPARA** | AMAL MISTRI | 1 | 38 |
| **NBKS** | **NEWEMPLOYEE KADAPARA** | TUSHAR KANTI JANA | 51 | 1915 |
| **NBKS** | **NEWEMPLOYEE KADAPARA** | WOOD MISTRI | 1 | 38 |
| **Grand Total** | | | **53** | **1990** |

### 7.6 Column-by-Column Description
1. **`Site`:** Contractor billing site (`NBKS`) assigned to generic new-employee code `E0154`.
2. **`Operator Desc`:** Shared ERP operator name (`NEWEMPLOYEE KADAPARA`) tying back to `KDPA Employee Recovery` row 7 (`53 | 1990`).
3. **`Detail_Remarks`:** Individual worker/contractor name entered at the canteen punch (`AMAL MISTRI`, `TUSHAR KANTI JANA`, `WOOD MISTRI`).
4. **`Meal Count`:** Deduplicated meals per individual remarks entry (`53` total).
5. **`Recovery`:** Individual rupee deduction (`Meal Count × ₹37.54387...`), reconciling to `1990` in `KDPA Employee Recovery`.
