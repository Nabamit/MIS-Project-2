# Meal Report MIS — Student Walkthrough (Every "What" & "Why")

Welcome! If you already know basic Power Query and Power Pivot (loading a table, writing a simple `SUM`), this guide walks you through **why** every architectural decision in [Meal Report.xlsx](file:///c:/Users/ASUS/Desktop/MIS%20Project/Test%20PQ/Meal%20Report/Output/Meal%20Report.xlsx) is made across all **5 report sheets**.

---

## 1. Why Raw ERP & Kitchen Exports Cannot Be Used Directly

Inspecting [1.INPUT - MFG](file:///c:/Users/ASUS/Desktop/MIS%20Project/Test%20PQ/Meal%20Report/1.INPUT%20-%C2%A0MFG) and [Meal Details Kdpa.xlsx](file:///c:/Users/ASUS/Desktop/MIS%20Project/Test%20PQ/Meal%20Report/3.INPUT%20GROCERY%20-%20KDPA/Meal%20Details%20Kdpa.xlsx) reveals five classic ERP data traps:

1. **Monthly File Fragmentation:** The ERP exports 21 separate monthly files (`44,841` rows). `Folder.Files(...)` automatically stacks every `.xlsx` file while filtering out open Excel temp lock files (`~$*`).
2. **Duplicate ERP Entries & Accidental Decimals:** In `2026-08`, raw `SMJ_KDP` meal rows sum to `1,613` instead of the verified `1,607` because four operators (`E0024`, `E0499`, `E0514`, `E0565`) were double-posted on the same job card, and other months contain fractional typos (`1.002`, `1.22`, `2.02`, `2.2`). Deduplicating on `(Site Code, Date, Operator Code, Finished Item qty, Detail_Remarks)` + `Number.RoundDown` fixes **all 12 months of 2026 to zero discrepancy**.
3. **Why Specific Grouping Columns Are Chosen Over Misleading Flags:**
   - We filter strictly on **`Site Code = "SMJ_KDP"`** instead of parsing text names (`Operator Desc` has spelling variants like `E0545 DEBASHISH MALIK` vs `DEBASISH MALIK`).
   - We keep `Detail_Remarks` inside `Table.Distinct` because `E0154 NEWEMPLOYEE KADAPARA` is a shared code used by multiple contractors on the same day (`AMAL MISTRI`, `TUSHAR KANTI JANA`, `WOOD MISTRI` on Aug 6). Dropping `Detail_Remarks` would erase valid contractor meals!
4. **Blank Future Rows & Trailing Spaces in Grocery Data:** `Data_New` contains `1,354` blank future date rows (`2029-12-31` down to `2026-12-01`) and a trailing space in `"VEG/N VEG "`. Trimming headers and removing rows where both expense columns are `null` leaves `778` real expense rows.
5. **Dimension Mapping for Missing `2.INPUT` Master Columns:** Since the `2.` employee/department file was misplaced, `Dim_Operator_Dept` preserves the exact 60 Aug 2026 `Department` assignments from the reference PDFs (labeling unmapped historical operators honestly as `"Unassigned"`), `Dim_Department` supplies the full `16`-department slicer list (including `AOFFICE`, `APLASTIC`, `ScP12B`, `ScSales`, `SubratM`), and `Fact_KDPA_Meals` sets `Site = "NBKS"` for `E0154`.

---

## 2. Why `Reference` Is Used Instead of `Duplicate` in Power Query

- **`Master_MFG_Raw`** and **`Master_Grocery_Raw`** are **Connection-Only** master queries performing file loading, blank/total row removal, type enforcement, and trimming once.
- **`Fact_KDPA_Meals`**, **`Fact_Grocery_Expense`**, and **`Fact_Monthly_Summary`** use **Reference** (starting from the master query's output). Unlike **Duplicate** (which copies independent M code and scans source files twice), **Reference** guarantees a single source of truth.

---

## 3. Why `Dim_Calendar` (`2023–2034`) & Date Grouping Matter

1. **Why All Years (`2023–2034`) Exist in `Dim_Calendar`:** The four operational sheets (`Monthly Expense`, `Employee Attendance`, `KDPA Employee Recovery`, `KDPA New Employee Recovery`) show `2024, 2025, 2026, 2023, 2027..2034` in their `Year` slicers so management can see active years (`2024–2026`) alongside empty planning years (`2023`, `2027–2034`) grayed out at the bottom. Meanwhile, `Summary Monthly Expense` uses `Fact_Monthly_Summary` so its `Year` slicer stays focused solely on active reporting years (`2024, 2025, 2026`).
2. **Why Chronological Sorting Needs Date Grouping (`Date (Year)`, `Date (Month)`):** Power Pivot sorts text strings (`"Jan"`, `"Feb"`, ..., `"Dec"`) alphabetically (`Apr, Aug, Dec...`) unless sorted by a numeric index. Grouping `Dim_Calendar[Date]` by Years and Months natively creates `Date (Month)` sorted by `Date (Month Index)`, making every PivotTable and `Month` slicer display `Jan → Dec` cleanly (with explicit `"Sep"` instead of Windows locale `"Sept"`).
3. **Why `Day` (`1..31`) + `Weekday` (`Sa..Mo`) + `NullString = "0"` Work Together on `Employee Attendance`:** Using `PivotTable.NullString = "0"` (instead of a DAX `IF(ISBLANK(...), 0, ...)` measure) turns blank daily cells into `0` **only** for active employees and valid days of the selected month—automatically hiding inactive employees from other months and non-existent days like Feb 29–31!

---

## 4. Why DAX `CALCULATE(..., ALL(columns))` Solves Row-Context Recovery

In `KDPA Employee Recovery` and `KDPA New Employee Recovery`, each row represents one employee (e.g., `TANMAY SEN = 1 meal`) or contractor (`TUSHAR KANTI JANA = 51 meals`), while `Recovery = Meal Count × Meal Cost Per Head` (`₹37.54387...`).

- **The Trap:** If you divide `[Total Exp] / [Meal Count]` directly in the PivotTable, `[Meal Count]` is filtered down to `1` for `TANMAY SEN` while `[Total Exp]` (connected only to `Dim_Calendar`, not `Operator Code`) stays `₹60,333`—giving every employee a fake recovery of `₹60,333`!
- **The Worse Trap (`ALL(Fact_KDPA_Meals)`):** Writing `CALCULATE([Meal Count], ALL(Fact_KDPA_Meals))` removes filters from the **expanded table**—which accidentally clears `Dim_Calendar` too and turns `Monthly Meal Count` into `31,775` (all 21 months combined, making Cost Per Head `₹1.90`)!
- **The Fix:** Clearing **only the non-date columns** (`ALL(Fact_KDPA_Meals[Site Code]), ..., ALL(Dim_Department)`) preserves the `Month` & `Year` filter (`1,607` meals for Aug 2026) so `Meal Cost Per Head` stays `60,333 ÷ 1,607 = ₹37.54387...` and `Recovery` sums cleanly to `₹60,333` (and `₹1,990` for `NBKS`).

---

## 5. Why `SUBTOTAL(9, ...)` + Grand Totals OFF + `INDEX/MATCH` Are Used

- **`INDEX/MATCH`** pulls the latest ERP & Grocery timestamps dynamically from `PQ_Metadata` on `Data_Staging`, while `TEXT(NOW(),"dd-mm-yy hh:mm")` stamps the refresh run time.
- **`SUBTOTAL(9, ...)`** on the KPI cards (`Monthly Expense`, `Employee Attendance`, `KDPA Employee Recovery`, `KDPA New Employee Recovery`) points to dedicated **Grand-Totals-OFF** helper KPI PivotTables (`PT_Monthly_KPI`, `PT_Att_KPI`, `PT_Rec_KPI`, `PT_New_KPI`) on `Data_Staging`. Because Grand Totals are OFF on those helper tables, `SUBTOTAL(9, ...)` never double-counts when the number of rows changes!

---

## 6. Why `Stop If True` Must Be Unchecked in Conditional Formatting

Every report sheet layers multiple formula rules (e.g., light cell borders `=$A3<>""` plus bold `Grand Total` / `Total` formatting `=$A3="Grand Total"`, or even/odd zebra shading on `Summary Monthly Expense`). Unchecking **Stop If True** ensures Excel applies **both** the border rule and the `Grand Total` bold rule together rather than stopping after the first match.

---

## 7. Why Each Slicer Exists for Management

- **`Year` (`2024–2026` on `Summary Monthly Expense`, `2023–2034` on the 4 operational sheets):** Lets management switch reporting years while clearly graying out future/empty years.
- **`Month` (`Jan–Dec`, 2 columns):** Lets supervisors audit daily bills (`Monthly Expense`), daily attendance (`Employee Attendance`), and monthly payroll deductions (`KDPA Employee Recovery`, `KDPA New Employee Recovery`) for any selected month.
- **`Department` (`Employee Attendance` & `KDPA Employee Recovery`):** Lets HR and plant heads isolate costs by department (`TLROOM`, `KOFFICE`, `MISC`, etc.), while `Dim_Department` preserves expected plant departments (`AOFFICE`, `APLASTIC`, `ScP12B`, `ScSales`, `SubratM`).
- **`Operator Desc` (`Employee Attendance`):** Lets supervisors inspect one specific employee's 31-day meal pattern.

---

## 8. Common Student Mistakes Checklist

- [ ] **Using `ALL(FactTable)` inside `CALCULATE`** instead of column-level `ALL(...)` (accidentally wipes out `Dim_Calendar` filters via DAX table expansion!).
- [ ] **Returning `0` in DAX for blank attendance cells** instead of setting PivotTable `NullString = "0"` (forces inactive employees and days 29–31 in Feb to appear).
- [ ] **Omitting `Detail_Remarks` from `Table.Distinct`** (deletes valid multiple contractor meals under `E0154 NEWEMPLOYEE KADAPARA`).
- [ ] **Leaving `~$*` temp files unfiltered** in `Folder.Files` or failing to trim `"VEG/N VEG "`.
- [ ] **Using `SUM` over a PivotTable with Grand Totals ON** (double-counts KPIs).
- [ ] **Leaving `Stop If True` checked** on layered Conditional Formatting rules.
