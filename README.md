# Meal Report MIS — Technical & Architectural Reference

## 1. Project Folder & Workbook Structure

```text
Meal Report/
├── 1.INPUT - MFG/                         # 21 monthly ERP Meal Report exports (Sheet0, Information, Filters)
│   ├── 202504 MEAL REPORT - NORMAL.xlsx
│   ├── ...
│   ├── 202611 MEAL REPORT - NORMAL.xlsx
│   └── MEAL REPORT - NORMAL.xlsx          # Latest Dec 2026 export (generated 16-Dec-2026 10:01 AM)
├── 3.INPUT GROCERY - KDPA/
│   └── Meal Details Kdpa.xlsx             # Daily Veg/N-Veg & Grocery expense workbook (Data_New, MonthSummary, Lookup [hidden])
├── Output/
│   └── Meal Report.xlsx                   # Complete native Excel workbook (5 report sheets + hidden Data_Staging)
├── Employee Attendance.pdf                # Reference PDF (Implemented in Output)
├── KDPA Employee Recovery.pdf             # Reference PDF (Implemented in Output)
├── KDPA New Employee Recovery.pdf         # Reference PDF (Implemented in Output)
├── Monthly Expense.pdf                    # Reference PDF (Implemented in Output)
├── Summary Monthly Expense.pdf            # Reference PDF (Implemented in Output)
├── README.md                              # Technical & Architectural Reference (this file)
├── guide.md                               # Student Walkthrough ("What" and "Why")
└── report.md                              # Junior MIS Executive Manual (Pure Excel GUI, Zero M-Code)
```

> [!NOTE]
> **Department & Contractor Site Master Handling:** Because the `2.` employee/department master folder is absent from the workspace, `Dim_Operator_Dept` encodes the exact `60` Aug 2026 `Operator Code → Department` assignments verified from [Employee Attendance.pdf](file:///c:/Users/ASUS/Desktop/MIS%20Project/Test%20PQ/Meal%20Report/Employee%20Attendance.pdf) and [KDPA Employee Recovery.pdf](file:///c:/Users/ASUS/Desktop/MIS%20Project/Test%20PQ/Meal%20Report/KDPA%20Employee%20Recovery.pdf) (assigning historical/unlisted codes to `"Unassigned"`), `Dim_Department` supplies the full `16`-item slicer master list (including `AOFFICE`, `APLASTIC`, `ScP12B`, `ScSales`, `SubratM`), and `Fact_KDPA_Meals` maps `E0154` (`NEWEMPLOYEE KADAPARA`) to `Site = "NBKS"` for [KDPA New Employee Recovery.pdf](file:///c:/Users/ASUS/Desktop/MIS%20Project/Test%20PQ/Meal%20Report/KDPA%20New%20Employee%20Recovery.pdf).

---

## 2. Input File Survey

### 2.1 `1.INPUT - MFG/*.xlsx` (21 Workbooks, 44,841 Total Data Rows)

Each of the 21 monthly ERP exports (`202504` through `202611` plus `MEAL REPORT - NORMAL.xlsx` for `2026-12-01` to `2026-12-14`) contains three sheets:

1. **`Sheet0`** — Main transactional meal log (`11` columns, `1,029` to `2,571` rows per file; `44,841` rows combined; `0` blank rows; `0` overlapping dates across files).
2. **`Information`** — ERP export metadata (`11` rows × `2` columns). Latest file [MEAL REPORT - NORMAL.xlsx](file:///c:/Users/ASUS/Desktop/MIS%20Project/Test%20PQ/Meal%20Report/1.INPUT%20-%C2%A0MFG/MEAL%20REPORT%20-%20NORMAL.xlsx) reports `Report generated at = 16-Dec-2026 10:01 AM`.
3. **`Filters`** — Export filter parameters (`Date`, `Status = Open,Approved,Released`, `Transaction Category = MEAL`, `Site Code = SMJ_KDP,SMJ_AMTA,SMJ_BRLI`).

#### Top 5 Head Rows (`Sheet0` from `202504 MEAL REPORT - NORMAL.xlsx`)

| Site Code | Start Date | End Date | Job Order Code | Job Card No | Date | Finished Item Code | Finished Item qty | Operator Code | Operator Desc | Detail_Remarks |
| :--- | :--- | :--- | :--- | :--- | :--- | :--- | ---: | :--- | :--- | :--- |
| `SMJ_AMTA` | `2025-04-30` | `2025-04-30` | `PHA/007` | `MEAL/AMTA/777` | `2025-04-30` | `MEAL` | `1.0` | `E0303` | `RIJU PAL` | *(blank)* |
| `SMJ_KDP` | `2025-04-30` | `2025-04-30` | `PHK/044` | `MEAL/KDPA/769` | `2025-04-30` | `MEAL` | `1.0` | `E0433` | `SAIKAT KUNDU, SCKDPA` | *(blank)* |
| `SMJ_KDP` | `2025-04-30` | `2025-04-30` | `PHK/044` | `MEAL/KDPA/769` | `2025-04-30` | `MEAL` | `1.0` | `E0381` | `ATANU SARDAR` | *(blank)* |
| `SMJ_AMTA` | `2025-04-30` | `2025-04-30` | `PHA/007` | `MEAL/AMTA/777` | `2025-04-30` | `MEAL` | `1.0` | `E0202` | `ARABINDA BARIK` | *(blank)* |
| `SMJ_KDP` | `2025-04-30` | `2025-04-30` | `PHK/044` | `MEAL/KDPA/769` | `2025-04-30` | `MEAL` | `1.0` | `E0500` | `SUBHA BASAK, SCKDPA` | *(blank)* |

#### Column Inventory & Exact Unique Counts (`Sheet0` Combined — 44,841 Rows)

| # | Column Name | Data Type | Non-Null / Nulls | Unique Count | Purpose / Business Reason |
| :-: | :--- | :--- | :--- | ---: | :--- |
| 1 | `Site Code` | Text | `44,841` / `0` | `3` | Identifies manufacturing plant (`SMJ_KDP`, `SMJ_AMTA`, `SMJ_BRLI`). Used to filter `SMJ_KDP` for KDPA reports. |
| 2 | `Start Date` | Date | `44,841` / `0` | `623` | Job card start date (`2025-04-01` to `2026-12-14`). |
| 3 | `End Date` | Date | `44,841` / `0` | `624` | Job card end date (`2025-04-01` to `2026-12-14`). |
| 4 | `Job Order Code` | Text | `44,841` / `0` | `3` | Site-level meal job order identifier (`PHA/007`, `PHB/001`, `PHK/044`). |
| 5 | `Job Card No` | Text | `44,841` / `0` | `1,800` | Daily site meal voucher sequence (e.g., `MEAL/KDPA/1252`). |
| 6 | `Date` | Date | `44,841` / `0` | `623` | Meal consumption posting date (`2025-04-01` to `2026-12-14`); primary date key. |
| 7 | `Finished Item Code` | Text | `44,841` / `0` | `1` | ERP item code (`MEAL`). |
| 8 | `Finished Item qty` | Decimal / Numeric | `44,841` / `0` | `29` | Meal count recorded (`0.0` to `24.0`, plus occasional ERP decimal typos `1.002`, `1.22`, `2.02`, `2.2` truncated via `Number.RoundDown`). |
| 9 | `Operator Code` | Text | `44,841` / `0` | `171` | Employee/contractor ID (`E0007`–`E0592`); join key to `Dim_Operator_Dept` and composite dedup key. |
| 10 | `Operator Desc` | Text | `44,841` / `0` | `170` | Employee/contractor full name (`E0545` appears as both `DEBASHISH MALIK` and `DEBASISH MALIK`). |
| 11 | `Detail_Remarks` | Text | `2,697` / `42,144` | `121` | Sub-contractor/guest name when booked under generic codes such as `E0154 NEWEMPLOYEE KADAPARA`. |

#### Complete Unique Values for All Categorical Columns (`Sheet0`)

- **`Site Code` (3):** `SMJ_AMTA`, `SMJ_BRLI`, `SMJ_KDP`
- **`Job Order Code` (3):** `PHA/007`, `PHB/001`, `PHK/044`
- **`Finished Item Code` (1):** `MEAL`
- **`Operator Code` (171):** `E0007`, `E0013`, `E0019`, `E0022`, `E0023`, `E0024`, `E0025`, `E0027`, `E0029`, `E0031`, `E0033`, `E0040`, `E0041`, `E0042`, `E0046`, `E0052`, `E0053`, `E0057`, `E0063`, `E0065`, `E0076`, `E0082`, `E0088`, `E0093`, `E0094`, `E0095`, `E0131`, `E0153`, `E0154`, `E0158`, `E0159`, `E0170`, `E0172`, `E0173`, `E0186`, `E0192`, `E0193`, `E0199`, `E0202`, `E0214`, `E0231`, `E0235`, `E0247`, `E0267`, `E0268`, `E0281`, `E0282`, `E0292`, `E0300`, `E0303`, `E0313`, `E0314`, `E0320`, `E0323`, `E0330`, `E0340`, `E0346`, `E0348`, `E0353`, `E0361`, `E0381`, `E0382`, `E0388`, `E0390`, `E0395`, `E0396`, `E0397`, `E0406`, `E0417`, `E0423`, `E0426`, `E0427`, `E0429`, `E0431`, `E0433`, `E0436`, `E0439`, `E0459`, `E0464`, `E0465`, `E0468`, `E0471`, `E0475`, `E0478`, `E0480`, `E0482`, `E0484`, `E0486`, `E0487`, `E0488`, `E0489`, `E0491`, `E0493`, `E0494`, `E0497`, `E0498`, `E0499`, `E0500`, `E0501`, `E0502`, `E0503`, `E0504`, `E0505`, `E0506`, `E0507`, `E0508`, `E0509`, `E0510`, `E0511`, `E0512`, `E0513`, `E0514`, `E0515`, `E0516`, `E0517`, `E0518`, `E0520`, `E0521`, `E0522`, `E0525`, `E0527`, `E0528`, `E0530`, `E0531`, `E0532`, `E0533`, `E0534`, `E0535`, `E0537`, `E0538`, `E0539`, `E0541`, `E0542`, `E0543`, `E0544`, `E0545`, `E0547`, `E0550`, `E0551`, `E0552`, `E0553`, `E0554`, `E0555`, `E0556`, `E0557`, `E0559`, `E0560`, `E0561`, `E0562`, `E0563`, `E0564`, `E0565`, `E0566`, `E0567`, `E0569`, `E0570`, `E0571`, `E0572`, `E0573`, `E0574`, `E0575`, `E0578`, `E0579`, `E0581`, `E0583`, `E0584`, `E0585`, `E0587`, `E0588`, `E0589`, `E0592`
- **`Operator Desc` (170):** `AAPAN KUMAR JANA`, `ABHIK AICH`, `ADWAITA GARAI`, `AKASH KOLAY`, `AMALENDU BARIK`, `AMALENDU BARIK, SCAMTA`, `AMIT KUMAR PANDA`, `AMIT ROY, SCKDPA`, `AMIT SAROJ, SCKDPA`, `AMITAVA CHOUDHURY`, `ANIL KUMAR SINGH`, `ANUP KUMAR SI`, `ARABINDA BARIK`, `ARNAB CHAKRABORTY`, `ASHIS BHOWMICK`, `ASHIS MANDAL, SCKDPA`, `ASHOK KUMAR DAS`, `ASHOKE DAS`, `ATANU SARDAR`, `AVIJIT DUTTA`, `AYAN GHOSH, SCAMTA`, `BAPI SEN`, `BHASKAR MAITI`, `BHIM KAUR`, `BIDESH BHOWMIK`, `BIJOY DAS`, `BIKASH SADHU, SCKDPA`, `BISHNU DAS`, `BISWAJIT MANDAL TR`, `BISWAJIT MONDAL`, `BISWARUP SARKAR`, `CHAND BADAN SAHA, SCAMTA`, `CHANDAN HAZRA`, `CHIKAN MONDAL`, `CHINMOY DEY`, `CHIRONJIT SANTRA`, `CHITTA RANJAN PATNAIK`, `CHOTU SANTRA`, `DEBASHISH MALIK`, `DEBASISH MALIK`, `DEEPAK KUMAR SAMANTA`, `DEVKUMAR JANA, SCAMTA`, `DHANANJAY KUMAR`, `DINESH MAHAKUR, SCAMTA`, `DURGAPADA GARAI`, `DURSHASAN MONDAL`, `GANESH GHOSH`, `GAUTAM MONDAL`, `GAUTAM SINGH`, `GOPAL OJHA`, `GOUTAM PATRA`, `GOUTAM SAMANTA`, `INDRANIL ROY`, `JANMEJAYA PANDA`, `JAYDEB SAREN`, `JOYDEEP CHAKRABORTY`, `JOYDEV SADHUKHAN`, `KALACHAND SAMANTA, SCKDPA`, `KAMAL MONDAL`, `KAMAL RAY`, `KRISHNENDU CHAKRABORTY, SCKDPA`, `KRISHNENDU JANA`, `KUNDAN KUMAR DAS`, `MADHAB DHALI`, `MADHAB DHALI, SCKDPA`, `MADHU GHOSH`, `MADHUSUDAN KUNDU, SCKDPA`, `MAYMUR HOSSEN MOLLA`, `MD. TANVEER ALAM`, `MD.ANAMUL HAQUE`, `MIHIR SOME`, `MINTU NAYEK, SCAMTA`, `MITHUN CHAKRABORTY`, `MONTU DAS`, `NARAYAN BARIK`, `NARAYAN DHARA`, `NASHIRUDDIN SHAHA, SCKDPA`, `NEW EMPLOYEE BORALI`, `NEWEMPLOYEE AMTA`, `NEWEMPLOYEE KADAPARA`, `NITAI BISWAS`, `PHALGUNI PANDA, SCKDPA`, `PINTU BAKULI`, `PINTU GHOSH`, `PRADIP SANTRA`, `PRADIP SANTRA, SCKDPA`, `PRAHLLAD DAS`, `PRAKASH KUMAR MANNA`, `PRITAM KANTAL`, `PRITAM MONDAL`, `PRODYUT CHATTERJEE`, `PROSENJIT GHOSH, SCKDPA`, `PROTUSH MALIK`, `PROVASH KAR`, `RABISHANKAR PARAMANICK`, `RAHUL DEBNATH`, `RAHUL MAITY, SCAMTA`, `RAHUL NANDI`, `RAJ KUMAR CHAURASIYA`, `RAJ KUMAR DAS`, `RAJA GHOSH, SCKDPA`, `RAJESH PRAMANIK`, `RAJKUMAR PASWAN`, `RAJU MAITI`, `RAKESH GHOSH`, `RAM BILASH MAHATO`, `RANAJIT DAS, SCKDPA`, `RANJIT JHAPRI`, `RANJIT MONDAL`, `RATIKANTA GHORA`, `RIJU PAL`, `RINTU KHAN`, `RITA KARMAKAR, SCKDPA`, `RIVU BAG, SCKDPA`, `ROHIT SAMANTA`, `RUPKUMAR DHARA, SCAMTA`, `SAHEB PUSTI, SCKDPA`, `SAIKAT BHANDARY`, `SAIKAT BOLEL, SCKDPA`, `SAIKAT KUNDU, SCKDPA`, `SAKSHAR DHARA`, `SAMIR MRIDHA`, `SAMIR SAHA, SCKDPA`, `SANJOY MONDAL`, `SANTU MANDAL`, `SATINATH BHATTACHARYA`, `SATYARANJAN DAS`, `SHISHIR MONDAL`, `SHISHU DAS, SCAMTA`, `SHYAMAL MONDAL, SCAMTA`, `SK. HASANUR JAMAN, SCKDPA`, `SK.SAKIRUL ISLAM`, `SOMESWAR GHOSH, SCKDPA`, `SOMNATH DAS`, `SOMNATH GHUKU`, `SOMNATH MANNA`, `SOUMEN SANTRA`, `SOUMEN SANTRA (RAJPUT)`, `SOUMEN SANTRA-OLD`, `SOUMITRA GHOSH`, `SOURAV PRADHAN`, `SOUVIK CHATTERJEE`, `SOUVIK CHOWDHURY, SCKDPA`, `SRIMANTA GHUKU`, `SUBHA BASAK, SCKDPA`, `SUBHADEEP KHANRA`, `SUBHADIP MAITY`, `SUBHAJIT PAL`, `SUBHAM CHAKRABORTY, SCKDPA`, `SUBHANKAR MAITY`, `SUBHENDU NATH`, `SUBHOJIT SHOW`, `SUBHOJIT SHOW, SCAMTA`, `SUDIP DOLUI`, `SUDIP HAZRA`, `SUKAMAL BAR`, `SUKUMAR RAM, SCKDPA`, `SUNDAR MONDAL`, `SUPRIM DE`, `SUPRIYA DAS, SCKDPA`, `SUPRIYA PANDA, SCAMTA`, `SURAT MONDAL, SCAMTA`, `SUVAJIT PAL, SCAMTA`, `SUVANKAR MAJI, SCAMTA`, `SUVENDU BARIK`, `SWASTIBRATA RANA`, `TANMAY SEN`, `TAPAS MAITI`, `UMA KAR, SCKDPA`, `UTTAM CHANDA, SCKDPA`
- **`Detail_Remarks` (121):** `ABDUL MUKT SHEIKH`, `ADITYA DAS`, `AINAL`, `AMAL MISTRI`, `ANJAN MAITY`, `ANURAG SINHA`, `ASHIS BHOWMIK`, `ASHIS GHOSH`, `ASRAF`, `ASRAF MALLICK`, `AVISEKH SAMANTA`, `AYANAL DAS`, `BARUN DAS`, `BERA`, `BHARAT BAG`, `BIKASH SADHU`, `BISWAJIT MONDAL`, `BIVASH HALDER`, `CHANDRA MOHAN DAS (SECURITY)`, `CHINMOY DEY`, `CHIRANJIT SANTRA`, `DEBASISH`, `DEBJIT MAJUMDER`, `DEEP HALDER`, `DINESH`, `DIPBENDU`, `Firoj molla`, `GOURAB GOSWAMI`, `IFRAN SAHA`, `IKHTIAR UDDIN`, `INAL DA-KAT MISTRY`, `INDRANIL HALDER`, `INUL`, `IRFAN`, `ISHKW SAHA`, `KAMAL DAS`, `KAMAL THAKUR`, `KAT MISTRI`, `KATH MISTRI`, `KOELY`, `KOLEY`, `KOUSIK GHOSH`, `MADAN KUMAR DAS`, `MADHAB DHALI`, `MAYMUR HOSSEIN MOLLA`, `MAYMUR HOSSEIN MOLLAH`, `MD.RAKIB,MD.SOHEL(KAT MISTRI)`, `MD.RAKIB,MD.SOHEL,SOHEB(KAT MISTRI)`, `MD.SOHEL,SOHEB(KAT MISTRI)`, `MINTU NAYAK`, `MUNMUN BERA`, `NARAYAN DHARA`, `NEPAL CHANDRA HALDER`, `NEW DRIVER`, `NIGHT CHAMPHOR & AGARBATTI`, `PRADIP MONDAL`, `PRADIP SENGUPTA`, `PRADIP SUNGUPTA`, `PRAKASH MANNA`, `PRAKASH RANJAN PANDA`, `PRANTOSH KUMAR NAG`, `PRITAM MONDAL`, `PROTTUSH MONDAL`, `RABIK WOOD MISTRI`, `RABINDRANATH KOLE`, `RAHUL MAITI`, `RAJA PANDIT`, `RAJKISHORE MAITY`, `RAJU DRIVER`, `RAJU MAITY`, `RAJU MITY (DRIVER)`, `RAKIB`, `RAKIB (WOOD MISTRI)`, `RIVU BAG`, `ROHIT SAMANTA`, `Rivu bag`, `S K HASANUR JAMAN`, `SAGAR MALLICK`, `SAIKAT BALLA`, `SAKIB`, `SALAUDDIN`, `SAMIR MRIDHA`, `SANJAY DAS`, `SANJAY MONDAL`, `SASTIBRATA`, `SHISHIR MONDAL`, `SHIV KUMAR RAVI DAS`, `SHYAMAPADA MONDAL`, `SIBU MALLIK`, `SISHU`, `SK. SANTU`, `SOHAIL`, `SOHAIL (WOOD MISTRI)`, `SOUMEN SANTRA`, `SOUMITRA GHOSH`, `SUBASH DEBNATH`, `SUBHADIP KHOWAR`, `SUBHADIP MAITY`, `SUBHAM GASWAMI`, `SUBHANKAR BREHMA`, `SUBHRA SHARMA`, `SUBRATA MONDAL`, `SUDIP HAZRA`, `SUDIPTA`, `SUDIPTA SANTRA`, `SUKAMAL BAR`, `SUKAMAL BOR`, `SUKANTA BHATTACHARJEE`, `SUMAN JAR`, `SUPRABHAT GARAI`, `SUPRIYA PANDA`, `SURJO BAG`, `SURYA`, `Saikat bolel`, `TAPAS PATHAK`, `TUSAR KANTI JANA`, `TUSHAR  KANTI JANA`, `TUSHAR KANTI JANA`, `TUSHAR KANTI KANA`, `WOOD MISTRI`, `YUSUF`

---

### 2.2 `3.INPUT GROCERY - KDPA\Meal Details Kdpa.xlsx`

Contains 3 sheets: `Lookup` *(hidden, 247 rows)*, `Data_New` *(2,132 date rows from `2024-03-01` to `2029-12-31`, of which `778` rows are populated between `2024-03-01` and `2026-11-30`)*, and `MonthSummary` *(static 2024 Mar–Dec summary)*.

#### Top 5 Head Rows (`Data_New` — Non-Empty Expense Rows)

| DATE | VEG/N VEG  | GROCERY | Total |
| :--- | ---: | ---: | ---: |
| `2026-11-30` | `900` | *(blank)* | `900` |
| `2026-11-27` | *(blank)* | `920` | `920` |
| `2026-11-25` | *(blank)* | `4705` | `4705` |
| `2026-11-23` | *(blank)* | `2045` | `2045` |
| `2026-11-22` | `240` | *(blank)* | `240` |

*(Raw rows 2–6 of `Data_New` hold future placeholder dates `2029-12-31` to `2029-12-27` with blank `VEG/N VEG ` and `GROCERY` cells.)*

#### Column Inventory (`Data_New`)

| # | Raw Header | Cleaned Name | Data Type | Unique Count (778 Valid Rows) | Purpose / Business Reason |
| :-: | :--- | :--- | :--- | ---: | :--- |
| 1 | `DATE` | `Date` | Date | `778` (of `2,132` total) | Calendar date of kitchen/canteen expense (`2024-03-01` to `2026-11-30` populated). |
| 2 | `VEG/N VEG ` *(trailing space)* | `Veg_NVeg_Amt` | Decimal / Numeric | *(Numeric)* | Daily spend on fresh vegetables, fish, meat, and perishables (`0` where blank). |
| 3 | `GROCERY` | `Grocery_Amt` | Decimal / Numeric | *(Numeric)* | Daily spend on dry rations, oil, rice, spices, and staples (`0` where blank). |
| 4 | `Total` | `Total_Amt` | Decimal / Numeric | *(Numeric)* | Recomputed cleanly in Power Query (`Veg_NVeg_Amt + Grocery_Amt`). |

---

## 3. Output Architecture (`Output\Meal Report.xlsx`)

### 3.1 Complete Power Query M Code (9 Queries)

#### 1. `PQ_Metadata` (Loaded to `Data_Staging!A1`)
```powerquery
let
    MfgFolder = Folder.Files("c:\Users\ASUS\Desktop\MIS Project\Test PQ\Meal Report\1.INPUT -#(00A0)MFG"),
    MfgXlsx = Table.SelectRows(MfgFolder, each Text.Lower([Extension]) = ".xlsx" and not Text.StartsWith([Name], "~$")),
    MfgSorted = Table.Sort(MfgXlsx, {{"Date modified", Order.Descending}}),
    LatestContent = MfgSorted{0}[Content],
    InfoNav = Excel.Workbook(LatestContent, null, true){[Item="Information", Kind="Sheet"]}[Data],
    InfoTyped = Table.TransformColumnTypes(InfoNav, {{"Column1", type text}, {"Column2", type text}}),
    GenAtRow = Table.SelectRows(InfoTyped, each [Column1] = "Report generated at"),
    MfgGenAt = if Table.RowCount(GenAtRow) > 0 then GenAtRow{0}[Column2] else "",
    GrocFolder = Folder.Files("c:\Users\ASUS\Desktop\MIS Project\Test PQ\Meal Report\3.INPUT GROCERY - KDPA"),
    GrocFile = Table.SelectRows(GrocFolder, each [Name] = "Meal Details Kdpa.xlsx"),
    GrocModStr = DateTime.ToText(GrocFile{0}[Date modified], "dd-MM-yy HH:mm"),
    Result = #table(type table [Metric = text, Value = text], {{"MFG_Generated_At", MfgGenAt}, {"Grocery_Modified_At", GrocModStr}})
in
    Result
```

#### 2. `Dim_Department` (Loaded to `Data_Staging!D1` + Data Model, 16 rows)
```powerquery
let
    Result = #table(
        type table [Department = text, Dept_Scope = text],
        {
            {"BOFFICE", "KDPA"}, {"KOFFICE", "KDPA"}, {"MISC", "KDPA"}, {"P12AMTA", "KDPA"},
            {"SALES", "KDPA"}, {"ScMisc", "KDPA"}, {"ScTLROOM", "KDPA"}, {"STORES", "KDPA"},
            {"TLROOM", "KDPA"}, {"TLROOM OT", "KDPA"}, {"AOFFICE", "Other Expected"},
            {"APLASTIC", "Other Expected"}, {"ScP12B", "Other Expected"}, {"ScSales", "Other Expected"},
            {"SubratM", "Other Expected"}, {"Unassigned", "Historical Unmapped"}
        }
    )
in
    Result
```

#### 3. `Dim_Operator_Dept` (Connection-Only Lookup, 60 Aug 2026 Operators)
```powerquery
let
    Result = #table(
        type table [Operator_Code = text, Department = text],
        {
            {"E0172", "BOFFICE"},
            {"E0013", "KOFFICE"}, {"E0031", "KOFFICE"}, {"E0042", "KOFFICE"}, {"E0154", "KOFFICE"}, {"E0214", "KOFFICE"}, {"E0417", "KOFFICE"},
            {"E0024", "MISC"}, {"E0029", "MISC"}, {"E0046", "MISC"}, {"E0053", "MISC"}, {"E0158", "MISC"}, {"E0282", "MISC"},
            {"E0292", "MISC"}, {"E0346", "MISC"}, {"E0395", "MISC"}, {"E0423", "MISC"}, {"E0436", "MISC"}, {"E0537", "MISC"}, {"E0575", "MISC"},
            {"E0353", "P12AMTA"},
            {"E0057", "SALES"}, {"E0471", "SALES"}, {"E0499", "SALES"},
            {"E0431", "ScMisc"}, {"E0532", "ScMisc"},
            {"E0433", "ScTLROOM"}, {"E0527", "ScTLROOM"}, {"E0553", "ScTLROOM"},
            {"E0396", "STORES"}, {"E0397", "STORES"},
            {"E0019", "TLROOM"}, {"E0023", "TLROOM"}, {"E0313", "TLROOM"}, {"E0330", "TLROOM"}, {"E0340", "TLROOM"},
            {"E0361", "TLROOM"}, {"E0464", "TLROOM"}, {"E0465", "TLROOM"}, {"E0494", "TLROOM"}, {"E0515", "TLROOM"},
            {"E0534", "TLROOM"}, {"E0538", "TLROOM"}, {"E0539", "TLROOM"}, {"E0543", "TLROOM"}, {"E0545", "TLROOM"},
            {"E0551", "TLROOM"}, {"E0563", "TLROOM"}, {"E0564", "TLROOM"}, {"E0565", "TLROOM"},
            {"E0027", "TLROOM OT"}, {"E0052", "TLROOM OT"}, {"E0186", "TLROOM OT"}, {"E0381", "TLROOM OT"}, {"E0459", "TLROOM OT"},
            {"E0478", "TLROOM OT"}, {"E0489", "TLROOM OT"}, {"E0513", "TLROOM OT"}, {"E0514", "TLROOM OT"}, {"E0517", "TLROOM OT"}
        }
    )
in
    Result
```

#### 4. `Master_MFG_Raw` (Connection-Only Master Query)
```powerquery
let
    Source = Folder.Files("c:\Users\ASUS\Desktop\MIS Project\Test PQ\Meal Report\1.INPUT -#(00A0)MFG"),
    FilteredFiles = Table.SelectRows(Source, each Text.Lower([Extension]) = ".xlsx" and not Text.StartsWith([Name], "~$")),
    ExtractSheets = Table.AddColumn(FilteredFiles, "SheetData", each Excel.Workbook([Content], true){[Item="Sheet0", Kind="Sheet"]}[Data]),
    KeepData = Table.SelectColumns(ExtractSheets, {"Name", "SheetData"}),
    Expanded = Table.ExpandTableColumn(KeepData, "SheetData",
        {"Site Code", "Start Date", "End Date", "Job Order Code", "Job Card No", "Date", "Finished Item Code", "Finished Item qty", "Operator Code", "Operator Desc", "Detail_Remarks"},
        {"Site Code", "Start Date", "End Date", "Job Order Code", "Job Card No", "Date", "Finished Item Code", "Finished Item qty", "Operator Code", "Operator Desc", "Detail_Remarks"}
    ),
    RemoveBlankTotal = Table.SelectRows(Expanded, each [Site Code] <> null and [Site Code] <> "" and [Site Code] <> "Site Code" and [Date] <> null),
    Typed = Table.TransformColumnTypes(RemoveBlankTotal, {
        {"Name", type text}, {"Site Code", type text}, {"Start Date", type date}, {"End Date", type date},
        {"Job Order Code", type text}, {"Job Card No", type text}, {"Date", type date}, {"Finished Item Code", type text},
        {"Finished Item qty", type number}, {"Operator Code", type text}, {"Operator Desc", type text}, {"Detail_Remarks", type text}
    }),
    Trimmed = Table.TransformColumns(Typed, {
        {"Site Code", Text.Trim, type text}, {"Operator Code", Text.Trim, type text}, {"Operator Desc", Text.Trim, type text}
    }),
    AddYear = Table.AddColumn(Trimmed, "Year", each Date.Year([Date]), Int64.Type),
    AddMonth = Table.AddColumn(AddYear, "Month", each {"Jan","Feb","Mar","Apr","May","Jun","Jul","Aug","Sep","Oct","Nov","Dec"}{Date.Month([Date])-1}, type text),
    AddSiteFlag = Table.AddColumn(AddMonth, "Site_Scope", each if [Site Code] = "SMJ_KDP" then "KDPA" else "Other Site", type text),
    AddQtyFlag = Table.AddColumn(AddSiteFlag, "Qty_Sign", each if [Finished Item qty] > 0 then "Positive" else "Zero", type text)
in
    AddQtyFlag
```

#### 5. `Fact_KDPA_Meals` (Child Query → `Data_Staging!G1` + Data Model, 26,218 rows)
```powerquery
let
    Source = Master_MFG_Raw,
    FilterKDPA = Table.SelectRows(Source, each [Site Code] = "SMJ_KDP"),
    Deduplicate = Table.Distinct(FilterKDPA, {"Site Code", "Date", "Operator Code", "Finished Item qty", "Detail_Remarks"}),
    AddMealCount = Table.AddColumn(Deduplicate, "Meal_Qty", each Int64.From(Number.RoundDown([Finished Item qty])), Int64.Type),
    MergeDept = Table.NestedJoin(AddMealCount, {"Operator Code"}, Dim_Operator_Dept, {"Operator_Code"}, "DeptJoin", JoinKind.LeftOuter),
    ExpandDept = Table.ExpandTableColumn(MergeDept, "DeptJoin", {"Department"}, {"Department"}),
    FillDept = Table.ReplaceValue(ExpandDept, null, "Unassigned", Replacer.ReplaceValue, {"Department"}),
    AddNewEmpSite = Table.AddColumn(FillDept, "Site", each if [Operator Code] = "E0154" then "NBKS" else [Site Code], type text),
    AddNewEmpFlag = Table.AddColumn(AddNewEmpSite, "Is_New_Employee", each if [Operator Code] = "E0154" and [Detail_Remarks] <> null and Text.Trim([Detail_Remarks]) <> "" then "New Employee" else "Regular", type text),
    SelectCols = Table.SelectColumns(AddNewEmpFlag, {"Date", "Site Code", "Site", "Department", "Operator Code", "Operator Desc", "Detail_Remarks", "Is_New_Employee", "Meal_Qty"})
in
    SelectCols
```

#### 6. `Master_Grocery_Raw` (Connection-Only Master Query)
```powerquery
let
    Source = Excel.Workbook(File.Contents("c:\Users\ASUS\Desktop\MIS Project\Test PQ\Meal Report\3.INPUT GROCERY - KDPA\Meal Details Kdpa.xlsx"), null, true),
    DataNewSheet = Source{[Item="Data_New", Kind="Sheet"]}[Data],
    Promoted = Table.PromoteHeaders(DataNewSheet, [PromoteAllScalars=true]),
    TrimCols = Table.TransformColumnNames(Promoted, Text.Trim),
    Renamed = Table.RenameColumns(TrimCols, {{"DATE", "Date"}, {"VEG/N VEG", "Veg_NVeg_Amt"}, {"GROCERY", "Grocery_Amt"}}),
    Typed = Table.TransformColumnTypes(Renamed, {
        {"Date", type date}, {"Veg_NVeg_Amt", type number}, {"Grocery_Amt", type number}, {"Total", type number}
    }),
    FilterNonEmpty = Table.SelectRows(Typed, each [Date] <> null and ([Veg_NVeg_Amt] <> null or [Grocery_Amt] <> null)),
    ReplaceNulls = Table.ReplaceValue(FilterNonEmpty, null, 0, Replacer.ReplaceValue, {"Veg_NVeg_Amt", "Grocery_Amt"}),
    CalcTotal = Table.RemoveColumns(ReplaceNulls, {"Total"}),
    AddTotal = Table.AddColumn(CalcTotal, "Total_Amt", each [Veg_NVeg_Amt] + [Grocery_Amt], type number),
    AddCatFlag = Table.AddColumn(AddTotal, "Expense_Type", each if [Veg_NVeg_Amt] > 0 and [Grocery_Amt] > 0 then "Both" else if [Veg_NVeg_Amt] > 0 then "Veg/N-Veg" else "Grocery", type text)
in
    AddCatFlag
```

#### 7. `Fact_Grocery_Expense` (Child Query → `Data_Staging!Q1` + Data Model, 778 rows)
```powerquery
let
    Source = Master_Grocery_Raw,
    SelectCols = Table.SelectColumns(Source, {"Date", "Veg_NVeg_Amt", "Grocery_Amt", "Total_Amt", "Expense_Type"})
in
    SelectCols
```

#### 8. `Dim_Calendar` (Dimension Query → `Data_Staging!W1` + Data Model, 4,383 rows: `2023-01-01`–`2034-12-31`)
```powerquery
let
    StartDate = #date(2023, 1, 1),
    EndDate = #date(2034, 12, 31),
    DateList = List.Dates(StartDate, Duration.Days(EndDate - StartDate) + 1, #duration(1, 0, 0, 0)),
    Tbl = Table.FromList(DateList, Splitter.SplitByNothing(), {"Date"}),
    Typed = Table.TransformColumnTypes(Tbl, {{"Date", type date}}),
    AddYear = Table.AddColumn(Typed, "Year", each Date.Year([Date]), Int64.Type),
    AddMonthNum = Table.AddColumn(AddYear, "MonthNum", each Date.Month([Date]), Int64.Type),
    AddMonth = Table.AddColumn(AddMonthNum, "Month", each {"Jan","Feb","Mar","Apr","May","Jun","Jul","Aug","Sep","Oct","Nov","Dec"}{Date.Month([Date])-1}, type text),
    AddDay = Table.AddColumn(AddMonth, "Day", each Date.Day([Date]), Int64.Type),
    AddWeekday = Table.AddColumn(AddDay, "Weekday", each {"Su","Mo","Tu","We","Th","Fr","Sa"}{Date.DayOfWeek([Date], Day.Sunday)}, type text)
in
    AddWeekday
```

#### 9. `Fact_Monthly_Summary` (Summary Child Query → `Data_Staging!AD1` + Data Model, 34 active months `2024-03`–`2026-12`)
```powerquery
let
    MealAgg = Table.Group(
        Table.AddColumn(Table.AddColumn(Fact_KDPA_Meals, "Year", each Date.Year([Date]), Int64.Type), "MonthNum", each Date.Month([Date]), Int64.Type),
        {"Year", "MonthNum"}, {{"Meal_Qty", each List.Sum([Meal_Qty]), Int64.Type}}
    ),
    GrocAgg = Table.Group(
        Table.AddColumn(Table.AddColumn(Fact_Grocery_Expense, "Year", each Date.Year([Date]), Int64.Type), "MonthNum", each Date.Month([Date]), Int64.Type),
        {"Year", "MonthNum"}, {{"Total_Amt", each List.Sum([Total_Amt]), type number}}
    ),
    Joined = Table.NestedJoin(GrocAgg, {"Year", "MonthNum"}, MealAgg, {"Year", "MonthNum"}, "M", JoinKind.FullOuter),
    Expanded = Table.ExpandTableColumn(Joined, "M", {"Year", "MonthNum", "Meal_Qty"}, {"M_Year", "M_MonthNum", "Meal_Qty"}),
    AddFinalYear = Table.AddColumn(Expanded, "Year_Final", each if [Year] <> null then [Year] else [M_Year], Int64.Type),
    AddFinalMonthNum = Table.AddColumn(AddFinalYear, "MonthNum_Final", each if [MonthNum] <> null then [MonthNum] else [M_MonthNum], Int64.Type),
    CleanCols = Table.SelectColumns(AddFinalMonthNum, {"Year_Final", "MonthNum_Final", "Meal_Qty", "Total_Amt"}),
    Renamed = Table.RenameColumns(CleanCols, {{"Year_Final", "Year"}, {"MonthNum_Final", "MonthNum"}}),
    FillZeroMeals = Table.ReplaceValue(Renamed, null, 0, Replacer.ReplaceValue, {"Meal_Qty"}),
    FillZeroExp = Table.ReplaceValue(FillZeroMeals, null, 0, Replacer.ReplaceValue, {"Total_Amt"}),
    AddMonth = Table.AddColumn(FillZeroExp, "Month", each {"Jan","Feb","Mar","Apr","May","Jun","Jul","Aug","Sep","Oct","Nov","Dec"}{[MonthNum]-1}, type text),
    Sorted = Table.Sort(AddMonth, {{"Year", Order.Ascending}, {"MonthNum", Order.Ascending}})
in
    Sorted
```

### 3.2 Power Pivot Data Model & 13 DAX Measures

- **Relationships (1-to-Many):**
  - `Dim_Calendar[Date]` (`1`) ──► `Fact_KDPA_Meals[Date]` (`*`)
  - `Dim_Calendar[Date]` (`1`) ──► `Fact_Grocery_Expense[Date]` (`*`)
  - `Dim_Department[Department]` (`1`) ──► `Fact_KDPA_Meals[Department]` (`*`)
- **DAX Measures:**

```dax
Meal Count := SUM(Fact_KDPA_Meals[Meal_Qty])
Total Exp := SUM(Fact_Grocery_Expense[Total_Amt])
Monthly Meal Count := CALCULATE([Meal Count], ALL(Fact_KDPA_Meals[Site Code]), ALL(Fact_KDPA_Meals[Site]), ALL(Fact_KDPA_Meals[Department]), ALL(Fact_KDPA_Meals[Operator Code]), ALL(Fact_KDPA_Meals[Operator Desc]), ALL(Fact_KDPA_Meals[Detail_Remarks]), ALL(Fact_KDPA_Meals[Is_New_Employee]), ALL(Dim_Department))
Meal Cost Per Head := DIVIDE([Total Exp], [Monthly Meal Count], 0)
Recovery := [Meal Count] * [Meal Cost Per Head]
VEG/N VEG := SUM(Fact_Grocery_Expense[Veg_NVeg_Amt])
GROCERY := SUM(Fact_Grocery_Expense[Grocery_Amt])
Total := SUM(Fact_Grocery_Expense[Total_Amt])

Sum Meal Count := SUM(Fact_Monthly_Summary[Meal_Qty])
Sum Total Exp := SUM(Fact_Monthly_Summary[Total_Amt])
Sum Cost Per Head := DIVIDE([Sum Total Exp], [Sum Meal Count], 0)

New Emp Meal Count := CALCULATE([Meal Count], Fact_KDPA_Meals[Is_New_Employee]="New Employee")
New Emp Recovery := [New Emp Meal Count] * [Meal Cost Per Head]
```

---

## 4. Per-Sheet Specifications

### 4.1 Sheet 1: `Summary Monthly Expense`
- **PivotTable:** `PT_Summary_Monthly` at `A2` | Row Fields: `Year`, `Month` (sorted via Custom List) | Values: `Meal Count` (`0`), `Total Exp` (`"INR "#,##0`), `Meal Cost Per Head` (`0.00`) | Tabular, Repeat All Item Labels ON, Subtotals OFF, Grand Totals OFF, `TableStyle2 = ""`.
- **Formulas:** `A1` (`MFG` `INDEX/MATCH`), `E1` (`Grocery` `INDEX/MATCH`), `G1` (`="Last Run on - "&TEXT(NOW(),"dd-mm-yy hh:mm")`).
- **CF (`$A$3:$E$50`, `StopIfTrue = False`):** `=AND($A3<>"",MOD(ROW(),2)=0)` (`#F2F2F2`), `=AND($A3<>"",MOD(ROW(),2)=1)` (`#FFFFFF`), `=$A3<>""` (`#D9D9D9` border).
- **Slicer:** `Slicer_Year_Summary` (`Year`, 1 col, items `2024`, `2025`, `2026`; default `2026`).
- **Verified 2026 Totals:** `Jan: 1510 | INR 46,211 | 30.60` … `Aug: 1607 | INR 60,333 | 37.54` … `Nov: 1504 | INR 57,013 | 37.91`, `Dec: 734 | INR 0 | 0.00`.

### 4.2 Sheet 2: `Monthly Expense`
- **PivotTable:** `PT_Monthly_Expense` at `A2` (plus `PT_Monthly_KPI` at `Data_Staging!AJ1` with Grand Totals OFF) | Row Field: `Date` (`dd-mm-yy`, sorted Descending) | Values: `VEG/N VEG` (`0`), `GROCERY` (`0`), `Total` (`0`) | Tabular, Subtotals OFF, Column Grand Totals ON.
- **Formulas:** `A1`, `F1`, `J1` metadata; `F3 =SUBTOTAL(9,Data_Staging!AL2:AL100)` (`INR 60,333`); `G3` (`2026`); `F5` (`Aug`); `G5 =IFERROR(F3/SUBTOTAL(9,Data_Staging!AM2:AM100),0)` (`INR 37.54`).
- **CF (`$A$3:$D$40`, `StopIfTrue = False`):** `=$A3<>""` (thin black border + white fill), `=$A3="Grand Total"` (bold + white fill).
- **Slicers:** `Slicer_Month_Daily` (2 cols, `Jan`–`Dec`, default `Aug`), `Slicer_Year_Daily` (1 col, **all 12 years** `2023`–`2034` via `Dim_Calendar`, default `2026`).
- **Verified Aug 2026 Totals:** `22` rows (`31-08-26` to `01-08-26`), `Grand Total: 30735 | 29598 | 60333`.

### 4.3 Sheet 3: `Employee Attendance`
- **PivotTable:** `PT_Employee_Attendance` at `A2` (Row `2` hidden to match PDF; Rows `3–4` display `1..31 | Total` and `Department | Operator Code | Operator Desc | Sa..Mo`; `PT_Att_KPI` at `Data_Staging!AO1`).
- **Settings:** Tabular, Repeat All Item Labels ON, Subtotals OFF, Column & Row Grand Totals ON (`GrandTotalName = "Total"`), `DisplayNullString = True`, `NullString = "0"`.
- **Formulas:** `A1`, `N1`, `AA1` metadata; `AR1 =AK4&"'"&AL4` (`Aug'2026`); KPI `AK3:AM6` (`Month`, `Year`, `Meal Cost Per Head`, `Total Meal`, `Meal Count`).
- **CF (`$A$5:$AI$130`, `StopIfTrue = False`):** `=$A5<>""` (light border), `=$A5="Total"` (bold + black border).
- **Slicers:** `Month` (2 cols, `Aug`), `Year` (2 cols, `2023`–`2034`, `2026`), `Department` (3 cols, all 16 items from `Dim_Department`), `Operator Desc` (2 cols).
- **Verified Aug 2026 Totals:** `60` active operators across `31` days, `Total = 1607`.

### 4.4 Sheet 4: `KDPA Employee Recovery`
- **PivotTable:** `PT_Employee_Recovery` at `A2` (`PT_Rec_KPI` at `Data_Staging!AT1`) | Row Fields: `Site Code`, `Department`, `Operator Code`, `Operator Desc` | Values: `Meal count` (`0`), `Recovery` (`0`) | Tabular, Repeat All Item Labels ON, Subtotals OFF, Column Grand Totals ON.
- **Formulas:** `A1`, `E1`, `H1` metadata; `L1 =H4&"'"&I4` (`Aug'2026`); KPI `H3:J6`.
- **CF (`$A$3:$F$130`, `StopIfTrue = False`):** `=$A3<>""` (light border), `=$A3="Grand Total"` (bold + black border).
- **Slicers:** `Month` (2 cols, `Aug`), `Year` (1 col, `2023`–`2034`, `2026`), `Department` (1 col, all 16 items).
- **Print Setup:** Landscape, 1 page wide × automatic tall (`PrintTitleRows = '$2:$2'`), 2 pages.
- **Verified Aug 2026 Totals:** `60` operators, `Grand Total: Meal count = 1607`, `Recovery = 60333`.

### 4.5 Sheet 5: `KDPA New Employee Recovery`
- **PivotTable:** `PT_New_Employee_Recovery` at `A2` (`PT_New_KPI` at `Data_Staging!AY1`) | Row Fields: `Site` (`NBKS`), `Operator Desc` (`NEWEMPLOYEE KADAPARA`), `Detail_Remarks` | Values: `New Emp Meal Count` (`Meal Count`, `0`), `New Emp Recovery` (`Recovery`, `0`) | Tabular, Repeat All Item Labels ON, Subtotals OFF, Column Grand Totals ON.
- **Formulas:** `A1`, `E1`, `H1` metadata; `K1 =G3&"'"&H3` (`Aug'2026`); KPI `G2:I5`.
- **CF (`$A$3:$E$80`, `StopIfTrue = False`):** `=$A3<>""` (light border), `=$A3="Grand Total"` (bold + black border).
- **Slicers:** `Month` (2 cols, `Aug`), `Year` (1 col, `2023`–`2034`, `2026`).
- **Verified Aug 2026 Totals:** `AMAL MISTRI (1 | 38)`, `TUSHAR KANTI JANA (51 | 1915)`, `WOOD MISTRI (1 | 38)`, `Grand Total (53 | 1990)`.
