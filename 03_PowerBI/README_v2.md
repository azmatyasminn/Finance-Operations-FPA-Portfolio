# 03_PowerBI — MIS Dashboard (Module 9), README version 2

> Updated README, current as of 15-Dec-2026. The original `README.md` is kept unchanged as the historical record.
>
> What changed from the original:
> - `FPA_Dashboard.pbix` now exists. It was exported on 14-Dec-2026 and validated, so it is listed in the Files table.
> - Step 4 of "How to open" describes the PBIX instead of a manual Save As.
> - The build-script row now warns that the script overwrites the project.
>
> Everything else is unchanged.

Power BI dashboard for **Nilgiri Lane Retail Pvt. Ltd. (fictional)**, FY 2025-26. All data is **SIMULATED**.
It reads the same CSVs as the Excel model (`01_Source_Data`). Every figure was checked against the Excel model: **299 of 299 checks passed** (`08_Testing/PowerBI_Test_Report.md`).

## Files

| File / folder | What it is |
|---|---|
| `FPA_Dashboard.pbix` | **Easiest to open or share:** the whole dashboard in one file, with its data included. It was exported from the PBIP on 14-Dec-2026. Validation: 6 pages, 59 visuals, 18 tables, 57 measures and 15 relationships, all identical to the PBIP. 299 / 299 checks vs Excel passed on 14-Dec-2026 and again on 15-Dec-2026 (`08_Testing/Rerun_2026-12-14/PBIX_Validation_Summary.md`). |
| `FPA_Dashboard.pbip` | The Power BI Project, the text-based source form of the dashboard. Open it in Power BI Desktop to inspect or edit the definition files. |
| `FPA_Dashboard.SemanticModel/` | The data model: Power Query (M), 18 tables, 15 relationships, 57 DAX measures and the DAX calculated columns. `model.bim` holds the definition. `.pbi/cache.abf` holds the loaded data, so the report opens with numbers. |
| `FPA_Dashboard.Report/` | 6 report pages with 59 visuals (PBIR folder format, as saved by Power BI Desktop) |
| `DAX_Measures.md` | Every measure, calculated column and calculated table, with its DAX |
| `Data_Model.md` | Relationship map, table list and design notes |
| `screenshots/` | One PNG per page, captured from Power BI Desktop after refresh |
| `scripts/build_powerbi_project.py` | Generates the whole project from code. **Re-running it overwrites the validated PBIP definition files, so do not run it on this project.** |
| `scripts/pbi_tools.ps1` | Automation helper: open, refresh, run DAX, screenshot and close a Power BI Desktop instance |
| `scripts/validation_queries.dax`, `validate_powerbi.py`, `run_validation.sh` | The Excel vs Power BI test suite |
| `scripts/export_model_docs.py` | Regenerates `DAX_Measures.md` and `Data_Model.md` from `model.bim` |

## How to open

1. Install Power BI Desktop (free). This was tested with version 2.160 (Nov 2026).
2. Double-click `FPA_Dashboard.pbix`, or `FPA_Dashboard.pbip` for the source project. The pages open with data already loaded.
   - **In a fresh clone from GitHub**, the PBIP has no data cache, because `.pbi/cache.abf` is excluded by `.gitignore`.
   - To load data into the PBIP there, refresh it (step 3).
   - The PBIX always includes its data.
3. If the project folder is not `C:\Users\555\Finance-Project`, go to **Home → Transform data → Edit parameters**, set `SourceFolder` to your `01_Source_Data` folder (keep the trailing `\`), then click **Close & Apply → Refresh**.
4. The single shareable file `FPA_Dashboard.pbix` already exists, so no Save As is needed. To check it again, see `08_Testing/Rerun_2026-12-14/PBIX_Validation_Summary.md`.

> When saving, Power BI may offer to *"Upgrade your semantic model format into TMDL"*. Choose **not** to upgrade if you want `scripts/build_powerbi_project.py` and `export_model_docs.py` to keep working, because they read and write `model.bim`.

## Report pages

| # | Page | What it shows | Key checks to demo |
|---|---|---|---|
| 1 | **Executive Overview** | KPI cards (Revenue, Gross Profit, Net Profit, Closing Cash, AR, AP), revenue vs budget, GP/NP trend, book vs bank cash, ratios, control status | Revenue ₹6,77,40,097; Net profit ₹28,45,388; "RECONCILED" |
| 2 | **AP & AR** | Outstanding, overdue and overdue %, ageing charts, DSO/DPO, customer and vendor tables sorted by overdue | AR ₹1,06,33,048 (60.0% overdue); AP ₹63,95,116 (42.7% overdue) |
| 3 | **Budget vs Actual** | Revenue and expense budget vs actual, variance %, department variance table with a status column | Store Expansion: zero budget gives blank % and "Unbudgeted spend" |
| 4 | **Cash Flow** | Opening, inflows, outflows and closing cash, monthly chart, cash-balance trend, net flow by type and month, April-2026 forecast | Closing ₹72,27,745 (book) vs ₹65,02,495 (bank); forecast ₹80,99,063 |
| 5 | **Expense Analysis** | Department slicer, monthly P&L lines, expenses by category, department × month cost matrix | Use the slicer to filter the whole page |
| 6 | **P&L & Reconciliation** | P&L matrix (expand the groups to see each line), bank reconciliation statement, 7 reconciling items, duplicate-invoice check | Difference ₹0.00; INV-2526-0043 listed as duplicate |

The guide asked for 5 pages. Page 6 was added so the P&L, bank reconciliation and data-quality checks can also be shown in Power BI.

## Business rules (same as the Excel model)

- **Revenue** = Sales `NetAmount` (excl. GST), with duplicate InvoiceID INV-2526-0043 counted once. **COGS** = vendor bills of category *Inventory Purchase*.
- **AR / AP outstanding** = invoice total (incl. GST) − receipts / payments allocated to it. **Overdue days** = report date (31-Mar-2026) − due date, only when an amount is outstanding. Ageing buckets: Not due, 1-30, 31-60, 61-90, 90+.
- **DSO / DPO** = outstanding ÷ total billed (incl. GST) × 365.
- **Budget variance** = actual − budget. Revenue above budget is favourable; expense above budget is unfavourable. A zero budget gives blank %, and any spend against it is marked *Unbudgeted spend*.
- **Cash** comes from the cashbook (direct method). Opening cash is ₹75,00,000 (`Opening_Balances.csv`).
- **Bank reconciliation** matches on Reference + amount, with a 5-day date tolerance. The source data is never changed.
- **Forecast** (April 2026) applies collection % by ageing bucket, pays AP due plus 80% of overdue AP, adds the 3-month average of recurring costs, GST payable, ₹3,00,000 committed project spend and the reconciliation items still to be booked. It is an estimate, not a guarantee.

## Click-by-click: build the same dashboard by hand

Use this to rebuild the model manually, for practice or an interview demo. The generated project above already contains all of it.

1. **Load data:** *Home → Get data → Text/CSV*. Load each CSV from `01_Source_Data`. In *Transform data*, check the column types: dates as *Date*, amounts as *Decimal number*.
2. **Remove the duplicate invoice:** in Power Query select `Sales_Invoices`, right-click the `InvoiceID` header → *Remove duplicates*. Rename the queries to `Sales`, `Bills`, `Receipts` and so on, as in `Data_Model.md`.
3. **Date table:** *New source → Blank query*, then paste the `DimDate` M code from `model.bim`, or use *Modeling → New table* with `CALENDAR(DATE(2025,4,1), DATE(2026,3,31))`. Mark it as the date table (*Table tools → Mark as date table*). Sort `MonthName` by `MonthKey`.
4. **Settings table:** *Home → Enter data*. Create one row with ReportDate 31-03-2026, TaxRate 0.2517, DateTolerance 5 and the forecast percentages from the Excel Assumptions sheet.
5. **Relationships:** in *Model view*, drag each key from the many side to the one side as listed in `Data_Model.md`. Keep them all single-direction and many-to-one.
6. **Calculated columns:** in *Data view*, select `Sales` and use *New column* for `Received`, `Outstanding`, `OverdueDays`, `AgeingBucket`, `BucketOrder` and `Status`. Repeat for `Bills` (`Paid` …). Then add the Cashbook and Bank_Statement matching columns. Copy the DAX from `DAX_Measures.md`.
7. **Measures:** *Home → Enter data* creates an empty `_Measures` table. Then use *New measure* for each measure in `DAX_Measures.md`, and set the format and display folder in the *Properties* pane.
8. **Pages:** add the 6 pages listed above. For each visual, pick it in *Visualizations*, drag the fields shown in the screenshots, and set the title in *Format → General → Title*. For month axes, sort by `MonthName` ascending (*More options … → Sort axis*).
9. **Check:** compare the KPI cards with Excel's `Summary` sheet, or run `scripts/run_validation.sh` (see below).

## Re-running the automated build and tests (WSL)

```bash
python3 03_PowerBI/scripts/build_powerbi_project.py      # rebuild definition files (removes the saved PBIR copy)
T='C:\Users\555\Finance-Project\03_PowerBI\scripts\pbi_tools.ps1'
PID=$(powershell.exe -NoProfile -ExecutionPolicy Bypass -File "$T" -Action open -Path 'C:\Users\555\Finance-Project\03_PowerBI\FPA_Dashboard.pbip' | tr -d '\r')
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "$T" -Action refresh -ProcId $PID   # after the window has loaded
PYTHONPATH=<folder with openpyxl> bash 03_PowerBI/scripts/run_validation.sh $PID            # writes 08_Testing/PowerBI_Test_Report.md
python3 03_PowerBI/scripts/export_model_docs.py
```

## Known limitations (honest notes)

- The ageing charts include an empty **"Settled"** bar (₹0) for fully paid documents. It is harmless; a visual-level filter can hide it.
- For the department slicer, revenue in `PnL_Entries` is tagged to *D01 Sales & Marketing*, because the source data has no department on sales invoices.
- Card labels show the measure names, which were given business-friendly names for this reason.
- Monthly tax is calculated as PBT × 25.17% for each month, so loss months show a negative tax line. Excel does the same; the full-year figure is what matters.
- The file was not published to the Power BI Service: that needs a Microsoft work account and is outside this offline prototype.
