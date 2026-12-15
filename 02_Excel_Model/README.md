# 02_Excel_Model — Excel Finance Model (Modules 1–8)

**File:** `Finance_FPA_Model_FY2025-26.xlsx`. It covers FY 2025-26 for Nilgiri Lane Retail Pvt. Ltd., a fictional company, and all of its data is synthetic.

Every number in the model is a live Excel formula that is compatible with Excel 2013. The formulas use SUMIFS, COUNTIFS, INDEX-MATCH, IFERROR, SUMPRODUCT and EDATE/EOMONTH. The model doesn't use XLOOKUP, FILTER, UNIQUE, IFS or MAXIFS. The source CSVs in `01_Source_Data` are read but never changed.

## Sheets

| Sheet | Module | Contents |
|---|---|---|
| Cover | — | Sheet guide, conventions, model status |
| Summary | MIS | KPIs, 12-month trend, AR/AP ageing snapshot, status of checks |
| Assumptions | Inputs | Report date, tax rate, bank date tolerance, variance threshold, forecast assumptions. Yellow cells are inputs |
| Data_Checks | 1 | 35 live data-quality checks: row counts, duplicates, broken links, Net + Tax = Total, dates, over-payments |
| AP_Summary | 2 | AP outstanding, ageing buckets, vendor-wise ageing, top 5 overdue vendors |
| AR_Summary | 3 | AR outstanding, ageing buckets, customer-wise ageing, top 5 overdue customers, segment summary |
| Bank_Reconciliation | 4 | Reconciliation statement (difference ₹0.00), match summary, auto-listed exception register with a treatment for each item |
| Expense_Analysis | 5 | Expenses by month × category, cost by department × month, vendor bills by category |
| PnL | 6 | Monthly P&L: revenue, COGS, gross profit, opex lines, EBIT, finance cost, tax, net profit, margins |
| Budget_vs_Actual | 7 | Monthly revenue and department expense variances, variance %, F/U flag, auto comments, variance heat-map. A zero budget shows "n.a." |
| Cash_Flow | 8 | Monthly opening cash, inflows, outflows, closing cash, roll-forward checks, book vs bank |
| Cash_Forecast | 8 | Next-month (April 2026) cash forecast based on AR/AP due dates, collection %, recurring costs, GST and commitments |
| Test_Log | 10 | Guide test cases and control totals with PASS/FAIL. Power BI and Infosys checks are PENDING until Day 2 |
| Vendor_Master … Monthly_Budget | 1 | The 12 source tables as Excel Tables. Navy headers are source columns; orange headers are calculated columns |

## Key results (as at 31-Mar-2026)

| Item | Value |
|---|---:|
| Revenue | ₹6,77,40,096.61 |
| Gross profit (42.0%) | ₹2,84,50,896.61 |
| Operating profit | ₹43,27,469.73 |
| Net profit after 25.17% tax | ₹28,45,388.10 |
| AR outstanding (60% overdue) | ₹1,06,33,048.00 |
| AP outstanding (43% overdue) | ₹63,95,116.00 |
| Closing cash: book / bank | ₹72,27,745.17 / ₹65,02,495.11 |
| Bank reconciliation | RECONCILED (7 reconciling items) |
| April 2026 forecast closing cash | ₹80,99,062.72 |

## How the workbook is built and tested

Run `scripts/build_all.sh` from WSL. It needs Python with `openpyxl` and Microsoft Excel on Windows.

1. **`build_excel_model.py`** writes the workbook with all its formulas.
2. **`excel_calculate_values.ps1`**: Microsoft Excel opens the workbook read-only, recalculates every formula and exports the results. This step works even when Office isn't activated.
3. **`store_excel_values.py`** stores Excel's calculated results in the `.xlsx` as cached values. The file then shows numbers in any viewer, and Power BI can read them. The workbook still recalculates fully whenever it's opened.
4. **`test_excel_model.py`** recomputes every figure from the CSVs in plain Python and compares it with Excel's results. It writes `08_Testing/Excel_Model_Test_Report.md`. The latest run passed all 59 tests with none failing.

> **Note about this PC:** the installed Microsoft Office 2013 is not activated (Excel shows "Product Activation Failed").
> Excel can open and calculate the workbook, but it cannot save it in this mode. That is why the build stores Excel's
> values through step 3 instead of saving from Excel. To edit and save the workbook in Excel, Office needs to be activated.
