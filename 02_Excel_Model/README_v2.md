# 02_Excel_Model — Excel Finance Model (Modules 1–8), README version 2

> Updated README, current as of 15-Dec-2026. The original `README.md` is kept unchanged as the historical record.
>
> What changed from the original:
> - The v2 workbook is described.
> - The Test_Log status is corrected (the original said "PENDING until Day 2").
> - The build section now warns that it overwrites the validated workbook.
> - The installed version is recorded as Microsoft Office 2016, as confirmed by the user on 15-Dec-2026. The original said Office 2013.

## Which file to use

| File | Use it for | Test_Log status |
|---|---|---|
| `Finance_FPA_Model_FY2025-26_v2.xlsx` | **Use this one.** It is identical to the original except for Test_Log rows #24 (Excel vs Power BI totals) and #25 (Infosys source check), which are set to PASS. Those checks were run on Day 2 (299 / 299 and 297 / 297) | 25 PASS, 0 FAIL, 0 PENDING |
| `Finance_FPA_Model_FY2025-26.xlsx` | Original, kept unchanged as the historical record | 23 PASS, 0 FAIL, 2 PENDING. The two rows were written as PENDING on Day 1, before the Power BI and Infosys checks existed |

**Verified on 15-Dec-2026** (see `05_Reports/Final_Project_Audit_Report.md` §11):
- Both workbooks have 25 sheets and 10,999 formulas, with no error values.
- The only cells that differ between them are the 8 Test_Log cells in rows 28–29.

Both models cover FY 2025-26 for Nilgiri Lane Retail Pvt. Ltd., a fictional company. All of its data is synthetic.

## Formulas

- Every number in the model is a live Excel formula that is compatible with Excel 2013. That is a design target, so the model also works in older Excel. The values were calculated by Microsoft Excel 2016, part of the Office 2016 installed on the build PC.
- The formulas use SUMIFS, COUNTIFS, INDEX-MATCH, IFERROR, SUMPRODUCT and EDATE/EOMONTH. The model doesn't use XLOOKUP, FILTER, UNIQUE, IFS or MAXIFS; this was re-checked on 15-Dec-2026.
- The source CSVs in `01_Source_Data` are read but never changed.
- 621 formulas in Bank_Statement, Cashbook and Bank_Reconciliation have no stored result. They are `IF(…,"")` formulas that are meant to show a blank; they are not errors. Excel fills them when it recalculates on open.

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
| Test_Log | 10 | Guide test cases and control totals with PASS/FAIL. Rows #24 and #25 show PASS in the v2 workbook and PENDING in the original (see above) |
| Vendor_Master … Monthly_Budget | 1 | The 12 source tables as Excel Tables. Navy headers are source columns; orange headers are calculated columns |

## Key results (as at 31-Mar-2026)

These figures are the same in both workbooks and match the Power BI dashboard (299 / 299 checks).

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

## Testing (safe to run)

`scripts/test_excel_model.py` recomputes every figure from the CSVs in plain Python and compares it with the values stored in the workbook. It needs `openpyxl`.

**It writes `08_Testing/Excel_Model_Test_Report.md`.** To keep the recorded report, run it on a copy of the project folder.

| Date | Original workbook | v2 workbook |
|---|---|---|
| 04-Dec-2026 (baseline) | 59 passed, 0 failed | — |
| 05-Dec-2026 | 59 / 59 | 59 / 59 |
| 14-Dec-2026 | 59 / 59 | 59 / 59 |
| 15-Dec-2026 | 59 / 59 | 59 / 59 |

The re-run reports are in `08_Testing/Rerun_2026-12-05/`, `Rerun_2026-12-14/` and `Rerun_2026-12-15/`.

## How the workbook was built (do not re-run)

> **Warning:** `scripts/build_all.sh` rebuilds `Finance_FPA_Model_FY2025-26.xlsx` from scratch and **overwrites the validated original**. It does not produce the v2 workbook. Do not run it on this project. It is kept to show how the model was made.

1. **`build_excel_model.py`** writes the workbook with all its formulas.
2. **`excel_calculate_values.ps1`**: Microsoft Excel opens the workbook read-only, recalculates every formula and exports the results.
   - On 05-Dec-2026, this step failed on this PC with "Cannot index into a null array".
   - The cause: this PC's Excel automation interface no longer returns formula text.
   - Excel still recalculates and returns values, so no result is affected.
3. **`store_excel_values.py`** stores Excel's calculated results in the `.xlsx` as cached values, so the file shows numbers in any viewer.
4. **`test_excel_model.py`** runs the tests described above.

> **Note about this PC:**
> - Microsoft Office is not activated: Excel shows "Product Activation Failed". Excel can open and recalculate the workbook, but it cannot save it, which is why step 3 stores Excel's values instead of saving from Excel.
> - The installed version is **Microsoft Office 2016**, as confirmed by the user on 15-Dec-2026. This matches the internal version 16.0 that Excel's automation interface reported on 05-Dec-2026.
>   - The original README and the generated test reports say "Office 2013" or "Excel 2013". That is a labelling error; it doesn't affect any result.
>   - The formulas are deliberately Excel 2013-compatible.
