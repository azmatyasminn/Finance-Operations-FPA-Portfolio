# Test Summary — Module 10

Status as of 04-Dec-2026. Each line points to the detailed evidence.

| # | Test area | Method | Result | Evidence |
|---:|---|---|---|---|
| 1 | Excel model calculations | `02_Excel_Model/scripts/test_excel_model.py` recalculates every figure from the CSVs in plain Python and compares it with Excel's own calculated values (workbook opened read-only) | **PASS: 59 / 59** | `Excel_Model_Test_Report.md` |
| 2 | Guide test cases in the workbook | Excel `Test_Log` sheet, live formulas | **23 PASS, 0 FAIL, 2 PENDING** | Test_Log sheet |
| 3 | Excel vs Power BI totals (Test_Log #24) | `03_PowerBI/scripts/run_validation.sh`: 11 DAX queries against the refreshed Power BI model, compared with Excel and the CSVs | **PASS: 299 / 299** | `PowerBI_Test_Report.md`, raw output `PowerBI_DAX_Output.txt` |
| 4 | Power BI report renders | All 6 pages opened in Power BI Desktop after refresh and captured. The saved project was reopened without refresh to confirm the cached data loads. | **PASS** | `03_PowerBI/screenshots/` |
| 5 | Source data unchanged | Each CSV compared byte-for-byte with `01_Source_Data/_Original_Backup/` | **PASS: 12 / 12 identical** | this summary |
| 6 | Infosys source check (Test_Log #25) | Each of 142 figures found on its cited annual-report page; 34 comparatives vs original report; 32 statement ties; Excel-evaluated workbook = Python | **PASS: 297 / 297** | `Infosys_Test_Report.md` |

## Guide test cases: where each is proven

| Guide requirement | Excel | Power BI |
|---|---|---|
| AP partial payment (₹50,000 − ₹20,000 = ₹30,000, 10 days overdue) | Test_Log #1–2 | Checks 295–297 |
| AR partial receipt (₹80,000 − ₹50,000 = ₹30,000) | Test_Log #3 | Checks 293–294 |
| Duplicate invoice flagged, not counted twice | Test_Log #4–5 | Row-count check + DQ_Duplicate_Invoices |
| Unmatched bank charge becomes an exception | Test_Log #6 | Item SVC-CHG-MAR2026 |
| Timing differences still match | Test_Log #7 | Bank rec items + difference 0 |
| Bank data not changed to force reconciliation | Test_Log #8 | Bank balance = raw statement |
| Reconciliation difference = 0 | Test_Log #9 | Rec: Difference = 0.00 |
| Cash flow: opening + in − out = closing | Test_Log #10–11 | 12 monthly opening/closing checks |
| Zero budget: no divide-by-zero, defined treatment | Test_Log #12–13 | D06 variance % blank, "Unbudgeted spend" |
| Control totals (revenue, GP, EBIT, PBT, AR, AP, GST) | Test_Log #14–23 | KPI checks 1–24, forecast GST |

## Note on the two PENDING rows in the workbook

Rows #24 and #25 of `Test_Log` were written as PENDING when the workbook was built (Day 1).

- **#24 (Excel vs Power BI)** is now proven by the 299-check report.
- **#25 (Infosys)** is now proven by `Infosys_Test_Report.md` (297 checks).

The workbook was not changed to update these labels for two reasons. The user saved the workbook themselves after it was built, and Excel on this PC cannot save while Office is not activated. To update the labels, open the workbook in activated Excel and change `Test_Log` rows #24 and #25 to PASS, with references to `08_Testing/PowerBI_Test_Report.md` and `08_Testing/Infosys_Test_Report.md`.
