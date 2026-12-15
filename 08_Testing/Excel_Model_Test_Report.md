# Excel Model — Independent Test Report

- Workbook: `02_Excel_Model/Finance_FPA_Model_FY2025-26.xlsx` (values calculated by Microsoft Excel 2013)
- Method: every figure recomputed from the source CSVs in plain Python and compared with Excel's saved results.
- Run date: 2026-12-04
- **Result: 59 passed, 0 failed**

| Area | Test | Expected | Excel | Result |
|---|---|---:|---:|:---:|
| AR | Invoice rows in workbook | 72 | 72 | PASS |
| AR | Every invoice: Include, Outstanding, OverdueDays, AgeingBucket | 0 | 0 | PASS |
| AP | Every bill: Outstanding, OverdueDays, AgeingBucket | 0 | 0 | PASS |
| AR | AR ageing bucket Not due | 4,252,130.00 | 4,252,130.00 | PASS |
| AP | AP ageing bucket Not due | 3,667,086.00 | 3,667,086.00 | PASS |
| AR | AR ageing bucket 1-30 | 1,407,290.00 | 1,407,290.00 | PASS |
| AP | AP ageing bucket 1-30 | 169,122.00 | 169,122.00 | PASS |
| AR | AR ageing bucket 31-60 | 1,872,542.00 | 1,872,542.00 | PASS |
| AP | AP ageing bucket 31-60 | 1,904,542.00 | 1,904,542.00 | PASS |
| AR | AR ageing bucket 61-90 | 770,586.00 | 770,586.00 | PASS |
| AP | AP ageing bucket 61-90 | 530,230.00 | 530,230.00 | PASS |
| AR | AR ageing bucket 90+ | 2,330,500.00 | 2,330,500.00 | PASS |
| AP | AP ageing bucket 90+ | 124,136.00 | 124,136.00 | PASS |
| AR | AR_Summary: outstanding per party (18 parties) | 0 | 0 | PASS |
| AR | AR_Summary: max days overdue per party | 0 | 0 | PASS |
| AR | AR_Summary: top overdue party | Rathore Trading House | Rathore Trading House | PASS |
| AP | AP_Summary: outstanding per party (15 parties) | 0 | 0 | PASS |
| AP | AP_Summary: max days overdue per party | 0 | 0 | PASS |
| AP | AP_Summary: top overdue party | Delhi Electro Accessories | Delhi Electro Accessories | PASS |
| Bank rec | Every cashbook row: MatchStatus | 0 | 0 | PASS |
| Bank rec | Every bank row: MatchStatus | 0 | 0 | PASS |
| Bank rec | Balance per bank statement | 6,502,495.11 | 6,502,495.11 | PASS |
| Bank rec | Deposits in transit | 2,031,016.00 | 2,031,016.00 | PASS |
| Bank rec | Outstanding cheques | -1,342,958.00 | -1,342,958.00 | PASS |
| Bank rec | Balance per cashbook | 7,227,745.17 | 7,227,745.17 | PASS |
| Bank rec | Adjusted bank balance | 7,190,553.11 | 7,190,553.11 | PASS |
| Bank rec | Adjusted cashbook balance | 7,190,553.11 | 7,190,553.11 | PASS |
| Bank rec | Status | RECONCILED | RECONCILED | PASS |
| Bank rec | Exceptions listed | 7 | 7.00 | PASS |
| P&L | Revenue: all 12 months | 0 | 0 | PASS |
| P&L | Cost of goods sold (COGS): all 12 months | 0 | 0 | PASS |
| P&L | Total operating expenses: all 12 months | 0 | 0 | PASS |
| P&L | Finance costs: all 12 months | 0 | 0 | PASS |
| P&L | FY revenue | 67,740,096.61 | 67,740,096.61 | PASS |
| P&L | FY gross profit | 28,450,896.61 | 28,450,896.61 | PASS |
| P&L | FY profit before tax | 3,802,469.73 | 3,802,469.73 | PASS |
| P&L | FY net profit | 2,845,388.10 | 2,845,388.10 | PASS |
| Budget | Every budget row: actuals and variance % | 0 | 0 | PASS |
| Budget | Zero-budget rows show 'n.a.' | 12 | 12 | PASS |
| Cash flow | Closing cash: all 12 months | 0 | 0 | PASS |
| Cash flow | FY inflows | 69,300,266.00 | 69,300,266.00 | PASS |
| Cash flow | FY outflows | 69,572,520.83 | 69,572,520.83 | PASS |
| Forecast | Forecast closing cash | 8,099,062.72 | 8,099,062.72 | PASS |
| Forecast | GST payable for March | 166,807.44 | 166,807.44 | PASS |
| In-workbook | Data_Checks: no FAIL | 0 | 0 | PASS |
| In-workbook | Data_Checks: status counts | - | {'PASS': 34, 'FLAGGED': 1} | PASS |
| In-workbook | Test_Log: no FAIL | 0 | 0 | PASS |
| In-workbook | Test_Log: status counts | - | {'PASS': 24, 'PENDING': 2, '23 / 0 / 2': 1} | PASS |
| Integrity | Cells showing an Excel error | 0 | 0 | PASS |
| Integrity | Functions not available in Excel 2013 | 0 | 0 | PASS |
| Integrity | Formula cells in workbook | - | 10999 | PASS |
| Integrity | Sales_Invoices.csv identical to original backup | True | True | PASS |
| Integrity | Customer_Receipts.csv identical to original backup | True | True | PASS |
| Integrity | Vendor_Invoices.csv identical to original backup | True | True | PASS |
| Integrity | Vendor_Payments.csv identical to original backup | True | True | PASS |
| Integrity | Expenses.csv identical to original backup | True | True | PASS |
| Integrity | Bank_Statement.csv identical to original backup | True | True | PASS |
| Integrity | Cashbook.csv identical to original backup | True | True | PASS |
| Integrity | Monthly_Budget.csv identical to original backup | True | True | PASS |

Pending (later modules): Excel vs Power BI totals (Day 2), Infosys source check (Day 2).
