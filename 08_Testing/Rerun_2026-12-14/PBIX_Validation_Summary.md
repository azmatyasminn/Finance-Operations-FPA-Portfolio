# PBIX export and validation — 14-Dec-2026

**File:** `03_PowerBI/FPA_Dashboard.pbix`
**Size:** 275,633 bytes
**SHA-256:** `864129ec71beb120f68254621926cd7298f72596507f25eb3e43d0e0bb174ccd`

## How it was produced

1. The PBIP was copied to `%LOCALAPPDATA%\Temp\FPA_export_20261214`. The original PBIP folder was never opened.
2. Power BI Desktop 2.160.1151.0 was started on that copy as its own instance (PID 6704). The model loaded from its cache, with 18 tables, 57 measures and 15 relationships. No refresh was run.
3. Each step of File → Save as → Browse this device was performed with UI Automation.
4. In the Windows Save dialog, the 5-Dec attempt had failed because Win32 messages and keyboard input sent to the "Save as type" box did not change it. This time:
   1. The drop-down was opened with `CB_SHOWDROPDOWN`.
   2. A real mouse click selected **Power BI file (\*.pbix)**. The dialog then re-filtered its file list, which confirmed that it had registered the change.
   3. The file name was typed as the full target path.
   4. Both fields were read back and checked in a screenshot before **Save** was clicked.
5. Power BI showed no further prompts: no replace question and no TMDL upgrade prompt. The PBIX was written at 14-Dec-2026 17:12 IST.
6. The export instance was then closed. Its only open document was the saved PBIX.

**Original files:**
- A SHA-256 manifest of 197 project files was taken before the export.
- It was re-checked after the export and again after all tests. **All 197 files were unchanged**, including the original PBIP and the `.pbi` cache.

## Validation

All checks were run read-only. Power BI checks ran on a temp copy of the PBIX in a second instance (PID 13492), which was closed afterwards.

| # | Check | Expected (PBIP) | PBIX | Result |
|---|---|---|---|---|
| 1 | ZIP integrity (`testzip`) | — | no errors | PASS |
| 2 | Report pages, in order | 6 | 6: Executive Overview, AP & AR, Budget vs Actual, Cash Flow, Expense Analysis, P&L & Reconciliation | PASS |
| 3 | Visuals | 59 | 59 | PASS |
| 4 | Report definition JSON parts (pages, visuals, report, version) | 68 | 68, all identical in content to the PBIP files. None missing and none extra. The theme collection is empty and the PBIP has no StaticResources, so no report assets are missing | PASS |
| 5 | Tables (`INFO.TABLES`) | 18 | 18, same names | PASS |
| 6 | Measures (`INFO.MEASURES`) | 57 | 57, same names. All 57 DAX expressions are identical to `model.bim` | PASS |
| 7 | Relationships (`INFO.RELATIONSHIPS`) | 15 | 15, all active. All 15 match `model.bim` by from/to table and column | PASS |
| 8 | Imported data present | `DataModel` part | 221,029-byte `DataModel` part (XPress9 backup). Row counts: Customer 18, Vendor 15, Department 6, Opening_Balances 7, Sales 71, DQ_Duplicate_Invoices 1, Receipts 66, Bills 68, Payments 63, Expenses 146, Bank_Statement 281, Cashbook 283, Budget 72, DimDate 365, Settings 1, PnL_Entries 285, Rec_Exceptions 7. `_Measures` is empty by design | PASS |
| 9 | `validation_queries.dax` output vs `08_Testing/PowerBI_DAX_Output.txt` (04-Dec) | 114 lines | byte-identical after line-ending normalisation | PASS |
| 10 | `validate_powerbi.py` (Power BI vs Excel), PBIX output | 299 checks | 299 passed, 0 failed (`PowerBI_Test_Report_vs_PBIX.md`) | PASS |
| 11 | Same check against the v2 workbook | 299 checks | 299 passed, 0 failed (`PowerBI_Test_Report_v2_workbook_vs_PBIX.md`) | PASS |
| 12 | Opens and renders | — | Executive Overview renders with the same KPIs as the PBIP (`PBIX_reopened_copy_2026-12-14.png`) | PASS |

**Note on data refresh:**
- The model's `SourceFolder` parameter is still `C:\Users\555\Finance-Project\01_Source_Data\`.
- A refresh works on this PC. On another PC, change the parameter first (Transform data → Edit parameters).
- The imported data travels inside the PBIX, so no refresh is needed to view the report.

## Other re-runs on 14-Dec-2026 (scratch copy of the project)

| Suite | Result | Report |
|---|---|---|
| Excel model, original workbook | 59 passed, 0 failed | `Excel_Model_Test_Report_rerun.md` |
| Excel model, v2 workbook | 59 passed, 0 failed | `Excel_Model_Test_Report_v2_workbook.md` |
| Infosys analysis | 297 passed, 0 failed | `Infosys_Test_Report_rerun.md` |

Raw evidence:
- `PBIX_DAX_Output.txt`
- `PBIX_model_metadata_raw.txt` (tables, measures with expressions, relationship IDs, row counts)
- `PBIX_relationships.txt`
