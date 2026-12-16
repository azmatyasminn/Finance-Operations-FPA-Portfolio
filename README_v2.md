# Finance Operations & FP&A Reporting Prototype (README, version 2)

> This is the updated README, current as of 15-Dec-2026. The original root README is kept unchanged as the historical record. It was renamed from `README.md` to `README_original.md` on 15-Dec-2026, and its content is byte-identical; the new `README.md` is the GitHub landing page. The changes from the original: the `_v2` files, the 05-Dec-2026 audit, the personalised presentation and resume, the PBIX exported and validated on 14-Dec-2026, and the final end-to-end audit on 15-Dec-2026. See **Which version to use** below.

An end-to-end Finance Operations and Financial Planning & Analysis (FP&A) reporting system for a **fictional Indian retail/e-commerce company**, built in Excel and Power BI. It also includes a **separate** analysis of publicly reported Infosys financial statements.

- **Currency / calendar:** INR (₹), Indian financial year (April–March)
- **Tools:** Microsoft Excel 2016 (Office 2016), with formulas kept compatible with Excel 2013; Power BI Desktop
- **Data:** synthetic transaction data, labelled as simulated, for the operational finance system. Real Infosys annual-report figures are used only in the separate company-analysis section.
- **Project guide:** `Finance_Operations_FPA_2_Day_Project_Guide_No_Prompt.pdf`

> Honest portfolio label: *"Finance Operations & FP&A Reporting Prototype built using synthetic transaction data, with a separate analysis of publicly reported Infosys financial statements."*

## Folder structure

| Folder | Purpose |
|---|---|
| `01_Source_Data/` | Synthetic source datasets for the fictional company: vendor, customer and department masters, sales invoices, customer receipts, vendor invoices and payments, expenses, bank statement, cashbook, monthly budget and opening balances. Also holds the data dictionary and an untouched copy of the original datasets. All records are labelled as simulated. |
| `02_Excel_Model/` | The connected Excel finance model for Modules 1–8: master data, Accounts Payable, Accounts Receivable, bank reconciliation, expense management, Profit & Loss, budget vs actual, and cash flow with a basic forecast. It uses Excel Tables and Excel 2013-compatible formulas (SUMIFS, COUNTIFS, INDEX-MATCH, IFERROR). Use the `_v2` workbook; see `02_Excel_Model/README_v2.md`. |
| `03_PowerBI/` | Module 9, the Power BI MIS dashboard. Contains the Power BI Project (`FPA_Dashboard.pbip`, which reads the CSVs in `01_Source_Data`), the single-file `FPA_Dashboard.pbix` (with its data), DAX measures, the relationship map, page screenshots and click-by-click build instructions. It has six pages: Executive Overview, AP & AR, Budget vs Actual, Cash Flow, Expense Analysis, and P&L & Reconciliation. See `03_PowerBI/README_v2.md`. |
| `04_Infosys_Analysis/` | The separate analysis of real Infosys annual-report figures and ratios. Includes a source register recording, for every figure, the report year, page number, unit, consolidated or standalone basis, and statement or note. **Infosys data is never mixed into the fictional company's records.** |
| `05_Reports/` | `MIS_Report_FY2025-26.md` (headline summary, P&L, budget vs actual with variance commentary, cash flow and forecast, working capital, bank reconciliation, data quality) and `Final_Project_Audit_Report.md` (audit of 05-Dec-2026, with addenda in §9–§11). Dashboard page images are in `03_PowerBI/screenshots/`. |
| `06_Documentation/` | Model documentation: business scenario, assumptions (GST, tax, payment terms, forecast logic), calculation definitions and a workbook guide. Use `Project_Documentation_v2.md`, which has the Office 2016 correction; the original is kept. |
| `07_Presentation/` | The project presentation deck and supporting visuals for portfolio and interview walkthroughs. Use `FPA_Portfolio_Presentation_v2.pptx` (14 slides, personalised) with its previews in `preview_v2/`; see `07_Presentation/README_v2.md`. |
| `08_Testing/` | Module 10, testing and validation. Holds the test log and reconciliation checks: AP and AR partial payments, duplicate invoice IDs, bank reconciliation exceptions, cash-flow balance, zero-budget handling, Excel vs Power BI totals and Infosys source checks. |
| `09_Resume_Interview/` | Resume bullets and interview Q&A that explain AP, AR, reconciliation, P&L, variance and cash-flow calculations. Use `Resume_Project_Section_v2.md` (personalised); see `09_Resume_Interview/README.md`. |

## Status

| Step | Status |
|---|---|
| Folder structure | Done |
| Synthetic datasets and data dictionary (`01_Source_Data`) | Done: 12 tables, validated |
| Excel finance model, Modules 1–8 (`02_Excel_Model`) | Done: all 59 independent tests passed (`08_Testing/Excel_Model_Test_Report.md`). `Finance_FPA_Model_FY2025-26_v2.xlsx` has Test_Log #24 and #25 updated from PENDING to PASS; it also passed 59/59 and 299/299 on 05-Dec-2026 |
| Power BI dashboard, Module 9 (`03_PowerBI`) | Done: 6 pages, 57 DAX measures; 299/299 checks vs Excel passed (`08_Testing/PowerBI_Test_Report.md`). `FPA_Dashboard.pbix` exported on 14-Dec-2026 and validated: 6 pages, 59 visuals, 18 tables, 57 measures, 15 relationships, data included; 299/299 again against the PBIX (`08_Testing/Rerun_2026-12-14/PBIX_Validation_Summary.md`) |
| Infosys analysis (`04_Infosys_Analysis`) | Done: FY2024–26 consolidated statements from the 2025-26 and 2024-25 annual reports (NSE filings); 142 sourced figures, 14 ratios, 66 cross-checks; 297/297 tests passed (`08_Testing/Infosys_Test_Report.md`) |
| MIS report (`05_Reports`) | Done: `MIS_Report_FY2025-26.md` |
| Documentation (`06_Documentation`) | Done: `Project_Documentation.md`; test summary in `08_Testing/Test_Summary.md` |
| Presentation (`07_Presentation`) | Done: 14-slide `FPA_Portfolio_Presentation_v2.pptx` with speaker notes, a limitations slide and your name and links; previews in `preview_v2/`. The original 13-slide deck is kept |
| Resume & interview (`09_Resume_Interview`) | Done: `Resume_Project_Section_v2.md`, with your personal details filled in (dated September 2026 – November 2026), and 28 interview Q&As. The original resume section, with placeholders, is kept |
| Final audit (`05_Reports`) | Done 05-Dec-2026: all 655 automated checks re-run and passed (59 + 299 + 297); evidence in `08_Testing/Rerun_2026-12-05/`. Re-run on 14-Dec-2026, after the PBIX export, and all passed again; evidence in `08_Testing/Rerun_2026-12-14/`. Final end-to-end audit on 15-Dec-2026: all suites passed again (59 / 59 on both workbooks, 299 / 299 on a fresh PBIX run, 297 / 297); evidence in `08_Testing/Rerun_2026-12-15/`. See `Final_Project_Audit_Report.md` §10–§11 |

## Which version to use

| Deliverable | Use | Original (kept unchanged) |
|---|---|---|
| Excel model | `02_Excel_Model/Finance_FPA_Model_FY2025-26_v2.xlsx` | `Finance_FPA_Model_FY2025-26.xlsx` |
| Presentation | `07_Presentation/FPA_Portfolio_Presentation_v2.pptx` | `FPA_Portfolio_Presentation.pptx` |
| Resume section | `09_Resume_Interview/Resume_Project_Section_v2.md` | `Resume_Project_Section.md` |
| Power BI dashboard | `03_PowerBI/FPA_Dashboard.pbix` (one file; opens directly in Power BI Desktop) | `FPA_Dashboard.pbip` (source project, kept and still valid) |
| README | `README.md` (GitHub landing page) and `README_v2.md` (this file: detailed status and version map) | `README_original.md` (renamed from `README.md` on 15-Dec-2026, content unchanged) |
| Project documentation | `06_Documentation/Project_Documentation_v2.md` | `Project_Documentation.md` |
| Folder READMEs | `02_Excel_Model/README_v2.md`, `03_PowerBI/README_v2.md`, `07_Presentation/README_v2.md` | The `README.md` in each folder |

**Rules for this project:**
- Original files are never modified or overwritten. Further changes go in the `_v2` files or in new files.
- Do not re-run `02_Excel_Model/scripts/build_all.sh` or `07_Presentation/scripts/build_presentation.py`. Both write over the original files.
