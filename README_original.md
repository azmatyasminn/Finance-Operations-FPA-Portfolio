# Finance Operations & FP&A Reporting Prototype

An end-to-end Finance Operations and Financial Planning & Analysis (FP&A) reporting system for a **fictional Indian retail/e-commerce company**, built in Excel and Power BI. It also includes a **separate** analysis of publicly reported Infosys financial statements.

- **Currency / calendar:** INR (₹), Indian financial year (April–March)
- **Tools:** Excel (Excel 2013-compatible formulas), Power BI Desktop
- **Data:** synthetic transaction data, labelled as simulated, for the operational finance system. Real Infosys annual-report figures are used only in the separate company-analysis section.
- **Project guide:** `Finance_Operations_FPA_2_Day_Project_Guide_No_Prompt.pdf`

> Honest portfolio label: *"Finance Operations & FP&A Reporting Prototype built using synthetic transaction data, with a separate analysis of publicly reported Infosys financial statements."*

## Folder structure

| Folder | Purpose |
|---|---|
| `01_Source_Data/` | Synthetic source datasets for the fictional company: vendor, customer and department masters, sales invoices, customer receipts, vendor invoices and payments, expenses, bank statement, cashbook, monthly budget and opening balances. Also holds the data dictionary and an untouched copy of the original datasets. All records are labelled as simulated. |
| `02_Excel_Model/` | The connected Excel finance model for Modules 1–8: master data, Accounts Payable, Accounts Receivable, bank reconciliation, expense management, Profit & Loss, budget vs actual, and cash flow with a basic forecast. It uses Excel Tables and Excel 2013-compatible formulas (SUMIFS, COUNTIFS, INDEX-MATCH, IFERROR). |
| `03_PowerBI/` | Module 9, the Power BI MIS dashboard. Contains the Power BI Project (`FPA_Dashboard.pbip`, which reads the CSVs in `01_Source_Data`), DAX measures, the relationship map, page screenshots and click-by-click build instructions. It has six pages: Executive Overview, AP & AR, Budget vs Actual, Cash Flow, Expense Analysis, and P&L & Reconciliation. |
| `04_Infosys_Analysis/` | The separate analysis of real Infosys annual-report figures and ratios. Includes a source register recording, for every figure, the report year, page number, unit, consolidated or standalone basis, and statement or note. **Infosys data is never mixed into the fictional company's records.** |
| `05_Reports/` | Finished management outputs, such as the MIS summary, P&L, budget variance commentary, cash-flow and forecast reports, and dashboard exports. |
| `06_Documentation/` | Model documentation: business scenario, assumptions (GST, tax, payment terms, forecast logic), calculation definitions and a workbook guide. |
| `07_Presentation/` | The project presentation deck and supporting visuals for portfolio and interview walkthroughs. |
| `08_Testing/` | Module 10, testing and validation. Holds the test log and reconciliation checks: AP and AR partial payments, duplicate invoice IDs, bank reconciliation exceptions, cash-flow balance, zero-budget handling, Excel vs Power BI totals and Infosys source checks. |
| `09_Resume_Interview/` | Resume bullets and interview Q&A that explain AP, AR, reconciliation, P&L, variance and cash-flow calculations. |

## Status

| Step | Status |
|---|---|
| Folder structure | Done |
| Synthetic datasets and data dictionary (`01_Source_Data`) | Done: 12 tables, validated |
| Excel finance model, Modules 1–8 (`02_Excel_Model`) | Done: all 59 independent tests passed (`08_Testing/Excel_Model_Test_Report.md`) |
| Power BI dashboard, Module 9 (`03_PowerBI`) | Done: 6 pages, 57 DAX measures; 299/299 checks vs Excel passed (`08_Testing/PowerBI_Test_Report.md`) |
| Infosys analysis (`04_Infosys_Analysis`) | Done: FY2024–26 consolidated statements from the 2025-26 and 2024-25 annual reports (NSE filings); 142 sourced figures, 14 ratios, 66 cross-checks; 297/297 tests passed (`08_Testing/Infosys_Test_Report.md`) |
| MIS report (`05_Reports`) | Done: `MIS_Report_FY2025-26.md` |
| Documentation (`06_Documentation`) | Done: `Project_Documentation.md`; test summary in `08_Testing/Test_Summary.md` |
| Presentation (`07_Presentation`) | Done: 13-slide `FPA_Portfolio_Presentation.pptx` with speaker notes  |
| Resume & interview (`09_Resume_Interview`) | Done: resume bullets and 28 interview Q&As (personal details are placeholders) |
