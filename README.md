# Finance Operations & FP&A Reporting Prototype

**End-to-end finance operations and FP&A reporting, built in Excel and Power BI on synthetic transaction data, with a separate analysis of Infosys's publicly reported financial statements.**

![Status](https://img.shields.io/badge/status-complete-brightgreen) ![Tests](https://img.shields.io/badge/automated%20checks-655%2F655%20passed-brightgreen) ![Excel](https://img.shields.io/badge/Excel-2013--compatible%20formulas-217346) ![Power BI](https://img.shields.io/badge/Power%20BI-6%20pages%20%7C%2057%20measures-F2C811)

> **Honest label:** Nilgiri Lane Retail Pvt. Ltd. is a **fictional** Indian retail / e-commerce company. All of its transactions are **synthetic** and marked *SIMULATED*. This is a portfolio project, **not** a client engagement. Real company data appears only in the separate [Infosys analysis](04_Infosys_Analysis/), and it is never mixed with the fictional data.

> **Public edition:** this repository is the public portfolio edition of a private working repository. The deliverables, figures and test evidence are the same, with these exceptions:
> - The two **Infosys annual-report PDFs** are not redistributed, because they are Infosys's copyrighted publications. They are cited page by page and identified by checksum in [`SOURCES.md`](04_Infosys_Analysis/source_reports/SOURCES.md).
> - The **project brief PDF** that the work was planned from is a third-party document, so it is not included.
> - The author's **email address** has been removed from the resume section and from the last slide of the deck (and its preview image).

---

## Table of contents

1. [Overview](#overview)
2. [Business problem and objectives](#business-problem-and-objectives)
3. [Key capabilities and deliverables](#key-capabilities-and-deliverables)
4. [Tools and technologies](#tools-and-technologies)
5. [Architecture and folder structure](#architecture-and-folder-structure)
6. [Excel financial model](#excel-financial-model)
7. [Power BI MIS dashboard](#power-bi-mis-dashboard)
8. [Infosys financial analysis](#infosys-financial-analysis)
9. [MIS report and presentation](#mis-report-and-presentation)
10. [Testing and validation](#testing-and-validation)
11. [How to navigate and use the files](#how-to-navigate-and-use-the-files)
12. [Limitations and reproducibility notes](#limitations-and-reproducibility-notes)
13. [Author](#author)
14. [Skills demonstrated](#skills-demonstrated)

---

## Overview

The project turns raw finance data into management reporting. The data is invoices, receipts, supplier bills, payments, expenses, a bank statement, a cashbook and a monthly budget. The reports are:

- accounts payable and accounts receivable ageing
- a bank reconciliation that ties to **₹0.00** without editing source data
- a monthly profit & loss statement
- budget-versus-actual variance analysis
- a cash-flow statement with a next-month forecast
- a six-page Power BI MIS dashboard

Every figure is calculated twice, once in Excel and once in Power BI, and is checked by independent scripts.

| | |
|---|---|
| Company | Nilgiri Lane Retail Pvt. Ltd. (fictional) |
| Period | FY 2025-26 (1-Apr-2025 to 31-Mar-2026); report date 31-Mar-2026 |
| Currency | INR (₹), Indian number format (lakh / crore) |
| Source data | 12 linked tables: 979 transaction rows, 72 monthly budget rows and 46 master / opening-balance rows |

**FY 2025-26 at a glance** (from the [MIS report](05_Reports/MIS_Report_FY2025-26.md); Excel and Power BI agree on every figure):

| KPI | Value |
|---|---:|
| Revenue (excl. GST) | ₹6,77,40,096.61, 1.6% below budget |
| Gross profit / gross margin | ₹2,84,50,896.61 / 42.0% |
| Operating profit (EBIT) / operating margin | ₹43,27,469.73 / 6.4% |
| Net profit after tax / net margin | ₹28,45,388.10 / 4.2% |
| AR outstanding | ₹1,06,33,048 (60.0% overdue; DSO 48.6 days) |
| AP outstanding | ₹63,95,116 (42.7% overdue; DPO 47.0 days) |
| Closing cash: book / bank | ₹72,27,745.17 / ₹65,02,495.11, **reconciled**, difference ₹0.00 |
| Forecast closing cash, April 2026 | ₹80,99,062.72 (an estimate based on stated assumptions) |

---

## Business problem and objectives

The fictional retailer sells to four customer groups: wholesale buyers, its own franchise stores, corporate clients and online marketplaces. It buys from 15 suppliers and runs 6 departments. Its finance team works from scattered spreadsheets, so management can't easily answer four questions:

1. How much do customers owe us, and how late are they?
2. What do we owe suppliers, and when is it due?
3. Does the bank statement agree with our books?
4. Are we on budget, and how much cash will we have next month?

**Objective:** build a connected, tested reporting system that answers these questions from raw transactions. It must be reproducible from the source data and validated independently.

---

## Key capabilities and deliverables

| Area | What it does |
|---|---|
| **Data quality** | 35 live checks covering row counts, duplicates, broken links, Net + Tax = Total, dates and over-payments. A planted duplicate invoice ID is caught and not double-counted |
| **Accounts payable** | Outstanding bills, ageing buckets (Not due / 1-30 / 31-60 / 61-90 / 90+), vendor-wise ageing and the top overdue vendors, with partial payments handled per bill |
| **Accounts receivable** | Outstanding invoices, ageing, customer-wise ageing, DSO and the top collection risks |
| **Bank reconciliation** | Matches on reference and amount within a 5-day date tolerance. 281 bank entries and 283 book entries reconcile to a ₹0.00 difference with 7 classified reconciling items |
| **Expense management** | Expenses by month, category and department |
| **Profit & loss** | Monthly P&L from revenue through COGS, gross profit, operating expenses, EBIT, finance cost and tax to net profit, with margins |
| **Budget vs actual** | Revenue and department variances, variance %, favourable / unfavourable flags and automatic comments. A zero budget shows "n.a." instead of a divide-by-zero error |
| **Cash flow & forecast** | Monthly cash roll-forward, book vs bank comparison and an assumption-based April 2026 forecast |
| **MIS dashboard** | Six Power BI pages for management review |
| **Company analysis** | Three years of Infosys consolidated financials, with every figure traced to its annual-report page |

**Deliverables:** the Excel model, the Power BI dashboard (PBIX and PBIP), the MIS report, project documentation, test reports, a 14-slide presentation, a resume section and interview Q&A. They are listed in [How to navigate and use the files](#how-to-navigate-and-use-the-files).

---

## Tools and technologies

| Tool | How it was used |
|---|---|
| **Microsoft Excel** | Financial model with Excel Tables and live formulas: SUMIFS, COUNTIFS, INDEX-MATCH, IFERROR, SUMPRODUCT, EDATE / EOMONTH. The formulas are deliberately **Excel 2013-compatible** (no XLOOKUP, FILTER, UNIQUE, IFS or MAXIFS). The values were calculated by **Microsoft Excel 2016** (Office 2016) on the build PC |
| **Power BI Desktop** | Power Query (M), a star-schema data model, DAX measures and calculated columns, and a six-page report. Tested with version 2.160 |
| **Python** | Used only to generate the synthetic data, extract Infosys figures from the PDFs and run the independent tests (`openpyxl`, `pypdf`). It is not part of the reporting logic |
| **PowerShell** | Used to automate Excel and Power BI Desktop during building and testing |
| **Git / GitHub** | Version control |

---

## Architecture and folder structure

```
01_Source_Data (12 CSV tables, read-only)
      │
      ├──► 02_Excel_Model  (Excel Tables + formulas → AP, AR, Bank Rec, Expenses, P&L, BvA, Cash Flow, Forecast, Test_Log)
      │
      └──► 03_PowerBI      (Power Query → star-schema model → DAX measures → 6 report pages)
                 │
08_Testing ◄─────┴── independent Python recalculation (59 Excel tests) + Excel vs Power BI comparison (299 checks)
05_Reports ◄──────── MIS report built from the validated numbers
04_Infosys_Analysis  (separate; real public data → source register → ratios; own tests)
```

**Design principles:**

- **Source data is never edited.** An untouched copy is kept in [`01_Source_Data/_Original_Backup/`](01_Source_Data/_Original_Backup/).
- **No hard-coded results.** Every Excel number is a live formula, and every Power BI number is a DAX measure.
- **Assumptions are kept in one place:** the Excel `Assumptions` sheet and the Power BI `Settings` table.
- **Every result is recalculated a second, independent way and compared.**

| Folder | Contents |
|---|---|
| [`01_Source_Data/`](01_Source_Data/) | 12 synthetic source tables (CSV), the [data dictionary](01_Source_Data/Data_Dictionary.md), an untouched backup and the generator script |
| [`02_Excel_Model/`](02_Excel_Model/) | The Excel finance model (Modules 1–8) and its build and test scripts. See [README](02_Excel_Model/README_v2.md) |
| [`03_PowerBI/`](03_PowerBI/) | The Power BI dashboard as a PBIX and as a PBIP project, DAX and model documentation, and page screenshots. See [README](03_PowerBI/README_v2.md) |
| [`04_Infosys_Analysis/`](04_Infosys_Analysis/) | The separate Infosys analysis: report, workbook, source register, ratios, cross-checks and source citations. See [README](04_Infosys_Analysis/README.md) |
| [`05_Reports/`](05_Reports/) | The [MIS report](05_Reports/MIS_Report_FY2025-26.md) and the [final project audit](05_Reports/Final_Project_Audit_Report.md) |
| [`06_Documentation/`](06_Documentation/) | [Project documentation](06_Documentation/Project_Documentation_v2.md): scenario, assumptions, calculation definitions and limitations |
| [`07_Presentation/`](07_Presentation/) | The portfolio deck and slide previews. See [README](07_Presentation/README_v2.md) |
| [`08_Testing/`](08_Testing/) | Test reports and dated re-run evidence. See the [test summary](08_Testing/Test_Summary.md) |
| [`09_Resume_Interview/`](09_Resume_Interview/) | Resume project section and [interview Q&A](09_Resume_Interview/Interview_QA.md). See [README](09_Resume_Interview/README.md) |

---

## Excel financial model

**File:** [`02_Excel_Model/Finance_FPA_Model_FY2025-26_v2.xlsx`](02_Excel_Model/Finance_FPA_Model_FY2025-26_v2.xlsx), the version to use. It has 25 sheets and 10,999 live formulas.

| Sheet | Module | Contents |
|---|---|---|
| Cover, Summary | MIS | Sheet guide, KPIs, 12-month trend, ageing snapshot, status of checks |
| Assumptions | Inputs | Report date, tax rate, bank date tolerance, variance threshold, forecast assumptions |
| Data_Checks | 1 | 35 live data-quality checks |
| AP_Summary / AR_Summary | 2 / 3 | Outstanding, ageing buckets, party-wise ageing, top 5 overdue |
| Bank_Reconciliation | 4 | Reconciliation statement, match summary, exception register with a treatment for each item |
| Expense_Analysis | 5 | Month × category, department × month |
| PnL | 6 | Monthly P&L with margins |
| Budget_vs_Actual | 7 | Variances, variance %, F/U flags, auto comments, heat-map |
| Cash_Flow / Cash_Forecast | 8 | Monthly cash roll-forward; April 2026 forecast |
| Test_Log | 10 | The guide's test cases and control totals: **25 PASS, 0 FAIL** in the v2 workbook |
| Vendor_Master … Monthly_Budget | 1 | The 12 source tables as Excel Tables |

**Planted test scenarios** check that the logic handles real-world cases:
- partial payments and receipts
- a duplicate invoice ID
- deposits in transit and outstanding cheques
- bank-only charges
- a cashbook transposition error
- timing differences
- a department with a zero budget

The original workbook, [`Finance_FPA_Model_FY2025-26.xlsx`](02_Excel_Model/Finance_FPA_Model_FY2025-26.xlsx), is kept unchanged as the historical record. Its only difference from v2 is that two Test_Log rows still read PENDING, because they were written before the Power BI and Infosys checks existed.

---

## Power BI MIS dashboard

**File:** [`03_PowerBI/FPA_Dashboard.pbix`](03_PowerBI/FPA_Dashboard.pbix). It is a single file with the data included.

The source project, [`FPA_Dashboard.pbip`](03_PowerBI/FPA_Dashboard.pbip), holds the same report and model as text files.

**Model:** 18 tables, 15 relationships and 57 DAX measures in a star schema. All the measures are documented in [`DAX_Measures.md`](03_PowerBI/DAX_Measures.md), and the model in [`Data_Model.md`](03_PowerBI/Data_Model.md).

| # | Page | What it shows |
|---|---|---|
| 1 | **Executive Overview** | KPI cards (revenue, gross profit, net profit, closing cash, AR, AP), revenue vs budget, profit trend, book vs bank cash, ratios, control status |
| 2 | **AP & AR** | Outstanding and overdue amounts, ageing charts, DSO / DPO, customer and vendor tables |
| 3 | **Budget vs Actual** | Revenue and expense variances; a department table with status, including "Unbudgeted spend" |
| 4 | **Cash Flow** | Opening, inflows, outflows, closing cash, trend, April 2026 forecast |
| 5 | **Expense Analysis** | Department slicer, monthly P&L lines, expenses by category, department × month matrix |
| 6 | **P&L & Reconciliation** | P&L matrix, bank reconciliation statement, 7 reconciling items, duplicate-invoice check |

Page screenshots captured from Power BI Desktop are in [`03_PowerBI/screenshots/`](03_PowerBI/screenshots/):

![Executive Overview page of the Power BI dashboard](03_PowerBI/screenshots/01_Executive_Overview.png)

---

## Infosys financial analysis

This is a separate analysis of **real, publicly reported** data for **Infosys Limited**. It covers three years of consolidated Ind AS statements (FY2024–FY2026), taken from the company's two latest Integrated Annual Reports as filed on NSE.

| ₹ crore | FY2024 | FY2025 | FY2026 |
|---|---:|---:|---:|
| Revenue from operations | 1,53,670 | 1,62,990 | 1,78,650 |
| Profit for the year | 26,248 | 26,750 | 29,474 |
| Net cash from operating activities | 25,210 | 35,694 | 33,986 |

- **142 sourced figures.** Each one is recorded in [`Source_Register.csv`](04_Infosys_Analysis/Source_Register.csv) with its report, PDF page, printed page, statement and label as printed.
- **14 ratios** are in [`Infosys_Ratios.csv`](04_Infosys_Analysis/Infosys_Ratios.csv).
- **66 cross-checks** are in [`Cross_Checks.csv`](04_Infosys_Analysis/Cross_Checks.csv): comparative-year agreement between the two reports, plus arithmetic ties.
- **The source PDFs** are cited, with their NSE file names and SHA-256 checksums, in [`source_reports/SOURCES.md`](04_Infosys_Analysis/source_reports/SOURCES.md). The PDFs themselves are not redistributed.
- **Full write-up:** [`Infosys_Analysis_Report.md`](04_Infosys_Analysis/Infosys_Analysis_Report.md).

---

## MIS report and presentation

- **[MIS Report FY 2025-26](05_Reports/MIS_Report_FY2025-26.md):** a headline KPI summary, P&L, budget vs actual with variance commentary, cash flow and forecast, working capital, bank reconciliation, and data quality and limitations. It is written for management.
- **[Portfolio presentation](07_Presentation/FPA_Portfolio_Presentation_v2.pptx):** 14 slides (16:9) with speaker notes, for a 10–15 minute walkthrough. Slide images are in [`07_Presentation/preview_v2/`](07_Presentation/preview_v2/).
- **[Resume project section](09_Resume_Interview/Resume_Project_Section_v2.md)** and **[28 interview questions with answers](09_Resume_Interview/Interview_QA.md):** these cover AP, AR, reconciliation, P&L, variance, cash flow, Excel and Power BI.

---

## Testing and validation

Every number was checked by an independent method. These results come from the [final project audit](05_Reports/Final_Project_Audit_Report.md), §11, re-run on 15-Dec-2026:

| Test suite | What it checks | Result |
|---|---|---|
| Excel model | Every figure recomputed from the source CSVs in plain Python and compared with Excel's calculated values | **59 / 59 passed** (original and v2 workbooks) |
| Power BI vs Excel | DAX query results from the dashboard compared with the Excel model, the source CSVs and the planted test cases | **299 / 299 passed** (fresh run on the PBIX, against both workbooks) |
| Infosys analysis | Each sourced figure found on its cited PDF page, cross-checks, ratios, workbook vs register | **297 / 297 passed** |
| **Total** | | **655 / 655 automated checks passed** |

**Other checks in the audit:**
- Both workbooks have 0 formula errors and no functions newer than Excel 2013.
- The PBIX matches the PBIP: 68 of 68 report definition files are identical, and all 18 tables, 57 measures and 15 relationships match.
- The source-PDF checksums match.
- The figures quoted in the presentation, resume and reports are consistent with the models.

**Evidence:** [`08_Testing/`](08_Testing/), including the dated re-runs in [`Rerun_2026-12-05/`](08_Testing/Rerun_2026-12-05/), [`Rerun_2026-12-14/`](08_Testing/Rerun_2026-12-14/) (with the [PBIX validation summary](08_Testing/Rerun_2026-12-14/PBIX_Validation_Summary.md)) and [`Rerun_2026-12-15/`](08_Testing/Rerun_2026-12-15/).

---

## How to navigate and use the files

| If you want to… | Open |
|---|---|
| Get the story in 10 minutes | [`07_Presentation/FPA_Portfolio_Presentation_v2.pptx`](07_Presentation/FPA_Portfolio_Presentation_v2.pptx), or the slide images in [`preview_v2/`](07_Presentation/preview_v2/) |
| Read the management summary | [`05_Reports/MIS_Report_FY2025-26.md`](05_Reports/MIS_Report_FY2025-26.md) |
| Explore the dashboard | [`03_PowerBI/FPA_Dashboard.pbix`](03_PowerBI/FPA_Dashboard.pbix) in Power BI Desktop (free) |
| Inspect the formulas | [`02_Excel_Model/Finance_FPA_Model_FY2025-26_v2.xlsx`](02_Excel_Model/Finance_FPA_Model_FY2025-26_v2.xlsx) in Excel |
| Understand the design and assumptions | [`06_Documentation/Project_Documentation_v2.md`](06_Documentation/Project_Documentation_v2.md) |
| See how it was tested | [`08_Testing/Test_Summary.md`](08_Testing/Test_Summary.md) and the [final audit](05_Reports/Final_Project_Audit_Report.md) |
| Review the real-company analysis | [`04_Infosys_Analysis/Infosys_Analysis_Report.md`](04_Infosys_Analysis/Infosys_Analysis_Report.md) |

**Which version to use:** files ending in `_v2` are the current versions. Files without the suffix are kept unchanged as the historical record. The full mapping is in [`README_v2.md`](README_v2.md). The project's original root README is kept as [`README_original.md`](README_original.md).

---

## Limitations and reproducibility notes

**Limitations:**
- **Synthetic data.** The fictional company's results show how the system works. They are not real business performance.
- **COGS equals inventory purchases,** with no stock adjustment, so monthly gross margin swings between about 10% and 62%. The full-year 42.0% is the meaningful figure.
- **Tax and GST are simplified:** flat rates, with no TDS, input-credit restrictions or advance tax.
- **The forecast covers one month** and depends on stated assumptions. It is not a statistical model.
- **The Infosys analysis covers FY2024–FY2026 only.** FY2024 growth and ROE are not available, and DSO excludes unbilled revenue.

**Reproducibility:**
- **Excel:** the build PC has Microsoft Office 2016, which is not activated. Excel could open and recalculate the workbooks but not save them, so Excel's calculated values were stored in the files by script. The workbooks still recalculate fully when opened.
- **Power BI on another PC:** the PBIX opens with its data included. To refresh it on another PC, set the `SourceFolder` parameter to your copy of `01_Source_Data` (Home → Transform data → Edit parameters).
- **PBIP from a fresh clone:** the PBIP's local data cache is excluded from Git, so a freshly cloned PBIP needs a refresh before it shows data.
- **Running the tests:** the test scripts need Python with `openpyxl`, plus `pypdf` for the Infosys tests. The Infosys tests also need the two source PDFs; [`SOURCES.md`](04_Infosys_Analysis/source_reports/SOURCES.md) explains how to obtain them. They write their reports into `08_Testing/`, so run them on a copy if you want to keep the recorded reports.
- **Do not re-run the build scripts.** `02_Excel_Model/scripts/build_all.sh`, `03_PowerBI/scripts/build_powerbi_project.py` and `07_Presentation/scripts/build_presentation.py` would overwrite the validated deliverables. They are kept to show how the files were made.

---

## Author

**Azmat Yasmin** · [GitHub](https://github.com/azmatyasminn) · [LinkedIn](https://www.linkedin.com/in/azmat-yasmin-6b0318253/)

| Education | Institution | Year |
|---|---|---|
| MBA Finance | Maulana Azad National Urdu University | 2025 |
| B.Tech Computer Science | Maulana Azad National Urdu University | 2023 |

---

## Skills demonstrated

- **Finance operations:** AP and AR ageing, partial-payment handling, bank reconciliation with classified reconciling items, and expense control.
- **FP&A and MIS:** monthly P&L, budget-vs-actual variance analysis with commentary, cash-flow roll-forward, an assumption-based cash forecast, and working-capital metrics (DSO, DPO).
- **Financial statement analysis:** extracting and ratio-analysing a listed company's consolidated statements, with every figure traced to its source page.
- **Excel modelling:** structured tables, lookup and aggregation formulas, data-quality controls, and a model that works without modern dynamic-array functions.
- **Power BI:** Power Query, star-schema data modelling, DAX measures, and dashboard design for management review.
- **Controls and validation:** independent recalculation, cross-tool reconciliation (Excel vs Power BI), planted test cases and documented evidence.
- **Communication:** a management MIS report, a portfolio presentation with speaker notes, and clear documentation of assumptions and limitations.
