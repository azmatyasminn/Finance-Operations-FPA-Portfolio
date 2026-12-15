# 04_Infosys_Analysis — Separate analysis of publicly reported Infosys financials

**Status: DONE.** It covers three years (FY2024–FY2026) of consolidated Ind AS statements from the two latest Integrated Annual Reports. There are 142 sourced figures, 66 cross-checks and 297 tests, all passing.

This section is kept **completely separate** from the fictional company (Nilgiri Lane Retail). Infosys numbers are never mixed into
`01_Source_Data`, the Excel model or the Power BI model.

## Files

| File | Purpose |
|---|---|
| `Infosys_Analysis_Report.md` | **Start here.** Key figures, ratios, commentary, checks and limitations |
| `Infosys_Analysis.xlsx` | Workbook with live formulas: `Source_Register` → `Data` (SUMIFS on the register) → `Ratios` → `Checks`. The formulas were evaluated by Microsoft Excel. |
| `Source_Register.csv` | One row per figure per report: metric, fiscal year, value, unit, basis, statement and note, report, PDF page, printed page, column (current year or comparative), label as printed, and whether the row is the primary value |
| `Cross_Checks.csv` | 34 comparative checks (FY2025 in the newer report vs the older report) and 32 arithmetic ties |
| `Infosys_Ratios.csv` | 14 ratios for FY2024–FY2026, with definitions |
| `source_reports/` | `SHA256SUMS.txt` and [`SOURCES.md`](source_reports/SOURCES.md). In this public edition the two Infosys PDFs are **not redistributed** (Infosys copyright); `SOURCES.md` explains how to obtain and verify them |
| `scripts/extract_infosys.py` | Parses the statement pages → `Source_Register.csv` (verifies the PDF checksums first) |
| `scripts/analyze_infosys.py` | Cross-checks, ratios and the workbook |
| `scripts/test_infosys.py` | Tests → `08_Testing/Infosys_Test_Report.md` |

## Source documents

| Report | NSE filing | File |
|---|---|---|
| Infosys Integrated Annual Report 2025-26 | Revised submission, 30-May-2026 (8.57 MB, 384 pages) | `AR_29313_INFY_2025_2026_U_8985411_30052026200413.pdf` |
| Infosys Integrated Annual Report 2024-25 | 02-Jun-2025 (370 pages) | `AR_26481_INFY_2024_2025_A_02062025153945.pdf` |

The files were downloaded from NSE's corporate-filings archive (`nsearchives.nseindia.in`), via the list returned by NSE's annual-report API for symbol INFY. Downloads from infosys.com and BSE were refused (HTTP 403); those blocks were not bypassed.

## Rebuild

```bash
PYTHONPATH=<folder with pypdf + openpyxl> python3 04_Infosys_Analysis/scripts/extract_infosys.py
PYTHONPATH=... python3 04_Infosys_Analysis/scripts/analyze_infosys.py
# let Excel evaluate the formulas and store the results (same tools as the Excel model):
powershell.exe -File 02_Excel_Model/scripts/excel_calculate_values.ps1 -Path <...>\Infosys_Analysis.xlsx -Out <...>\values.tsv
PYTHONPATH=... python3 02_Excel_Model/scripts/store_excel_values.py 04_Infosys_Analysis/Infosys_Analysis.xlsx <values.tsv>
PYTHONPATH=... python3 04_Infosys_Analysis/scripts/test_infosys.py
```
