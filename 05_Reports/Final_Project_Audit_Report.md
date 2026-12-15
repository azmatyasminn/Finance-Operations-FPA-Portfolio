# Final Project Audit Report — Finance Operations & FP&A Reporting System

| | |
|---|---|
| Project | Finance Operations & FP&A Reporting Prototype (fictional Nilgiri Lane Retail Pvt. Ltd., synthetic data, FY 2025-26) plus a separate analysis of Infosys Ltd (real public data) |
| Location | `C:\Users\555\Finance-Project` |
| Audit date | 05-Dec-2026 (addenda: §9 on 05-Dec-2026, §10 on 14-Dec-2026, §11 final audit, §12 Office-version correction and §13 GitHub README on 15-Dec-2026) |
| Scope | Phase 1 inventory and integrity, Phase 2 remaining deliverables, Phase 3 re-validation, Phase 4 this report |
| Ground rules followed | No original file was modified or overwritten. Improvements were saved as new `_v2` files. Tests ran on a scratch copy of the project so the original test reports stay intact. Results below come from runs on 05-Dec-2026 unless marked otherwise. |

---

## 1. Preservation of original work (verified)

All files were check-summed (SHA-256) before any work started. At the end of the audit, the same check was re-run.

**Result: 168 / 168 original files unchanged.** The only additions are the 12 new files listed in §3.

Not counted in the snapshot: `07_Presentation/~$FPA_Portfolio_Presentation.pptx`. It is a PowerPoint lock file, created at 06:56 on 05-Dec-2026 because the original deck was open in PowerPoint during the audit. PowerPoint deletes it when the deck is closed.

---

## 2. Existing deliverables (Phase 1 inventory)

| Area | Deliverable | Status | Evidence |
|---|---|---|---|
| Source data | 12 CSV tables, `Data_Dictionary.csv` / `.md`, generator script, `_Original_Backup/` | Complete | All 12 CSVs byte-identical to the backup |
| Excel model | `02_Excel_Model/Finance_FPA_Model_FY2025-26.xlsx` (251,378 bytes, 03-Dec-2026) | Complete | Opens. 25 sheets, 10,999 formulas, 32 named ranges, 0 error cells, cached values present for every formula |
| Power BI | `03_PowerBI/FPA_Dashboard.pbip` (+ SemanticModel, Report, `cache.abf`), `DAX_Measures.md`, `Data_Model.md`, 6 screenshots | Complete (PBIP format) | 18 tables, 57 measures, 15 relationships, 6 pages, 59 visuals |
| Infosys | `Infosys_Analysis_Report.md`, `Infosys_Analysis.xlsx`, `Source_Register.csv` (142 rows), `Infosys_Ratios.csv` (14), `Cross_Checks.csv` (66), 2 annual-report PDFs | Complete | PDFs pass `SHA256SUMS.txt`; workbook 5 sheets, 159 formulas, 0 errors |
| Reports | `05_Reports/MIS_Report_FY2025-26.md` | Complete | — |
| Documentation | `06_Documentation/Project_Documentation.md`, root `README.md`, folder READMEs | Complete | — |
| Presentation | `07_Presentation/FPA_Portfolio_Presentation.pptx` (13 slides, notes on every slide) and 13 preview PNGs | Complete, with personal placeholders | — |
| Testing | `08_Testing/Test_Summary.md`, Excel / Power BI / Infosys test reports, raw DAX output | Complete | — |
| Resume & interview | `Resume_Project_Section.md`, `Interview_QA.md` | Complete, with personal placeholders | — |

The project guide's 10 modules and 8 required test cases (guide §4 and §9) each have a matching deliverable.

---

## 3. Missing or outdated items found, and what was done

| # | Finding (Phase 1) | Action (Phase 2) | Result |
|---|---|---|---|
| 1 | `Final_Project_Audit_Report.md` missing | Created (this file) | Done |
| 2 | Excel `Test_Log` rows #24 (Excel vs Power BI) and #25 (Infosys) still said **PENDING**, so the log read 23 / 0 / 2 | Created **`02_Excel_Model/Finance_FPA_Model_FY2025-26_v2.xlsx`** (see §4.1 for method) | Done. The v2 log reads **25 / 0 / 0**. The original workbook is unchanged and still shows 23 / 0 / 2 |
| 3 | Presentation slide 11 showed the stale "23 / 0 / 2"; no slide on limitations | Created **`07_Presentation/FPA_Portfolio_Presentation_v2.pptx`** (14 slides) | Done (see §4.2) |
| 4 | Resume said "1,097 transactions", which includes 46 master-data rows; no Infosys option, skills block or contact header | Created **`09_Resume_Interview/Resume_Project_Section_v2.md`** | Done (see §4.3) |
| 5 | No `.pbix` file | Automated Save As attempted on a separate copy | **Not produced** on 05-Dec (see §4.4). **Update 14-Dec-2026:** produced and validated as `03_PowerBI/FPA_Dashboard.pbix` (see §10) |
| 6 | `02_Excel_Model/README.md` line 23 still says the Power BI and Infosys checks are "PENDING until Day 2" | Not edited (original-file rule). Recorded here | Open: documentation-only inconsistency |
| 7 | No backup copy of the Excel workbook (the CSVs have one) | Not created, because it was not requested. The v2 file is a separate copy, but it is not a byte-identical backup | Optional manual action |

New files created during this audit:

```
02_Excel_Model/Finance_FPA_Model_FY2025-26_v2.xlsx
07_Presentation/FPA_Portfolio_Presentation_v2.pptx
09_Resume_Interview/Resume_Project_Section_v2.md
05_Reports/Final_Project_Audit_Report.md
08_Testing/Rerun_2026-12-05/Excel_Model_Test_Report_rerun.md          (original workbook)
08_Testing/Rerun_2026-12-05/Excel_Model_Test_Report_v2_workbook.md    (v2 workbook)
08_Testing/Rerun_2026-12-05/PowerBI_Test_Report_rerun.md              (original workbook)
08_Testing/Rerun_2026-12-05/PowerBI_Test_Report_v2_workbook.md        (v2 workbook)
08_Testing/Rerun_2026-12-05/PowerBI_DAX_Output_rerun.txt
08_Testing/Rerun_2026-12-05/PowerBI_model_metadata.txt
08_Testing/Rerun_2026-12-05/PowerBI_reopened_copy_2026-12-05.png
08_Testing/Rerun_2026-12-05/Infosys_Test_Report_rerun.md
08_Testing/Rerun_2026-12-05/Excel_recalc_diff_original_vs_v2.txt
```

Note on the re-run reports: they were produced by the project's own, unmodified test scripts, run from a scratch copy of the project. The scripts write fixed text, so the `_v2_workbook` reports still name the workbook `Finance_FPA_Model_FY2025-26.xlsx`. In those runs, the v2 file had been copied under that name inside the scratch copy only.

---

## 4. Completed improvements: details

### 4.1 Excel workbook v2: how the Test_Log was updated safely

- **Problem:** saving with openpyxl drops cached formula results, and Excel on this PC cannot save (Office is not activated).
- **Method:** the `.xlsx` was treated as a zip package. Every part was copied byte-for-byte except `xl/worksheets/sheet13.xml` (Test_Log). In that sheet, only these cells changed:
  - D28:G29: text constants, replaced with inline text ("299 / 299 checks", "297 / 297 checks", "PASS", and a note citing the evidence report).
  - The cached result of F32, from "23 / 0 / 2" to "25 / 0 / 0".
- **Unchanged:** all formulas (10,999), all other cached values, styles, named ranges, tables and `sharedStrings.xml`.
- **Proof that Excel agrees:**
  - Microsoft Excel opened the original and v2 read-only, ran `CalculateFull`, and exported all 18,613 non-empty cell values from both.
  - The only differences are the 9 intended cells (`Excel_recalc_diff_original_vs_v2.txt`). There are 0 error cells in either file.
  - A throw-away copy with F31/F32's cached values deliberately set to "STALE" came back as "PASS" and "25 / 0 / 0" after Excel recalculated. This shows Excel computed these formulas itself rather than echoing cached text.
- **Limitation:** rows #24 and #25 are text constants citing external test reports. They are not live formulas, because the Power BI and Infosys results live outside the workbook. The note in column G says so.
- **File size:** 217,005 bytes, against 251,378 bytes for the original. The difference comes from zip compression level only; the package contents are identical apart from `sheet13.xml`.

### 4.2 Presentation v2 (14 slides)

| Slide | Change |
|---|---|
| 11 | The third stat card "23 / 0 / 2 (Test_Log, pending)" was replaced by **"297 / 297 — Infosys: each figure found on its cited annual-report page; ties, ratios"**. The speaker notes explain the Test_Log history. |
| 13 (new) | **Limitations and next steps.** The limitations are taken from `Project_Documentation.md` §9; the next steps are proposals and are labelled "possible". It has speaker notes. |
| 2–12 | Slide numbers changed from "n / 13" to "n / 14" |
| 1, 14 | Unchanged at audit time. Placeholders `[Your Name]`, `[email]`, `[LinkedIn]` and `[LinkedIn / GitHub link]` kept as they were. *Later filled in with the user's details; see §9.* |

A text diff against the original confirmed that nothing else changed. Microsoft PowerPoint rendered all 14 slides; slides 11, 13 and 14 were inspected. The deck was opened read-only with no window, and the user's open presentation was not touched.

### 4.3 Resume v2

- Corrects the row count: 979 transaction rows + 72 budget rows + 46 master/opening rows = 1,097.
- Adds a contact header (placeholders at audit time; filled in later, see §9) and **Option C** (Infosys analysis). Its figures come from `Infosys_Ratios.csv`: revenue growth 6.1% (FY2025) and 9.6% (FY2026), EBIT margin 20.7–21.1%.
- Adds a skills block, ATS keywords, a 30-second spoken summary and a pre-send checklist.
- Explains that 358 = 59 + 299.
- No personal data was added during the audit. The user later supplied their details, which were filled in (see §9).

### 4.4 Power BI PBIX export: attempted, not achieved

1. A **copy** of the PBIP was opened in a separate Power BI Desktop instance (PID 1164) from `%LOCALAPPDATA%\Temp\fpa_audit\pbi`. The project folder was never opened.
2. Through UI Automation, File → Save as → *Browse this device* opened the Windows Save dialog. File type "Power BI file (*.pbix)" and a new target path (`...\fpa_audit\out\FPA_Dashboard.pbix`) were set with Win32 messages.
3. On Save, the dialog ignored these externally set values and asked **"FPA_Dashboard.pbip already exists. Do you want to replace it?"** That file was the temp copy. The answer was **not Yes**: the dialog was cancelled, and the instance was closed without saving.
4. Verified afterwards: the temp PBIP still has its original timestamp, the `out` folder is empty and no `.pbix` exists anywhere.
5. Conclusion: a PBIX cannot be produced reliably without driving the keyboard. The guide (§7) allows for this, and the PBIP is a complete, documented substitute. Manual step: see §7.

> **Update 14-Dec-2026:** superseded. A different input method (a real mouse click on the file-type list, then typing the path) worked. The PBIX was produced from a temp copy and validated, with no manual step. See §10.

---

## 5. Validation results (Phase 3, 05-Dec-2026)

| # | Area | Method | Result | Evidence |
|---|---|---|---|---|
| V1 | Source data integrity | 12 CSVs compared byte-for-byte with `_Original_Backup/`; SHA-256 snapshot before and after audit | **PASS: 12 / 12 identical; 168 / 168 project files unchanged** | §1 |
| V2 | Data dictionary | Every CSV column checked against `Data_Dictionary.csv` | **PASS: 66 / 66 columns documented (= 66 dictionary rows); 0 undocumented; 0 dictionary-only** | — |
| V3 | Keys and formats | ID uniqueness; composite keys (Month + Department, Account); ISO dates | **PASS**. The only duplicate is the planted `INV-2526-0043` (by design). 0 non-ISO dates. Budget: 72 rows, 6 departments, no duplicate Month + Department | — |
| V4 | Excel formulas | Excel `CalculateFull` (read-only) on the original workbook | **PASS: 0 error cells in 18,613 values**. The recalculated values equal the stored cached values (the original and v2 differ only in the 9 intended cells) | `Excel_recalc_diff_original_vs_v2.txt` |
| V5 | Excel calculations vs independent recalculation | `02_Excel_Model/scripts/test_excel_model.py` (unchanged), original workbook | **PASS: 59 / 59** | `Rerun_2026-12-05/Excel_Model_Test_Report_rerun.md` |
| V5b | Same, v2 workbook | Same script | **PASS: 59 / 59** | `..._v2_workbook.md` |
| V6 | Budget vs actual | Covered in V5. Revenue variance recomputed: (6,77,40,096.61 − 6,88,34,000) ÷ 6,88,34,000 = −1.59%, matches Summary | **PASS** | — |
| V7 | P&L | EBIT 43,27,469.73 − finance cost 5,25,000 = PBT 38,02,469.73; tax 9,57,081.63; PAT 28,45,388.10. The 12 monthly revenue, gross-profit and net-profit values sum to the FY totals. GM 42.00%, EBIT 6.39%, net 4.20% | **PASS** | Excel values |
| V8 | Cash flow | Opening 75,00,000 (`Opening_Balances.csv`) + inflows 6,93,00,266 − outflows 6,95,72,520.83 = closing 72,27,745.17. Opening + in − out = closing holds for **all 12 months** | **PASS** | Excel values |
| V9 | AP / AR ageing | Bucket totals equal outstanding: AR 1,06,33,048 = 1,06,33,048; AP 63,95,116 = 63,95,116. Partial-payment cases in V5 | **PASS** | — |
| V10 | Bank reconciliation | Adjusted bank 71,90,553.11 = adjusted book 71,90,553.11; difference 0; 7 exceptions classified; bank closing equals the raw statement | **PASS** | Excel values; V5 |
| V11 | Power BI model | Copy of PBIP opened in Power BI Desktop, refreshed from the original CSVs (read-only), metadata read from the engine | **PASS: 57 measures, all State = Ready, no errors; 15 relationships, all active** | `PowerBI_model_metadata.txt`, screenshot |
| V12 | Excel vs Power BI | `run_validation` queries (`validation_queries.dax`) and `validate_powerbi.py` (unchanged), original workbook | **PASS: 299 / 299**. DAX output identical to the 04-Dec run | `PowerBI_Test_Report_rerun.md`, `PowerBI_DAX_Output_rerun.txt` |
| V12b | Same, v2 workbook | Same | **PASS: 299 / 299** | `PowerBI_Test_Report_v2_workbook.md` |
| V13 | Infosys analysis and sources | `test_infosys.py` (unchanged): page citation for 142 figures, data sheet = register (111), Excel = Python ratios (42), cross-checks (2 tests covering 66 checks) | **PASS: 297 / 297** | `Infosys_Test_Report_rerun.md` |
| V14 | Infosys source files | SHA-256 against `SHA256SUMS.txt`; page counts; register fields | **PASS**. Both PDFs match; 370 and 384 pages, matching the report; 142 / 142 rows consolidated Ind AS, all with a PDF page | — |
| V15 | Documentation consistency | Counts quoted across all `.md` files (57 measures, 15 relationships, 25 sheets, 59 / 299 / 297 tests, 66 cross-checks) and key figures in the resume vs Excel values | **PASS, with 3 exceptions** listed in §6 | — |

**Totals re-run today:** 59 + 299 + 297 = 655 automated checks on the original files, all passed. The 59- and 299-check suites also passed on the v2 workbook. No test was marked passed without a run or a calculation shown above.

---

## 6. Failed or pending tests and open issues

| Item | Status | Detail |
|---|---|---|
| Failed tests | **None** | No test failed in any suite |
| Test_Log #24 / #25 in the **original** workbook | **Still shows PENDING** (by rule; original not modified) | Fixed only in `_v2.xlsx`. Proven by V12 and V13 |
| PBIX file | **Done 14-Dec-2026** (was pending on 05-Dec) | `03_PowerBI/FPA_Dashboard.pbix`; 12 / 12 validation checks passed; see §10 |
| `02_Excel_Model/README.md` line 23 | **Resolved 15-Dec-2026** (was: outdated wording, "PENDING until Day 2") | The original was not edited. The corrected text is in the new `02_Excel_Model/README_v2.md` (see §11) |
| Resume v1 "1,097 transactions" | Overstated wording (46 of those rows are master data) | Corrected in `Resume_Project_Section_v2.md` |
| Excel version wording | **Resolved 15-Dec-2026**: the user confirmed **Microsoft Office 2016** (consistent with the COM version 16.0 seen on 05-Dec) | Earlier the docs called it Office/Excel 2013. Corrected in the v2 documentation; see §12. Original files and generated test reports were not edited |
| `excel_calculate_values.ps1` | Fails today with "Cannot index into a null array" on the **original** workbook too | Cause: this Excel returns no `.Formula` text through COM. The script was not modified; a separate value-only export was used for V4. Only matters if the build pipeline is ever re-run (which memory notes say must not happen anyway) |

---

## 7. Remaining manual actions (for you)

1. ~~**Create the PBIX (about 1 minute):** open `03_PowerBI/FPA_Dashboard.pbip` in Power BI Desktop → File → Save as → Browse this device. Set *Save as type* to **Power BI file (*.pbix)**, name it `FPA_Dashboard.pbix` and save it in `03_PowerBI`. If an "Upgrade to TMDL" prompt appears, decline it.~~ **Done on 14-Dec-2026** by automation; no manual step was needed (see §10).
2. ~~**Fill in personal placeholders** in `FPA_Portfolio_Presentation_v2.pptx` (slides 1 and 14) and `Resume_Project_Section_v2.md`: `[Your Name]`, `[email]`, `[LinkedIn]`, `[GitHub]`, `[Month Year]`.~~ **Done on 05-Dec-2026** with details supplied by the user (see §9).
3. **Decide which versions to use:** the `_v2` workbook, deck and resume are ready to present. The originals remain as the historical record.
4. *(Optional)* Open `Finance_FPA_Model_FY2025-26_v2.xlsx` once in an activated Excel, check Test_Log rows 28–32 and save. That makes Excel write its own calculation stamp.
5. ~~*(Optional)* Keep a byte-identical backup copy of the original workbook, like the CSVs have.~~ **Covered by Git, 15-Dec-2026:** the original workbook is stored byte-exact (`* -text`) in commit `7c047dc`, locally and on GitHub, with the same blob hash as the working file. No duplicate file was added.
6. ~~*(Optional)* Update the outdated line in `02_Excel_Model/README.md`, or keep this report as the record.~~ **Done 15-Dec-2026** in the new `02_Excel_Model/README_v2.md`. The original is unchanged.
7. ~~Close the original deck in PowerPoint; the `~$` lock file will disappear.~~ **Resolved:** no `~$` lock file exists (checked 15-Dec-2026).

---

## 8. Final project completion status

| Module / deliverable | Status |
|---|---|
| 1 Source data & master data | ✅ Complete, verified |
| 2 Accounts payable | ✅ Complete, verified |
| 3 Accounts receivable | ✅ Complete, verified |
| 4 Bank reconciliation | ✅ Complete, verified |
| 5 Expense management | ✅ Complete, verified (in V5) |
| 6 Profit & loss | ✅ Complete, verified |
| 7 Budget vs actual | ✅ Complete, verified |
| 8 Cash flow & forecast | ✅ Complete, verified (the forecast is an assumption-based estimate) |
| 9 Power BI MIS dashboard | ✅ Complete as PBIP, verified; ✅ PBIX exported and validated on 14-Dec-2026 (§10) |
| 10 Testing & documentation | ✅ Complete; this audit report added |
| Infosys analysis | ✅ Complete, verified |
| MIS report, documentation, interview Q&A | ✅ Present; key figures consistent |
| Presentation | ✅ v2 ready and personalised (§9) |
| Resume section | ✅ v2 ready and personalised (§9) |

**Overall:**
- All modules and analytical deliverables are complete, and every automated check re-run on 05-Dec-2026 passed: 59 / 59, 299 / 299 and 297 / 297.
- The project is **portfolio-ready except for one user-only action**: the manual PBIX Save As. Personal details were filled in after the audit (§9).
- **Update 14-Dec-2026:** the PBIX now exists and passed validation, so no deliverable is outstanding. All suites were re-run and passed again (59 / 59, 299 / 299 against the PBIX, 297 / 297). The only remaining items are publishing to GitHub, which needs the user's approval, and the optional items in §7. See §10.
- No original file was changed.

---

## 9. Addendum (05-Dec-2026, after the audit): personal details filled in

The user supplied their personal details, and the placeholders were replaced in the **v2 files only**. The original deck and resume were not touched: their checksums are the same as before the edit.

| File | Placeholder | Replaced with |
|---|---|---|
| `09_Resume_Interview/Resume_Project_Section_v2.md` | `[Your Name]`, `[email]`, `[LinkedIn]`, `[GitHub]` (contact header) | Azmat Yasmin, the user's email, LinkedIn URL and GitHub profile URL |
| | `[Month Year]` · `[GitHub]` (Options A, B and C title lines) | December 2025 · GitHub profile URL |
| `07_Presentation/FPA_Portfolio_Presentation_v2.pptx` | Slide 1: `[Your Name] · [LinkedIn / GitHub link]` | Azmat Yasmin · LinkedIn URL · GitHub URL |
| | Slide 14: `[Your Name] · [email] · [LinkedIn]` | Azmat Yasmin · email · LinkedIn URL |
| | File properties: author (empty), last modified by ("Steve Canny", the python-pptx default) | Azmat Yasmin |

**Placeholders omitted:** none. The user supplied every detail.

**Other edits made at the same time:**
- **Resume v2:** the header note now says the details are filled in; "(placeholders — fill in yourself)" was removed from the contact heading; the pre-send checklist item for placeholders is ticked.
- **Deck v2 layout:** both edits were checked in a PowerPoint render.
  - On slide 1, the contact text box was widened from 8.0" to 11.5" (the width of the slide 14 footer) so the line does not wrap.
  - On slide 14, the contact details were moved to their own line, in the same font, size and colour.
  - A zip-level comparison with the pre-edit v2 deck shows that only `slide1.xml`, `slide13.xml` (displayed as slide 14) and `docProps/core.xml` changed. All speaker notes and the other 12 slides are byte-identical.
- **New files:**
  - `07_Presentation/preview_v2/slide-01.png … slide-14.png`: 1600×900 PowerPoint renders of the personalised v2 deck. The original `preview/` folder (13 images) was kept.
  - `07_Presentation/README_v2.md`: describes the v2 deck. The original `README.md` was not edited.
  - `09_Resume_Interview/README.md`: new folder README (there was none before). It marks the v2 resume as the one to use and the original as the historical record.
  - `README_v2.md` (project root): an updated copy of the main README.
    - Its folder and status tables point to the `_v2` files, the personalised deck and resume, the pending PBIX step and this audit (655 / 655 checks).
    - A "Which version to use" table pairs each v2 file with its original.
    - It states that `build_all.sh` and `build_presentation.py` must not be re-run.
    - The original `README.md` was not edited.

**Project date:** the user chose **December 2025** and confirmed it after being told about a possible inconsistency. Option C analyses the Infosys 2025-26 annual report (year to March 2026), and the retail model forecasts April 2026; both are later than December 2025. Be ready to explain the date if an interviewer asks.

---

## 10. Addendum (14-Dec-2026): PBIX export, final re-validation, Git and GitHub

**Ground rules followed:**
- No original file was modified.
- A SHA-256 manifest of 197 project files (the PBIP, both workbooks, decks, resumes, Infosys files, source data, test reports and READMEs) was taken first. It was re-checked after the export and after all tests, and every file was unchanged.
- The only existing files edited were this report and `README_v2.md`, as the user requested.

### 10.1 PBIX export: done

**Result:** `03_PowerBI/FPA_Dashboard.pbix`, 275,633 bytes, SHA-256 `864129ec…bb174ccd`.

**How it was produced:**
- It was saved from a temp copy of the PBIP (`%LOCALAPPDATA%\Temp\FPA_export_20261214`) in a separate Power BI Desktop instance (version 2.160.1151.0).
- Each step of File → Save as → Browse this device was performed with UI Automation.
- In the Save dialog, the approach of 05-Dec (Win32 messages, and keyboard input to the file-type box) again had no effect. What worked:
  1. Open the file-type drop-down.
  2. Make a real mouse click on **Power BI file (\*.pbix)**.
  3. Type the full target path into the file-name box.
  4. Read back both fields and check them in a screenshot before clicking **Save**.
- No replace prompt and no TMDL-upgrade prompt appeared, so nothing had to be accepted or declined.
- The instance was closed after the save.
- The original PBIP folder was never opened.

**Note:** a Power BI Desktop window that the user had opened ("Untitled", started 04:52) was running at the same time. It was not touched.

### 10.2 PBIX validation: 12 / 12 passed

Details are in `08_Testing/Rerun_2026-12-14/PBIX_Validation_Summary.md`.

| Check | Result |
|---|---|
| Pages / visuals | 6 / 59. All 68 report JSON parts are identical in content to the PBIP; none missing. The PBIP uses no theme or static resource files |
| Tables / measures / relationships | 18 / 57 / 15. All 57 DAX expressions are identical to `model.bim`, and all 15 relationships match by table and column |
| Imported data | Present: 221 KB `DataModel` part, and all 17 data tables return rows (for example, DimDate 365, Bank_Statement 281). `_Measures` is empty by design |
| `validation_queries.dax` on the reopened PBIX | Output byte-identical to the 04-Dec `08_Testing/PowerBI_DAX_Output.txt` |
| Power BI vs Excel (`validate_powerbi.py`) on that output | 299 / 299 passed (original workbook) and 299 / 299 passed (v2 workbook) |

### 10.3 Full re-run of the automated suites (scratch copy of the project)

| Suite | Original files | v2 workbook |
|---|---|---|
| Excel model | 59 / 59 | 59 / 59 |
| Power BI vs Excel (PBIX output) | 299 / 299 | 299 / 299 |
| Infosys | 297 / 297 | n/a |

The re-run used the same scripts, unchanged. The libraries came from PyPI: openpyxl 3.1.5, et-xmlfile 2.0.0 and pypdf 7.3.1. The original test reports in `08_Testing/` were not overwritten. Copies of today's reports are in `08_Testing/Rerun_2026-12-14/`.

### 10.4 New and edited files (14-Dec-2026)

| File | Change |
|---|---|
| `03_PowerBI/FPA_Dashboard.pbix` | New |
| `08_Testing/Rerun_2026-12-14/` | New: `PBIX_Validation_Summary.md`, the PBIX DAX output, model metadata, relationships, a screenshot of the reopened PBIX and five re-run test reports |
| `05_Reports/Final_Project_Audit_Report.md` | §3 row 5, §4.4 note, §6 PBIX row, §7 item 1, §8 row 9 and "Overall", and this §10 |
| `README_v2.md` | Status row for Power BI, the folder row for `03_PowerBI`, the "Which version to use" table and the header note |

These files were added on 06-Dec-2026 and are not listed in §9:
- `.gitignore`: excludes Office lock files, Python caches and the per-user Power BI `.pbi/localSettings.json` and `.pbi/cache.abf`.
- `.gitattributes`: `* -text`, so Git stores every file byte-exact and the SHA-256 checks still match after a clone.

### 10.5 Git and GitHub

- **Local repository:** branch `main`. The history (initial commit `7c047dc`) is preserved, and the 14-Dec files are added in a new commit on top of it.
- **GitHub CLI:** signed in as `azmatyasminn`, with `repo` scope.
- **Remote:** `origin` is `https://github.com/azmatyasminn/Finance-Operations-FPA-Project.git`. Earlier on 14-Dec-2026, GitHub reported that this repository did not exist. The repository contains the user's name, email and links (resume v2 and deck v2), so it was created only after the user approved, and as **private**.
- **GitHub repository (created 14-Dec-2026):**
  - URL: `https://github.com/azmatyasminn/Finance-Operations-FPA-Project`
  - Visibility: **Private** (an anonymous request returns 404)
  - Branch: `main`
- **Push:** a normal `git push -u origin main`, with no force push. The existing history (`7c047dc` → `46ac2a7`) is preserved.
- **Verified after the push:**
  - GitHub's `main` points to `46ac2a7`.
  - All 208 tracked files are present on GitHub (the GitHub file listing was complete, not truncated).
  - The PBIX on GitHub is identical to the local file: 275,633 bytes, same Git blob.
  - Local `main` tracks `origin/main` and is in sync with it.
  - The working tree was clean, under both WSL git and Windows git.
- **Later updates:** this §10.5 update was committed and pushed as a further commit on top of `46ac2a7`.
- **Clones:** the gitignored `cache.abf` means a fresh clone of the PBIP needs a refresh before it shows data. The committed PBIX carries its data.

### 10.6 Items left alone (no action without the user's instruction)

- `C:\Users\555\Documents\Power BI file.pbix` (17 KB, blank, dated 05-Dec) and `…\Power BI Desktop\TempSaves\Backups\FPA_Dashboard_UpgradeExploration.pbix` (auto-backup with no data). Neither is part of the project, and neither was used or deleted.
- The temp copies `%LOCALAPPDATA%\Temp\FPA_export_20261214` and `FPA_pbix_check_20261214` were **deleted on 14-Dec-2026** at the user's request. Both were confirmed gone, and no other file was touched.
- The optional items in §7 (4–6) and the Excel-version wording in §6 were unchanged as of 14-Dec-2026. For their status on 15-Dec-2026, see §11.

### 10.7 Windows Git authentication fix (14-Dec-2026)

- **Problem:** Windows Git (cmd) had no stored GitHub credential. Once the repository was private, `fetch`, `pull` and `push` from cmd could not authenticate. WSL Git was unaffected, because it authenticates through the GitHub CLI.
- **Fix:** the official Git Credential Manager browser sign-in (`git credential-manager github login --browser --username azmatyasminn`). The user approved it in the browser and reported that GitHub email verification was complete. Credential Manager stored the credential itself, so no token was displayed or handled manually.
- **Verified after the fix:**
  - Credential Manager lists the account `azmatyasminn`.
  - In both Windows Git (cmd, with prompts disabled) and WSL Git, `git ls-remote origin` and `git fetch origin` succeeded.
  - Local `main` and `origin/main` are both at `4d1854c` (0 ahead, 0 behind).
  - The repository is still **private**.
  - The working tree is clean under both Git installations.
  - The remote URL is unchanged.
- **No changes:** no project files or existing commits were modified during authentication or verification.

---

## 11. Final end-to-end audit (15-Dec-2026)

**Scope:** the whole project folder, re-checked against this report.

**Rules followed:**
- All tests ran on a scratch copy of the project, or on a temp copy of the PBIX in a separate Power BI instance. That instance was closed and the temp copy deleted afterwards.
- No deliverable, original file or calculation was changed.
- A Power BI window the user had open was not touched.

### 11.1 Validation results (all actually run on 15-Dec-2026)

| # | Check | Result |
|---|---|---|
| F1 | File integrity vs the 14-Dec SHA-256 manifest (197 files) | Unchanged, except the two documents edited on 14-Dec as recorded in §10.4 |
| F2 | Excel model test suite, original workbook | **PASS 59 / 59** |
| F3 | Excel model test suite, v2 workbook | **PASS 59 / 59** |
| F4 | Excel formulas, both workbooks | 25 sheets and 10,999 formulas each, with 0 error values. There are no functions newer than Excel 2013; an "IFS" text match was only part of SUMIFS/COUNTIFS. The 621 formulas without a stored result are all `IF(…,"")` blanks (Bank_Statement 279, Cashbook 286, Bank_Reconciliation 56). Original and v2 differ only in 8 Test_Log cells (D28:G29). Test_Log reads 23 / 0 / 2 in the original and 25 / 0 / 0 in v2 |
| F5 | PBIX reopened in Power BI Desktop 2.160 (temp copy) | 18 tables, 57 measures and 15 relationships. DimDate has 365 rows and Bank_Statement 281 |
| F6 | `validation_queries.dax` run fresh on the PBIX | Output byte-identical to the 04-Dec baseline |
| F7 | Power BI vs Excel (`validate_powerbi.py`) on the fresh output | **PASS 299 / 299** (original workbook) and **PASS 299 / 299** (v2 workbook) |
| F8 | PBIP vs PBIX report definition | 68 / 68 JSON parts identical in content; all PBIP JSON parses |
| F9 | Infosys test suite | **PASS 297 / 297** |
| F10 | Infosys sources | Both PDFs match `SHA256SUMS.txt`. All 142 `Source_Register.csv` rows cite a PDF page and a printed page, in one of the two reports present |
| F11 | Presentations | v2: 14 slides, 14 notes, 14 previews, no placeholders. Original: 13 / 13 / 13, with placeholders by design. Both files are intact with no broken internal links |
| F12 | Figures across the deck, resume v2, interview Q&A, MIS report and READMEs | Consistent with Excel and Power BI. Revenue ₹6.77 crore, net profit ₹28.45 lakh, AR ₹1.06 crore, AP ₹63.95 lakh, book cash ₹72.28 lakh, bank ₹65.02 lakh, forecast ₹80.99 lakh, test counts 59 / 299 / 297 |
| F13 | Leftover temporary or lock files in the project | None |

**Totals today:**
- 59 + 299 + 297 = 655 checks on the original files, all passed.
- On the v2 workbook: 59 + 299 checks, also all passed.

Evidence is in `08_Testing/Rerun_2026-12-15/`: five test reports, the fresh PBIX DAX output and a screenshot of the reopened PBIX.

### 11.2 Issues found and fixed (documentation only)

| Issue | Fix |
|---|---|
| `02_Excel_Model/README.md` (original) said Test_Log #24/#25 were "PENDING until Day 2". It did not mention the v2 workbook, and it told readers to run `build_all.sh`, which overwrites the validated workbook | New **`02_Excel_Model/README_v2.md`** with the v2 workbook, correct Test_Log status, a do-not-run warning, the formula check results and a neutral Excel-version note. The original was not edited |
| `03_PowerBI/README.md` (original) said the PBIX was "not automated" and did not list it. It also didn't warn that `build_powerbi_project.py` overwrites the PBIP, or that a GitHub clone of the PBIP has no data cache | New **`03_PowerBI/README_v2.md`**, a copy of the original with only those points changed. The original was not edited |
| `README_v2.md` described `05_Reports` as holding "P&L … dashboard exports", but it holds the MIS report and this audit. It had no pointers to the folder README_v2 files or the 15-Dec audit | Corrected the `05_Reports` row, added pointers for `02_Excel_Model` and `03_PowerBI`, a "Folder READMEs" row, and the 15-Dec status |
| This report: §6 README row, §7 items 5–7 and §10.6 (temp folders) were out of date | Updated in place, keeping the earlier wording struck through or quoted |

**Not changed, because these documents are accurate as written:**
- `08_Testing/Test_Summary.md` and `06_Documentation/Project_Documentation.md` state the **original** workbook's 23 / 0 / 2 and explain why.
- The original root `README.md` and the folder `README.md` files are kept as the historical record, as in §9.

### 11.3 Completeness checklist

| Deliverable (project guide) | Required? | Status |
|---|---|---|
| Synthetic source data and data dictionary (Module 1) | Required | ✅ 12 CSVs plus a byte-identical backup |
| Excel finance model, Modules 1–8 | Required | ✅ Original and v2; 59 / 59 |
| Power BI MIS dashboard (Module 9) | Required | ✅ PBIP and PBIX; 299 / 299 |
| Testing and validation (Module 10) | Required | ✅ Test_Log, three suites, re-run evidence (05-, 14- and 15-Dec) |
| Infosys analysis with sources | Required | ✅ 297 / 297; 142 sourced figures |
| MIS report | Required | ✅ `05_Reports/MIS_Report_FY2025-26.md` |
| Documentation | Required | ✅ `06_Documentation/Project_Documentation.md`, folder READMEs |
| Presentation | Required | ✅ v2, 14 slides, personalised |
| Resume section and interview Q&A | Required | ✅ v2, personalised; 28 Q&As |
| Single-file PBIX | Optional (guide allows the PBIP) | ✅ Done 14-Dec |
| Byte-identical backup of the original workbook | Optional | ✅ Covered by Git (§7 item 5) |
| Excel saves its own calculation stamp in v2 (§7 item 4) | Optional | ⏳ Not possible here: Office is not activated, so Excel cannot save. No result depends on it |
| Confirm the Office/Excel version wording (§6) | Optional, cosmetic | ✅ Resolved later on 15-Dec-2026: Microsoft Office 2016 (§12) |

**Blockers:** none. No required deliverable is missing or incomplete.

### 11.4 Git and GitHub

- These 15-Dec changes were committed on top of `3429d9f` and pushed with a normal push to the private repository `azmatyasminn/Finance-Operations-FPA-Project`:
  - the two new folder README_v2 files
  - the `README_v2.md` and audit report updates
  - `08_Testing/Rerun_2026-12-15/`
- No credentials or tokens are stored in the repository.

---

## 12. Office version correction (15-Dec-2026)

**Fact:** on 15-Dec-2026 the user confirmed that the installed Office is **Microsoft Office 2016**. This matches the internal version 16.0 that Excel's COM interface reported on 05-Dec-2026 (§6). Earlier documentation called it "Office 2013" or "Excel 2013".

**Two kinds of "2013" in the project:**
1. **Installed version (incorrect):** statements that Office/Excel 2013 was installed, or that it calculated the values. These were corrected in the v2 documentation.
2. **Compatibility target (correct, unchanged):** "Excel 2013-compatible formulas". The model deliberately avoids functions newer than Excel 2013, and the test "Functions not available in Excel 2013" checks this, so the statement is still true. It stays as written in:
   - `README_v2.md` and `02_Excel_Model/README_v2.md`
   - the resume v1/v2 bullets and interview Q21
   - the build and test scripts
   - the original deck's build script (the deck itself was not touched)

**Corrected (documentation only):**

| File | Change |
|---|---|
| `02_Excel_Model/README_v2.md` | The PC note now says Microsoft Office 2016. The formulas section notes that the values were calculated by Excel 2016, while the formulas are 2013-compatible |
| `06_Documentation/Project_Documentation_v2.md` | **New** v2 copy of `Project_Documentation.md`. "Tools" now reads Excel 2016 with 2013-compatible formulas, §9 says "Office 2016 on the build PC is not activated", and pointers go to the folder README_v2 files. Everything else is unchanged |
| `README_v2.md` | The "Tools" line now names Microsoft Excel 2016. A pointer and a "Which version to use" row were added for `Project_Documentation_v2.md` |
| This report | §6 "Excel version wording" and the §11.3 checklist row are marked resolved; header updated; this §12 |

**Not edited (records or originals), with this erratum applying to them:**
- The originals `02_Excel_Model/README.md` (line 49) and `06_Documentation/Project_Documentation.md` (§9) say "Office 2013".
- The generated Excel test reports say "values calculated by Microsoft Excel 2013" in their header line:
  - `08_Testing/Excel_Model_Test_Report.md`
  - its re-run copies in `Rerun_2026-12-05`, `Rerun_2026-12-14` and `Rerun_2026-12-15`
- That label comes from a fixed string in `02_Excel_Model/scripts/test_excel_model.py`. The script was not changed. **Read "Excel 2013" in those headers as "Excel 2016".** No test result, figure or formula is affected.

No workbook, formula, Power BI file or presentation was modified.

---

## 13. GitHub landing-page README (15-Dec-2026)

- **New `README.md`:** a recruiter-facing overview for the repository's landing page. Its figures come from §11 and §12 and from the MIS report; no new results are claimed.
- **Original root README:** with the user's approval, it was renamed with `git mv` from `README.md` to **`README_original.md`**. Its content is byte-identical (same Git blob `e730a1a`), and its history is preserved. Mentions of "the original `README.md`" in §9 and in the originals describe that same file before the rename.
- **References updated:** `README_v2.md` (header note and "Which version to use" table) now points to `README_original.md`.
- **Author section:** education details as supplied by the user: MBA Finance, Maulana Azad National Urdu University, 2025; B.Tech Computer Science, Maulana Azad National Urdu University, 2023. The section has no email address or phone number.
- **Unchanged:** no workbook, Power BI file, PDF, presentation, resume or test evidence.
