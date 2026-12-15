# 07_Presentation — Portfolio presentation, version 2

This README covers the **v2 deck**. `README.md` describes the original 13-slide deck and is kept unchanged.

| File | Purpose |
|---|---|
| `FPA_Portfolio_Presentation_v2.pptx` | **Use this one.** 14-slide deck (16:9) with speaker notes on every slide, personalised with the author's name and links. It suits a 10–15 minute portfolio or interview walkthrough. |
| `preview_v2/slide-01.png … slide-14.png` | Images of each v2 slide at 1600×900, rendered by Microsoft PowerPoint on 05-Dec-2026, for a quick look without opening the deck |
| `FPA_Portfolio_Presentation.pptx` | Original 13-slide deck, kept as the historical record. It still contains the personal placeholders. |
| `preview/slide-01.png … slide-13.png` | Images of the original deck |
| `scripts/build_presentation.py` | Builds the **original** deck only (see "Rebuilding" below) |

## What changed from the original deck

| Slide (v2) | Change |
|---|---|
| 1 | Placeholders replaced: **Azmat Yasmin · LinkedIn · GitHub**. The contact text box was widened to the same width as the other footers so that the line does not wrap. |
| 11 | The stale third stat card "23 / 0 / 2 (Test_Log, pending)" was replaced by **"297 / 297 — Infosys"** (each figure found on its cited annual-report page; ties, ratios). The speaker notes explain the Test_Log history. |
| 13 (new) | **Limitations and next steps.** The limitations come from `Project_Documentation.md` §9. The next steps are proposals, labelled "possible". It has speaker notes. |
| 14 | Former slide 13. Placeholders replaced: **Azmat Yasmin · email · LinkedIn**, on their own line below the "Files: …" line. |
| 2–13 | Slide numbers changed from "n / 13" to "n / 14" |
| File properties | Author and "last modified by" set to Azmat Yasmin |

Everything else, including the design, the formatting and all speaker notes, is unchanged. Details of the content changes are in `05_Reports/Final_Project_Audit_Report.md` §4.2.

## Storyline (14 slides)

1. Title
2. The business problem
3. How the system fits together
4. FY 2025-26 at a glance
5. Where the margin goes
6. Budget vs actual
7. Working capital: collections are the main risk
8. Profit is not cash
9. Bank reconciliation: difference ₹0.00
10. Power BI MIS dashboard
11. Testing: every number checked twice
12. Real-company analysis: Infosys
13. Limitations and next steps
14. What this project demonstrates

## Before using it

- Slides 1 and 14 show your name, email and profile links. Check that you are happy for these to be visible before you share the deck publicly.
- Keep the words *synthetic* / *fictional* for Nilgiri Lane Retail. Slide 12 (Infosys) uses real public data, and its footer says so.
- Be ready to explain every number (see `09_Resume_Interview/Interview_QA.md`).

## Rebuilding

The v2 deck was **not** produced by `scripts/build_presentation.py`. It was made by editing a copy of the original deck. The script builds only the original 13-slide deck, and it writes to `FPA_Portfolio_Presentation.pptx`, so running it would **overwrite the original**. Do not run it unless you mean to replace the original. Make any further changes directly in `FPA_Portfolio_Presentation_v2.pptx`.

To refresh the preview images after editing the v2 deck, export each slide from PowerPoint as a 1600×900 PNG into `preview_v2/`, named `slide-NN.png`.
