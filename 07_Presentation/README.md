# 07_Presentation — Portfolio presentation

| File | Purpose |
|---|---|
| `FPA_Portfolio_Presentation.pptx` | 13-slide deck (16:9) with speaker notes on every slide. It suits a 10–15 minute portfolio or interview walkthrough. |
| `preview/slide-01.png … slide-13.png` | Images of each slide, rendered by Microsoft PowerPoint, for a quick look without opening the deck |
| `scripts/build_presentation.py` | Rebuilds the deck. KPI cards, charts and the bank-rec table read the Excel model's values (read-only); slide 12 reads the Infosys register. The deck therefore matches the source files. |

**Storyline:** problem → architecture → headline results → P&L → budget vs actual → working capital → cash → bank reconciliation → Power BI dashboard → testing → Infosys analysis (real data) → skills demonstrated.

**Before using it:**
- Replace `[Your Name]`, `[email]` and `[LinkedIn / GitHub link]` on slides 1 and 13.
- Slide 12 (Infosys) reads its figures from `04_Infosys_Analysis/Source_Register.csv` and `Infosys_Ratios.csv`, and its footer marks the data as real and public.

Rebuild (needs `python-pptx`, `openpyxl`, `Pillow`): `python3 07_Presentation/scripts/build_presentation.py`
The file was checked with the pptx skill's `validate.py` (all checks passed), and every slide was rendered in PowerPoint and inspected.
