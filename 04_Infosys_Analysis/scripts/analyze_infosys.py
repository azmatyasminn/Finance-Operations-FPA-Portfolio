"""
Step 2: cross-checks, ratios and the Excel workbook for the Infosys analysis.
Reads Source_Register.csv (built by extract_infosys.py). Writes:
  Cross_Checks.csv, Infosys_Ratios.csv, Infosys_Analysis.xlsx (live formulas: Data <- SUMIFS on Source_Register, Ratios <- Data)
Python computes every ratio independently so the Excel results can be tested (test_infosys.py).
"""
import csv
import os

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

BASE = os.path.abspath(os.path.join(os.path.dirname(__file__), ".."))
FYS = ["FY2024", "FY2025", "FY2026"]
reg = list(csv.DictReader(open(os.path.join(BASE, "Source_Register.csv"), encoding="utf-8")))
for r in reg:
    r["Value"] = float(r["Value"])
P = {(r["Metric"], r["Fiscal_Year"]): r["Value"] for r in reg if r["Used_As_Primary"] == "yes"}


def v(m, fy):
    return P.get((m, fy))


# ------------------------------------------------------------------ cross-checks
checks = []


def chk(kind, name, a, b, src):
    checks.append(dict(Check_Type=kind, Check=name, Value_A=a, Value_B=b, Difference=round(a - b, 2), Result="PASS" if abs(a - b) < 0.5 else "FAIL",
                       Source=src))


# 1. comparatives: FY2025 in the 2025-26 report vs FY2025 as originally reported in the 2024-25 report
by = {}
for r in reg:
    by.setdefault((r["Metric"], r["Fiscal_Year"]), {})[r["Report"]] = r
for (m, fy), d in sorted(by.items()):
    if fy == "FY2025" and "AR2025-26" in d and "AR2024-25" in d:
        a, b = d["AR2025-26"], d["AR2024-25"]
        chk("Comparative vs original", f"{m} FY2025", a["Value"], b["Value"],
            f"AR2025-26 p{a['PDF_Page']} (comparative) vs AR2024-25 p{b['PDF_Page']} (current year)")

# 2. internal arithmetic ties, per report and year (using each report's own figures)
for rep, cols in (("AR2025-26", ("FY2026", "FY2025")), ("AR2024-25", ("FY2025", "FY2024"))):
    R = {(r["Metric"], r["Fiscal_Year"]): r["Value"] for r in reg if r["Report"] == rep}
    g = lambda m, fy: R.get((m, fy))
    for fy in cols:
        t = f"{rep} {fy}"
        chk("Balance sheet tie", f"{t}: total assets = total equity and liabilities", g("Total assets", fy), g("Total equity and liabilities", fy), rep)
        chk("Balance sheet tie", f"{t}: non-current + current assets = total assets",
            g("Total non-current assets", fy) + g("Total current assets", fy), g("Total assets", fy), rep)
        chk("Balance sheet tie", f"{t}: equity + non-current + current liabilities = total",
            g("Total equity", fy) + g("Total non-current liabilities", fy) + g("Total current liabilities", fy), g("Total equity and liabilities", fy), rep)
        chk("P&L tie", f"{t}: revenue + other income = total income",
            g("Revenue from operations", fy) + g("Other income, net", fy), g("Total income", fy), rep)
        pbe = g("Profit before exceptional item and tax", fy)
        pbe = pbe if pbe is not None else g("Profit before tax", fy)
        chk("P&L tie", f"{t}: total income − total expenses = profit before exceptional item and tax",
            g("Total income", fy) - g("Total expenses", fy), pbe, rep)
        exc = g("Exceptional item - Impact of Labour Codes", fy) or 0.0
        chk("P&L tie", f"{t}: profit before exceptional item − exceptional item = PBT", pbe - exc, g("Profit before tax", fy), rep)
        chk("P&L tie", f"{t}: PBT − current tax − deferred tax = profit for the year",
            g("Profit before tax", fy) - g("Current tax", fy) - g("Deferred tax", fy), g("Profit for the year", fy), rep)
        chk("Cash flow tie", f"{t}: closing cash in cash flow = cash on balance sheet",
            g("Cash and cash equivalents at end of period", fy), g("Cash and cash equivalents", fy), rep)
with open(os.path.join(BASE, "Cross_Checks.csv"), "w", newline="", encoding="utf-8") as f:
    w = csv.DictWriter(f, fieldnames=list(checks[0].keys())); w.writeheader(); w.writerows(checks)

# ------------------------------------------------------------------ ratios (independent Python calculation)
def pbe(fy):
    x = v("Profit before exceptional item and tax", fy)
    return x if x is not None else v("Profit before tax", fy)


def avg(m, fy):
    prev = FYS[FYS.index(fy) - 1] if FYS.index(fy) > 0 else None
    return (v(m, fy) + v(m, prev)) / 2 if prev and v(m, prev) is not None else None


def growth(fy):
    i = FYS.index(fy)
    return v("Revenue from operations", fy) / v("Revenue from operations", FYS[i - 1]) - 1 if i > 0 else None


RATIOS = [  # name, unit, python fn, excel formula template ({c}=this column, {p}=previous column), definition
    ("Revenue growth", "%", growth, "=IF(ISNUMBER({p}{Revenue from operations}),{c}{Revenue from operations}/{p}{Revenue from operations}-1,\"n.a.\")",
     "Revenue from operations / prior year − 1"),
    ("EBIT margin (before exceptional item)", "%",
     lambda fy: (pbe(fy) + v("Finance cost", fy) - v("Other income, net", fy)) / v("Revenue from operations", fy),
     "=({c}{PBE}+{c}{Finance cost}-{c}{Other income, net})/{c}{Revenue from operations}",
     "(Profit before exceptional item and tax + finance cost − other income) / revenue"),
    ("Net profit margin", "%", lambda fy: v("Profit for the year", fy) / v("Revenue from operations", fy),
     "={c}{Profit for the year}/{c}{Revenue from operations}", "Profit for the year / revenue"),
    ("Effective tax rate", "%", lambda fy: (v("Current tax", fy) + v("Deferred tax", fy)) / v("Profit before tax", fy),
     "=({c}{Current tax}+{c}{Deferred tax})/{c}{Profit before tax}", "(Current tax + deferred tax) / profit before tax"),
    ("Employee cost % of revenue", "%", lambda fy: v("Employee benefit expenses", fy) / v("Revenue from operations", fy),
     "={c}{Employee benefit expenses}/{c}{Revenue from operations}", "Employee benefit expenses / revenue"),
    ("Sub-contractor cost % of revenue", "%", lambda fy: v("Cost of technical sub-contractors", fy) / v("Revenue from operations", fy),
     "={c}{Cost of technical sub-contractors}/{c}{Revenue from operations}", "Cost of technical sub-contractors / revenue"),
    ("Return on equity (ROE)", "%",
     lambda fy: v("Profit attributable to owners of the Company", fy) / avg("Equity attributable to equity holders of the Company", fy)
     if avg("Equity attributable to equity holders of the Company", fy) else None,
     "=IF(ISNUMBER({p}{Equity attributable to equity holders of the Company}),{c}{Profit attributable to owners of the Company}/AVERAGE({c}{Equity attributable to equity holders of the Company},{p}{Equity attributable to equity holders of the Company}),\"n.a.\")",
     "Profit attributable to owners / average equity attributable to owners (opening + closing) / 2"),
    ("Current ratio", "x", lambda fy: v("Total current assets", fy) / v("Total current liabilities", fy),
     "={c}{Total current assets}/{c}{Total current liabilities}", "Total current assets / total current liabilities"),
    ("DSO (year-end trade receivables)", "days", lambda fy: v("Trade receivables (current)", fy) / v("Revenue from operations", fy) * 365,
     "={c}{Trade receivables (current)}/{c}{Revenue from operations}*365", "Trade receivables / revenue × 365 (excludes unbilled revenue)"),
    ("Cash conversion (CFO / profit)", "x", lambda fy: v("Net cash generated by operating activities", fy) / v("Profit for the year", fy),
     "={c}{Net cash generated by operating activities}/{c}{Profit for the year}", "Net cash from operating activities / profit for the year"),
    ("Free cash flow", "INR crore",
     lambda fy: v("Net cash generated by operating activities", fy) + v("Capital expenditure (PPE and intangibles, net)", fy) + v("Payment of lease liabilities", fy),
     "={c}{Net cash generated by operating activities}+{c}{Capital expenditure (PPE and intangibles, net)}+{c}{Payment of lease liabilities}",
     "CFO − capex (net) − lease payments (capex and lease payments are negative in the cash flow)"),
    ("Capex % of revenue", "%", lambda fy: -v("Capital expenditure (PPE and intangibles, net)", fy) / v("Revenue from operations", fy),
     "=-{c}{Capital expenditure (PPE and intangibles, net)}/{c}{Revenue from operations}", "Capex (net of sale proceeds) / revenue"),
    ("Dividend payout (cash paid)", "%", lambda fy: -v("Payment of dividends", fy) / v("Profit attributable to owners of the Company", fy),
     "=-{c}{Payment of dividends}/{c}{Profit attributable to owners of the Company}",
     "Dividends paid in the year (cash flow) / profit attributable to owners. Cash paid in a year includes the previous year's final dividend."),
    ("Total cash returned to shareholders % of profit", "%",
     lambda fy: -(v("Payment of dividends", fy) + (v("Buyback of equity shares incl. transaction costs", fy) or 0)) / v("Profit attributable to owners of the Company", fy),
     "=-({c}{Payment of dividends}+IF(ISNUMBER({c}{Buyback of equity shares incl. transaction costs}),{c}{Buyback of equity shares incl. transaction costs},0))/{c}{Profit attributable to owners of the Company}",
     "(Dividends paid + buyback) / profit attributable to owners"),
]
ratio_rows = []
for name, unit, fn, _, d in RATIOS:
    row = dict(Ratio=name, Unit=unit, Definition=d)
    for fy in FYS:
        try:
            x = fn(fy)
        except TypeError:
            x = None
        row[fy] = "n.a." if x is None else round(x, 6)
    ratio_rows.append(row)
with open(os.path.join(BASE, "Infosys_Ratios.csv"), "w", newline="", encoding="utf-8") as f:
    w = csv.DictWriter(f, fieldnames=["Ratio", "Unit"] + FYS + ["Definition"]); w.writeheader(); w.writerows(ratio_rows)

# ------------------------------------------------------------------ Excel workbook (Excel 2013-compatible formulas)
NAVY, HDR, INP = "1F3864", PatternFill("solid", fgColor="1F3864"), PatternFill("solid", fgColor="DDEBF7")
wb = Workbook()
ws = wb.active; ws.title = "Cover"
cover = ["Infosys Limited — analysis of publicly reported consolidated financial statements (Ind AS)",
         "REAL company data. Kept separate from the fictional Nilgiri Lane Retail model; nothing here feeds the synthetic model.",
         "Sources: Infosys Integrated Annual Reports 2025-26 (revised NSE submission 30-May-2026) and 2024-25 (NSE filing 02-Jun-2025),",
         "downloaded from NSE corporate filings (nsearchives.nseindia.in); files and SHA-256 checksums in source_reports/.",
         "Units: INR crore unless stated; EPS in INR per share. Basis: consolidated.",
         "Sheets: Source_Register (every figure with report, PDF page, printed page, statement) → Data (SUMIFS on the register) → Ratios → Checks.",
         "Primary value per year = latest report containing it (FY2026, FY2025 from AR2025-26; FY2024 from AR2024-25).",
         "Built by scripts/extract_infosys.py and scripts/analyze_infosys.py; formulas evaluated by Excel and tested by scripts/test_infosys.py."]
for i, t in enumerate(cover, 1):
    ws.cell(i, 1, t).font = Font(bold=(i == 1), size=14 if i == 1 else 11, color=NAVY if i == 1 else "000000")
ws.column_dimensions["A"].width = 140

# Source register sheet
sr = wb.create_sheet("Source_Register")
cols = list(reg[0].keys())
for j, c in enumerate(cols, 1):
    cell = sr.cell(1, j, c); cell.font = Font(bold=True, color="FFFFFF"); cell.fill = HDR
for i, r in enumerate(reg, 2):
    for j, c in enumerate(cols, 1):
        val = r[c]
        if c in ("PDF_Page", "Printed_Page") and str(val).isdigit():
            val = int(val)
        sr.cell(i, j, val)
    sr.cell(i, 3).number_format = "#,##0.00"
for j, wdt in enumerate([44, 11, 13, 14, 20, 48, 11, 70, 9, 12, 13, 50, 15], 1):
    sr.column_dimensions[get_column_letter(j)].width = wdt
sr.freeze_panes = "A2"
nreg = len(reg) + 1
VCOL, MCOL, FCOL, UCOL = f"Source_Register!$C$2:$C${nreg}", f"Source_Register!$A$2:$A${nreg}", f"Source_Register!$B$2:$B${nreg}", f"Source_Register!$M$2:$M${nreg}"

# Data sheet
dsh = wb.create_sheet("Data")
dsh["A1"] = "Primary values (INR crore; EPS in INR) — each cell is a SUMIFS on Source_Register where Used_As_Primary = yes; 'n.a.' if not reported"
dsh["A1"].font = Font(bold=True, color=NAVY)
for j, h in enumerate(["Metric"] + FYS, 1):
    c = dsh.cell(3, j, h); c.font = Font(bold=True, color="FFFFFF"); c.fill = HDR
metrics = []
for r in reg:
    if r["Metric"] not in metrics:
        metrics.append(r["Metric"])
ROW = {}
for i, m in enumerate(metrics, 4):
    ROW[m] = i
    dsh.cell(i, 1, m)
    for j, fy in enumerate(FYS, 2):
        col = get_column_letter(j)
        f = (f'=IF(COUNTIFS({MCOL},$A{i},{FCOL},{col}$3,{UCOL},"yes")=0,"n.a.",'
             f'SUMIFS({VCOL},{MCOL},$A{i},{FCOL},{col}$3,{UCOL},"yes"))')
        c = dsh.cell(i, j, f); c.number_format = "#,##0.00" if "EPS" in m else "#,##0"
pbe_row = len(metrics) + 5
dsh.cell(pbe_row, 1, "Profit before exceptional item and tax (PBT where no exceptional item is reported)")
for j in range(2, 5):
    col = get_column_letter(j)
    dsh.cell(pbe_row, j, f'=IF(ISNUMBER({col}{ROW["Profit before exceptional item and tax"]}),{col}{ROW["Profit before exceptional item and tax"]},{col}{ROW["Profit before tax"]})').number_format = "#,##0"
ROW["PBE"] = pbe_row
dsh.column_dimensions["A"].width = 60
for c in "BCD":
    dsh.column_dimensions[c].width = 14

# Ratios sheet
rs = wb.create_sheet("Ratios")
rs["A1"] = "Infosys — key ratios (consolidated)"; rs["A1"].font = Font(bold=True, size=14, color=NAVY)
for j, h in enumerate(["Ratio", "Unit"] + FYS + ["Definition"], 1):
    c = rs.cell(3, j, h); c.font = Font(bold=True, color="FFFFFF"); c.fill = HDR
for i, (name, unit, _, tmpl, d) in enumerate(RATIOS, 4):
    rs.cell(i, 1, name); rs.cell(i, 2, unit); rs.cell(i, 6, d).alignment = Alignment(wrap_text=True)
    for j, fy in enumerate(FYS, 3):
        c, p = get_column_letter(j - 1), get_column_letter(j - 2)
        f = tmpl
        for m, rr in ROW.items():
            f = f.replace("{c}{" + m + "}", f"Data!{c}{rr}").replace("{p}{" + m + "}", f"Data!{p}{rr}")
        if j == 3 and "{p}" in tmpl:          # FY2024 has no prior year in this dataset
            f = '="n.a."'
        assert "{" not in f, (name, f)
        cell = rs.cell(i, j, f'=IFERROR({f[1:]},"n.a.")' if f != '="n.a."' else f)
        cell.number_format = "0.0%" if unit == "%" else ("0.0" if unit == "days" else ("0.00" if unit == "x" else "#,##0"))
rs.column_dimensions["A"].width = 46; rs.column_dimensions["B"].width = 10; rs.column_dimensions["F"].width = 90
for c in "CDE":
    rs.column_dimensions[c].width = 12
RATIO_CELLS = {name: (4 + k) for k, (name, *_rest) in enumerate(RATIOS)}

# Checks sheet (static values from the Python cross-checks, plus live balance-sheet ties)
cs = wb.create_sheet("Checks")
for j, h in enumerate(list(checks[0].keys()), 1):
    c = cs.cell(1, j, h); c.font = Font(bold=True, color="FFFFFF"); c.fill = HDR
for i, r in enumerate(checks, 2):
    for j, k in enumerate(r.keys(), 1):
        cs.cell(i, j, r[k])
n = len(checks) + 3
cs.cell(n, 1, "Live check (formula)"); cs.cell(n, 2, "Data: total assets − total equity and liabilities, all years")
cs.cell(n, 3, f'=SUMPRODUCT(ABS(Data!B{ROW["Total assets"]}:D{ROW["Total assets"]}-Data!B{ROW["Total equity and liabilities"]}:D{ROW["Total equity and liabilities"]}))')
cs.cell(n, 6, f'=IF(C{n}<0.5,"PASS","FAIL")')
cs.cell(n + 1, 1, "Overall"); cs.cell(n + 1, 2, "All cross-checks")
cs.cell(n + 1, 6, f'=IF(AND(COUNTIF(F2:F{len(checks) + 1},"FAIL")=0,F{n}="PASS"),"PASS","FAIL")')
for j, wdt in enumerate([24, 80, 14, 14, 12, 8, 60], 1):
    cs.column_dimensions[get_column_letter(j)].width = wdt
wb.calculation.fullCalcOnLoad = True
wb.save(os.path.join(BASE, "Infosys_Analysis.xlsx"))

# ------------------------------------------------------------------ console summary
fails = [c for c in checks if c["Result"] != "PASS"]
print(f"Cross-checks: {len(checks)} run, {len(checks) - len(fails)} pass, {len(fails)} fail")
for c in fails:
    print("FAIL", c)
for r in ratio_rows:
    print(f"{r['Ratio']:48} " + "  ".join(f"{r[fy]:>10}" if isinstance(r[fy], str) else (f"{r[fy]:>10.1%}" if r['Unit'] == '%' else f"{r[fy]:>10,.2f}") for fy in FYS))
