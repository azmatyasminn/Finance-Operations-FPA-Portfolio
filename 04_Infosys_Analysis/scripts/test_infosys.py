"""
Tests for the Infosys analysis. Writes 08_Testing/Infosys_Test_Report.md.
 1. Page citation: every register value is searched for, as printed, in the raw text of the cited PDF page
    (independent of the label parser).
 2. Data sheet (Excel-calculated SUMIFS) = primary register values.
 3. Ratios sheet (Excel-calculated) = independent Python ratios (Infosys_Ratios.csv).
 4. Cross_Checks.csv all PASS and the workbook's overall check = PASS.
"""
import csv
import datetime as dt
import os
import re

from openpyxl import load_workbook
from pypdf import PdfReader

BASE = os.path.abspath(os.path.join(os.path.dirname(__file__), ".."))
ROOT = os.path.abspath(os.path.join(BASE, ".."))
FYS = ["FY2024", "FY2025", "FY2026"]
reg = list(csv.DictReader(open(os.path.join(BASE, "Source_Register.csv"), encoding="utf-8")))
files = {"AR2025-26": "AR_29313_INFY_2025_2026_U_8985411_30052026200413.pdf", "AR2024-25": "AR_26481_INFY_2024_2025_A_02062025153945.pdf"}
pdfs = {k: PdfReader(os.path.join(BASE, "source_reports", f)) for k, f in files.items()}
results = []


def add(area, name, exp, act, ok):
    results.append((area, name, exp, act, ok))


def indian(n):
    s = str(int(abs(n)))
    if len(s) <= 3:
        return s
    head, tail = s[:-3], s[-3:]
    parts = []
    while len(head) > 2:
        parts.insert(0, head[-2:]); head = head[:-2]
    return ",".join(([head] if head else []) + parts + [tail])


# 1. page citation
cache = {}
for r in reg:
    key = (r["Report"], int(r["PDF_Page"]))
    if key not in cache:
        cache[key] = re.sub(r"\s+", "", pdfs[key[0]].pages[key[1] - 1].extract_text())
    v = float(r["Value"])
    if v == 0:
        forms = ["–"]
    elif v != int(v):
        forms = [f"{abs(v):.2f}"]
    else:
        forms = [indian(v), f"{int(abs(v)):,}"]
    forms = [f"({f})" if v < 0 else f for f in forms]
    found = any(f in cache[key] for f in forms)
    add("1 Page citation", f"{r['Metric']} {r['Fiscal_Year']} ({r['Report']} p{r['PDF_Page']})", forms[0], "found" if found else "NOT FOUND", found)

# 2 & 3. workbook values (cached values stored from Excel's own calculation)
wb = load_workbook(os.path.join(BASE, "Infosys_Analysis.xlsx"), data_only=True)
d = wb["Data"]
prim = {(r["Metric"], r["Fiscal_Year"]): float(r["Value"]) for r in reg if r["Used_As_Primary"] == "yes"}
for row in range(4, d.max_row + 1):
    m = d.cell(row, 1).value
    if not m or m.startswith("Profit before exceptional item and tax ("):
        continue
    for j, fy in enumerate(FYS, 2):
        x = d.cell(row, j).value
        e = prim.get((m, fy), "n.a.")
        ok = (x == e) if e == "n.a." else (isinstance(x, (int, float)) and abs(x - e) < 0.005)
        add("2 Data sheet (Excel) = register", f"{m} {fy}", e, x, ok)
rs = wb["Ratios"]
py = {r["Ratio"]: r for r in csv.DictReader(open(os.path.join(BASE, "Infosys_Ratios.csv"), encoding="utf-8"))}
for row in range(4, rs.max_row + 1):
    name = rs.cell(row, 1).value
    if not name:
        continue
    for j, fy in enumerate(FYS, 3):
        x, e = rs.cell(row, j).value, py[name][fy]
        ok = (x == e) if e == "n.a." else (isinstance(x, (int, float)) and abs(x - float(e)) < 1e-6 * max(1, abs(float(e))))
        add("3 Ratios: Excel = Python", f"{name} {fy}", e, x, ok)

# 4. cross-checks
cc = list(csv.DictReader(open(os.path.join(BASE, "Cross_Checks.csv"), encoding="utf-8")))
add("4 Cross-checks", f"Cross_Checks.csv: {len(cc)} checks all PASS", "0 FAIL", f"{sum(c['Result'] != 'PASS' for c in cc)} FAIL", all(c["Result"] == "PASS" for c in cc))
ch = wb["Checks"]
overall = next(ch.cell(r, 6).value for r in range(1, ch.max_row + 1) if ch.cell(r, 1).value == "Overall")
add("4 Cross-checks", "Workbook Checks!Overall (Excel-calculated)", "PASS", overall, overall == "PASS")

passed = sum(r[4] for r in results)
L = ["# Infosys Analysis — Test Report", "", f"Run: {dt.datetime.now():%d-%b-%Y %H:%M}", "",
     f"## Result: {'PASS' if passed == len(results) else 'FAIL'} — {passed} passed, {len(results) - passed} failed, {len(results)} checks", "",
     "| Area | Checks | Passed |", "|---|---:|---:|"]
areas = []
for r in results:
    if r[0] not in areas:
        areas.append(r[0])
for a in areas:
    rr = [r for r in results if r[0] == a]
    L.append(f"| {a} | {len(rr)} | {sum(r[4] for r in rr)} |")
L += ["", "Area 1 searches each value, as printed, in the raw text of the cited PDF page. This is independent of the label-based parser and proves the page citation. "
      "Areas 2–3 use the values Microsoft Excel calculated from the workbook formulas.", "",
      "This clears the Excel `Test_Log` item **\"Infosys source check\"** (see `08_Testing/Test_Summary.md`).", "",
      "## Details", "", "| # | Area | Check | Expected | Actual | Result |", "|---:|---|---|---:|---:|---|"]
for i, (a, n, e, x, ok) in enumerate(results, 1):
    L.append(f"| {i} | {a} | {n} | {e} | {x} | {'PASS' if ok else '**FAIL**'} |")
open(os.path.join(ROOT, "08_Testing", "Infosys_Test_Report.md"), "w", encoding="utf-8").write("\n".join(L) + "\n")
print(f"{passed} passed, {len(results) - passed} failed of {len(results)}")
for r in results:
    if not r[4]:
        print("FAIL", r)
