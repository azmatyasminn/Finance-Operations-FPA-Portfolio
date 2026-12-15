"""
Validates the Power BI semantic model against (a) the Excel model's calculated values and (b) the source CSVs.

Input : 08_Testing/PowerBI_DAX_Output.txt  (results of validation_queries.dax, produced by run_validation.sh)
Output: 08_Testing/PowerBI_Test_Report.md

The Excel workbook is opened read-only (data_only) and is never changed.
"""
import csv
import datetime as dt
import os
import sys

from openpyxl import load_workbook

ROOT = os.path.abspath(os.path.join(os.path.dirname(__file__), "..", ".."))
DAX_OUT = os.path.join(ROOT, "08_Testing", "PowerBI_DAX_Output.txt")
XLSX = os.path.join(ROOT, "02_Excel_Model", "Finance_FPA_Model_FY2025-26.xlsx")
REPORT = os.path.join(ROOT, "08_Testing", "PowerBI_Test_Report.md")
SRC = os.path.join(ROOT, "01_Source_Data")
TOL = 0.01


# ------------------------------------------------------------------ parse DAX output
def parse(path):
    blocks, cur = {}, None
    with open(path, encoding="utf-8-sig") as f:
        for line in f:
            line = line.rstrip("\r\n")
            if line.startswith("### "):
                cur = line[4:].strip(); blocks[cur] = []
            elif cur is not None and line:
                if line.startswith("QUERY ERROR"):
                    raise SystemExit(f"DAX error in block '{cur}': {line}")
                blocks[cur].append(line.split("\t"))
    out = {}
    for k, rows in blocks.items():
        hdr = [h.split("[")[-1].rstrip("]") if "[" in h else h for h in rows[0]]
        out[k] = [dict(zip(hdr, r)) for r in rows[1:]]
    return out


def num(v):
    if v in ("", None):
        return None
    try:
        return float(v)
    except (TypeError, ValueError):
        return v


dax = parse(DAX_OUT)
wb = load_workbook(XLSX, data_only=True)
results = []  # (area, check, excel/expected, powerbi, pass)


def check(area, name, expected, actual, tol=TOL):
    e, a = num(expected), num(actual)
    if isinstance(e, float) or isinstance(a, float):
        ok = e is not None and a is not None and isinstance(e, float) and isinstance(a, float) and abs(e - a) <= tol
    else:
        ok = (e or "") == (a or "")
    results.append((area, name, expected, actual, ok))


def x(sheet, cell):
    return wb[sheet][cell].value


k = dax["KPIs"][0]

# ------------------------------------------------------------------ 1. headline KPIs vs Excel
for name, sheet, cell, key in [
    ("Revenue", "PnL", "O5", "Revenue"), ("COGS", "PnL", "O6", "COGS"), ("Gross profit", "PnL", "O7", "GrossProfit"),
    ("Operating expenses", "PnL", "O25", "Opex"), ("Operating profit", "PnL", "O27", "OpProfit"),
    ("Finance cost", "PnL", "O29", "FinanceCost"), ("Profit before tax", "PnL", "O30", "PBT"), ("Tax provision", "PnL", "O31", "Tax"),
    ("Net profit", "PnL", "O32", "NetProfit"),
    ("AR total billed", "AR_Summary", "B5", "ARBilled"), ("AR total received", "AR_Summary", "B6", "ARReceived"),
    ("AR outstanding", "AR_Summary", "B7", "AR"), ("AR overdue", "AR_Summary", "B8", "AROverdue"),
    ("AP total billed", "AP_Summary", "B5", "APBilled"), ("AP total paid", "AP_Summary", "B6", "APPaid"),
    ("AP outstanding", "AP_Summary", "B7", "AP"), ("AP overdue", "AP_Summary", "B8", "APOverdue"),
    ("Cash inflows (FY)", "Cash_Flow", "O9", "Inflows"), ("Cash outflows (FY)", "Cash_Flow", "O15", "Outflows"),
    ("Closing cash (book)", "Cash_Flow", "O17", "ClosingCash"), ("Bank closing balance", "Cash_Flow", "O21", "BankClosing"),
    ("Revenue budget (FY)", "Budget_vs_Actual", "B18", "RevBudget"),
]:
    check("1 KPIs", name, x(sheet, cell), k[key])
check("1 KPIs", "Revenue variance %", x("Budget_vs_Actual", "E18"), k["RevVarPct"], 1e-9)
check("1 KPIs", "Expense variance %", x("Budget_vs_Actual", "F29"), k["ExpVarPct"], 1e-9)

# ------------------------------------------------------------------ 2. bank reconciliation
br = "Bank_Reconciliation"
for name, cell, key, sign in [("Balance as per bank", "B5", "RecBank", 1), ("Deposits in transit", "B6", "RecDIT", 1),
                              ("Outstanding cheques", "B7", "RecOC", -1), ("Adjusted bank balance", "B8", "RecAdjBank", 1),
                              ("Balance as per cashbook", "B10", "RecBook", 1), ("Adjusted cashbook balance", "B15", "RecAdjBook", 1),
                              ("Difference", "B17", "RecDiff", 1)]:
    check("2 Bank rec", name, x(br, cell) * sign, k[key])
check("2 Bank rec", "Bank items not in books (charges + direct debits + credits)", x(br, "B11") + x(br, "B12") + x(br, "B13"), k["RecBankOnly"])
check("2 Bank rec", "Cashbook error correction", x(br, "B14"), k["RecCorrection"])
check("2 Bank rec", "Status", x(br, "B18"), k["RecStatus"])
xl_items = {}
for r in range(24, 39):
    ref = x(br, f"D{r}")
    if ref:
        xl_items[ref] = (round(x(br, f"F{r}"), 2), x(br, f"G{r}"))
pb_items = {d["Reference"]: (round(float(d["Amount"]), 2), d["Status"]) for d in dax["Reconciling items"]}
check("2 Bank rec", "Number of reconciling items", len(xl_items), k["RecExceptions"], 0)
for ref in sorted(set(xl_items) | set(pb_items)):
    e, a = xl_items.get(ref), pb_items.get(ref)
    check("2 Bank rec", f"Item {ref} (amount / status)", f"{e[0]:.2f} / {e[1]}" if e else "missing", f"{a[0]:.2f} / {a[1]}" if a else "missing")

# ------------------------------------------------------------------ 3. forecast
cf = "Cash_Forecast"
check("3 Forecast", "Expected inflows", x(cf, "D14"), k["FcInflows"])
check("3 Forecast", "Expected outflows", x(cf, "D29"), k["FcOutflows"])
check("3 Forecast", "GST payable", x(cf, "D26"), k["FcGST"])
check("3 Forecast", "Forecast closing cash (Apr-2026)", x(cf, "D32"), k["FcClosing"])

# ------------------------------------------------------------------ 4. monthly series
months = {int(r["MonthKey"]): r for r in dax["Monthly"]}
for i, col in enumerate("CDEFGHIJKLMN"):
    m = x("PnL", f"{col}4"); key = m.year * 100 + m.month; r = months.get(key, {})
    lab = m.strftime("%b-%y")
    for name, sheet, row, f in [("Revenue", "PnL", 5, "Revenue"), ("COGS", "PnL", 6, "COGS"), ("Opex", "PnL", 25, "Opex"),
                                ("Finance cost", "PnL", 29, "FinanceCost"), ("PBT", "PnL", 30, "PBT"), ("Net profit", "PnL", 32, "NetProfit"),
                                ("Inflows", "Cash_Flow", 9, "Inflows"), ("Outflows", "Cash_Flow", 15, "Outflows"),
                                ("Opening cash", "Cash_Flow", 5, "OpeningCash"), ("Closing cash", "Cash_Flow", 17, "ClosingCash"),
                                ("Bank closing", "Cash_Flow", 21, "BankClosing")]:
        check("4 Monthly", f"{lab} {name}", x(sheet, f"{col}{row}") or 0.0, r.get(f) or "0")
    check("4 Monthly", f"{lab} Revenue budget", x("Budget_vs_Actual", f"B{6 + i}"), r.get("RevBudget"))

# ------------------------------------------------------------------ 5. ageing
for area, sheet, blk in [("5 AR ageing", "AR_Summary", "AR ageing"), ("5 AP ageing", "AP_Summary", "AP ageing")]:
    pb = {d["AgeingBucket"]: d for d in dax[blk]}
    for r in range(13, 18):
        b = x(sheet, f"A{r}")
        check(area, f"{b} amount", x(sheet, f"B{r}"), pb.get(b, {}).get("Amount"))
        check(area, f"{b} no. of documents", x(sheet, f"D{r}"), pb.get(b, {}).get("Docs"), 0)

# ------------------------------------------------------------------ 6. party-wise
pb = {d["CustomerID"]: d["Outstanding"] for d in dax["Customer outstanding"]}
for r in range(23, 41):
    check("6 Party-wise", f"Customer {x('AR_Summary', f'B{r}')} outstanding", x("AR_Summary", f"G{r}"), pb.get(x("AR_Summary", f"B{r}")) or "0")
pb = {d["VendorID"]: d["Outstanding"] for d in dax["Vendor outstanding"]}
for r in range(23, 38):
    check("6 Party-wise", f"Vendor {x('AP_Summary', f'B{r}')} outstanding", x("AP_Summary", f"G{r}"), pb.get(x("AP_Summary", f"B{r}")) or "0")

# ------------------------------------------------------------------ 7. budget by department
pb = {d["DepartmentID"]: d for d in dax["Department budget"]}
for r in range(23, 29):
    dep = x("Budget_vs_Actual", f"A{r}")
    d = pb.get(dep, {})
    check("7 Budget", f"{dep} expense budget", x("Budget_vs_Actual", f"C{r}"), d.get("Budget"))
    check("7 Budget", f"{dep} actual expense", x("Budget_vs_Actual", f"D{r}"), d.get("Actual"))
    xv = x("Budget_vs_Actual", f"F{r}")
    if isinstance(xv, (int, float)):
        check("7 Budget", f"{dep} variance %", xv, d.get("VarPct"), 1e-9)
    else:
        check("7 Budget", f"{dep} variance % (zero budget: Excel 'n.a.', Power BI blank)", "blank", "blank" if not d.get("VarPct") else d["VarPct"])
check("7 Budget", "D06 zero-budget status", "Unbudgeted spend", pb.get("D06", {}).get("Status"))

# ------------------------------------------------------------------ 8. P&L lines
pl = {d["Line"]: abs(float(d["Amount"])) for d in dax["PnL lines"]}
for r in list(range(5, 7)) + list(range(11, 25)) + [29]:
    lab = x("PnL", f"A{r}")
    line = {"Cost of goods sold (COGS)": "Inventory Purchase", "Finance costs": "Finance Cost - Loan Interest"}.get(lab, lab)
    check("8 P&L lines", lab, x("PnL", f"O{r}"), pl.get(line))

# ------------------------------------------------------------------ 9. source data (CSV) checks
rc = dax["Row counts"][0]
for tname, v in rc.items():
    with open(os.path.join(SRC, tname + ".csv"), encoding="utf-8-sig") as f:
        rows = list(csv.DictReader(f))
    exp = len({r["InvoiceID"] for r in rows}) if tname == "Sales_Invoices" else len(rows)
    lab = f"{tname} rows loaded" + (" (unique InvoiceIDs; 1 duplicate removed)" if tname == "Sales_Invoices" else "")
    check("9 Source data", lab, exp, v, 0)
check("9 Source data", "Duplicate invoice IDs detected", 1, k["Duplicates"], 0)

# ------------------------------------------------------------------ 10. planted test cases (expected from test design)
pc = {d["Doc"]: d for d in dax["Planted cases"]}
for doc, field, exp, note in [
    ("INV-2526-0063", "Outstanding", 30000, "AR partial receipt: 80,000 billed, 50,000 received"),
    ("INV-2526-0063", "Status", "Partially paid", "AR partial receipt status"),
    ("BILL-2526-0062", "Outstanding", 30000, "AP partial payment: 50,000 billed, 20,000 paid"),
    ("BILL-2526-0062", "OverdueDays", 10, "AP partial payment: days overdue at 31-Mar-2026"),
    ("BILL-2526-0062", "Status", "Partially paid", "AP partial payment status"),
]:
    check("10 Test cases", f"{doc} {field} ({note})", exp, pc.get(doc, {}).get(field), 0.001)
for doc in ("INV-2526-0055", "BILL-2526-0044"):
    check("10 Test cases", f"{doc} (disputed) still outstanding > 0", "yes", "yes" if float(pc.get(doc, {}).get("Outstanding", 0)) > 0 else "no")

# ------------------------------------------------------------------ write report
passed = sum(1 for r in results if r[4]); failed = len(results) - passed


def fmt(v):
    v2 = num(v)
    if isinstance(v2, float):
        return f"{v2:,.6f}".rstrip("0").rstrip(".") if abs(v2) < 1 else f"{v2:,.2f}"
    return str(v)


L = ["# Power BI Dashboard — Validation Report", "",
     f"Run: {dt.datetime.now():%d-%b-%Y %H:%M} | Model: `03_PowerBI/FPA_Dashboard.pbip` | Engine: Power BI Desktop (local Analysis Services)", "",
     "**How it was tested:** the Power BI project was opened in Power BI Desktop and refreshed from the CSVs in `01_Source_Data`. "
     "Then the DAX queries in `03_PowerBI/scripts/validation_queries.dax` were run against the model. Each result was compared with "
     "the value the Excel model calculated (the workbook was opened read-only), with the source CSVs, or with the expected result of a planted test case. "
     f"Tolerance is ₹{TOL} for amounts and 1e-9 for percentages.", "",
     f"## Result: {'PASS' if failed == 0 else 'FAIL'} — {passed} passed, {failed} failed, {len(results)} checks", "",
     "| Area | Checks | Passed | Failed |", "|---|---:|---:|---:|"]
areas = []
for r in results:
    if r[0] not in areas:
        areas.append(r[0])
for a in areas:
    rs = [r for r in results if r[0] == a]
    L.append(f"| {a} | {len(rs)} | {sum(r[4] for r in rs)} | {sum(not r[4] for r in rs)} |")
L += ["", "This report clears the Excel `Test_Log` item **\"Excel vs Power BI totals\"**. The workbook itself was not edited; "
      "its Test_Log row still says PENDING because Excel on this PC cannot save (Office not activated).", "",
      "## Known, intended differences", "",
      "- **Zero budget (D06 Store Expansion):** Excel shows `n.a.`, while Power BI returns BLANK for variance %. Both mean the same thing and both flag \"Unbudgeted spend\".",
      "- **Duplicate invoice INV-2526-0043:** both models count it once. Power BI removes it in Power Query (`Table.Distinct`) and lists it on the Data Quality table.",
      "", "## All checks", "", "| # | Area | Check | Excel / expected | Power BI | Result |", "|---:|---|---|---:|---:|---|"]
for i, (a, n, e, p, ok) in enumerate(results, 1):
    L.append(f"| {i} | {a} | {n} | {fmt(e)} | {fmt(p)} | {'PASS' if ok else '**FAIL**'} |")
with open(REPORT, "w", encoding="utf-8") as f:
    f.write("\n".join(L) + "\n")
print(f"{passed} passed, {failed} failed of {len(results)} -> {REPORT}")
for r in results:
    if not r[4]:
        print("FAIL:", r)
sys.exit(0 if failed == 0 else 1)
