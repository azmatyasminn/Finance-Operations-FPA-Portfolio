"""
Independent test of the Excel model.

1. Recomputes every key figure directly from the CSVs in plain Python (no Excel logic reused).
2. Reads the values Excel calculated and saved in the workbook (run recalc_with_excel.ps1 first).
3. Compares them row by row / month by month, scans for formula errors and for functions that
   Excel 2013 does not support, and writes 08_Testing/Excel_Model_Test_Report.md.

Requires: openpyxl
"""

import csv
import os
import re
import sys
from collections import Counter, defaultdict
from datetime import date, datetime, timedelta

import openpyxl

ROOT = os.path.abspath(os.path.join(os.path.dirname(__file__), "..", ".."))
SRC = os.path.join(ROOT, "01_Source_Data")
XLSX = os.path.join(ROOT, "02_Excel_Model", "Finance_FPA_Model_FY2025-26.xlsx")
REPORT = os.path.join(ROOT, "08_Testing", "Excel_Model_Test_Report.md")

REPORT_DATE = date(2026, 3, 31)
FY_START = date(2025, 4, 1)
TAX = 0.2517
TOL_DAYS = 5
MONTHS = [date(2025 + (m // 12), m % 12 + 1, 1) for m in range(3, 15)]

results = []  # (area, test, expected, actual, ok)


def check(area, test, expected, actual, tol=0.01):
    if isinstance(expected, (int, float)) and isinstance(actual, (int, float)):
        ok = abs(expected - actual) <= tol
    else:
        ok = expected == actual
    results.append((area, test, expected, actual, ok))
    return ok


def load(n):
    with open(os.path.join(SRC, n + ".csv"), encoding="utf-8") as f:
        return list(csv.DictReader(f))


D = lambda s: date.fromisoformat(s)
F = float
mkey = lambda d: date(d.year, d.month, 1)

# ----------------------------------------------------------------------------- independent calculations
cust = {r["CustomerID"]: r for r in load("Customer_Master")}
sales = load("Sales_Invoices")
receipts = load("Customer_Receipts")
bills = load("Vendor_Invoices")
payments = load("Vendor_Payments")
expenses = load("Expenses")
bank = load("Bank_Statement")
cashbook = load("Cashbook")
budget = load("Monthly_Budget")
opening = {r["Account"]: F(r["OpeningAmount"]) for r in load("Opening_Balances")}
OPEN_CASH, OPEN_BANK = opening["Cash at Bank - Cashbook"], opening["Cash at Bank - Bank Statement"]


def bucket(days, out):
    if out <= 0:
        return "Settled"
    if days == 0:
        return "Not due"
    return "1-30" if days <= 30 else "31-60" if days <= 60 else "61-90" if days <= 90 else "90+"


seen = set()
inv_calc = []
recv = defaultdict(float)
for r in receipts:
    recv[r["InvoiceID"]] += F(r["Amount"])
for s in sales:
    include = s["InvoiceID"] not in seen
    seen.add(s["InvoiceID"])
    out = round(F(s["Total"]) - recv[s["InvoiceID"]], 2) if include else 0.0
    days = max(0, (REPORT_DATE - D(s["DueDate"])).days) if out > 0 else 0
    inv_calc.append(dict(id=s["InvoiceID"], include=int(include), out=out, days=days, bucket=bucket(days, out),
                         cust=s["CustomerID"], net=F(s["NetAmount"]), tax=F(s["Tax"]), total=F(s["Total"]),
                         month=mkey(D(s["InvoiceDate"])), due=D(s["DueDate"])))
paid = defaultdict(float)
for p in payments:
    paid[p["BillID"]] += F(p["Amount"])
bill_calc = []
for b in bills:
    out = round(F(b["Total"]) - paid[b["BillID"]], 2)
    days = max(0, (REPORT_DATE - D(b["DueDate"])).days) if out > 0 else 0
    bill_calc.append(dict(id=b["BillID"], out=out, days=days, bucket=bucket(days, out), vend=b["VendorID"],
                          net=F(b["NetAmount"]), tax=F(b["Tax"]), cat=b["Category"], dept=b["DepartmentID"],
                          month=mkey(D(b["BillDate"])), due=D(b["DueDate"])))

# P&L by month
rev = defaultdict(float); cogs = defaultdict(float); opex = defaultdict(float); fin = defaultdict(float)
for i in inv_calc:
    if i["include"]:
        rev[i["month"]] += i["net"]
for b in bill_calc:
    (cogs if b["cat"] == "Inventory Purchase" else opex)[b["month"]] += b["net"]
for e in expenses:
    m = mkey(D(e["Date"]))
    (fin if e["Category"] == "Finance Cost - Loan Interest" else opex)[m] += F(e["Amount"])

# Bank matching
bank_by_ref = defaultdict(list)
for b in bank:
    bank_by_ref[b["Reference"]].append(b)
book_by_ref = defaultdict(list)
for c in cashbook:
    book_by_ref[c["Reference"]].append(c)
cb_status = []
for c in cashbook:
    net = F(c["Debit"]) - F(c["Credit"])
    bl = bank_by_ref.get(c["Reference"], [])
    if not bl:
        st = "Unmatched - investigate" if (REPORT_DATE - D(c["Date"])).days > TOL_DAYS else (
            "Deposit in transit" if net > 0 else "Outstanding cheque")
    else:
        bnet = sum(F(x["Credit"]) - F(x["Debit"]) for x in bl)
        lag = (D(bl[0]["Date"]) - D(c["Date"])).days
        st = ("Amount mismatch" if round(net - bnet, 2) != 0 else "Date outside tolerance" if lag > TOL_DAYS
              else "Matched - timing difference" if lag > 0 else "Matched")
    cb_status.append(st)
bk_status = []
for b in bank:
    cl = book_by_ref.get(b["Reference"], [])
    if not cl:
        st = ("Bank charges not in books" if "SERVICE CHARGES" in b["Description"].upper()
              else "Direct debit not in books" if F(b["Debit"]) > 0 else "Direct credit not in books")
    else:
        bnet = F(b["Credit"]) - F(b["Debit"])
        cnet = sum(F(x["Debit"]) - F(x["Credit"]) for x in cl)
        st = "Amount mismatch" if round(bnet - cnet, 2) != 0 else "Matched"
    bk_status.append(st)
cb_close = OPEN_CASH + sum(F(c["Debit"]) - F(c["Credit"]) for c in cashbook)
bk_close = OPEN_BANK + sum(F(b["Credit"]) - F(b["Debit"]) for b in bank)
dit = sum(F(c["Debit"]) for c, s in zip(cashbook, cb_status) if s == "Deposit in transit")
oc = sum(F(c["Credit"]) for c, s in zip(cashbook, cb_status) if s == "Outstanding cheque")
bank_only_dr = sum(F(b["Debit"]) for b, s in zip(bank, bk_status) if s in ("Bank charges not in books", "Direct debit not in books"))
bank_only_cr = sum(F(b["Credit"]) for b, s in zip(bank, bk_status) if s == "Direct credit not in books")
corr = 0.0
for c, s in zip(cashbook, cb_status):
    if s == "Amount mismatch":
        bnet = sum(F(x["Credit"]) - F(x["Debit"]) for x in bank_by_ref[c["Reference"]])
        corr -= round((F(c["Debit"]) - F(c["Credit"])) - bnet, 2)
adj_bank = bk_close + dit - oc
adj_book = cb_close - bank_only_dr + bank_only_cr + corr

# Cash flow by month
cf_in = defaultdict(float); cf_out = defaultdict(float)
for c in cashbook:
    m = mkey(D(c["Date"]))
    cf_in[m] += F(c["Debit"]); cf_out[m] += F(c["Credit"])
closing = {}
bal = OPEN_CASH
for m in MONTHS:
    bal += cf_in[m] - cf_out[m]
    closing[m] = bal

# Budget vs actual
act_exp = defaultdict(float)
for e in expenses:
    act_exp[(mkey(D(e["Date"])), e["DepartmentID"])] += F(e["Amount"])
for b in bill_calc:
    act_exp[(b["month"], b["dept"])] += b["net"]

# Forecast (April 2026)
fc_start, fc_end = date(2026, 4, 1), date(2026, 4, 30)
ar_due_in = sum(i["out"] for i in inv_calc if fc_start <= i["due"] <= fc_end)
ar_b = defaultdict(float)
for i in inv_calc:
    ar_b[i["bucket"]] += i["out"]
ap_due_in = sum(b["out"] for b in bill_calc if fc_start <= b["due"] <= fc_end)
ap_over = sum(b["out"] for b in bill_calc if b["days"] > 0)
rec_cats = ["Salaries & Wages", "Rent", "Utilities", "Software Subscriptions", "Digital Advertising",
            "Finance Cost - Loan Interest", "Bank Charges"]
recurring = sum(F(e["Total"]) for e in expenses if e["Category"] in rec_cats and date(2026, 1, 1) <= D(e["Date"]) <= REPORT_DATE) / 3
gst_pay = max(0.0, sum(i["tax"] for i in inv_calc if i["include"]) - sum(b["tax"] for b in bill_calc)
              - sum(F(e["Tax"]) for e in expenses) - sum(F(c["Credit"]) for c in cashbook if c["TxnType"] == "GST Payment"))
inflow_fc = 0.9 * ar_due_in + 0.7 * ar_b["1-30"] + 0.5 * ar_b["31-60"] + 0.3 * ar_b["61-90"]
outflow_fc = ap_due_in + 0.8 * ap_over + recurring + gst_pay + 300000 + (cb_close - adj_book)
fc_closing = cb_close + inflow_fc - outflow_fc

# ----------------------------------------------------------------------------- read Excel results
if not os.path.exists(XLSX):
    sys.exit("Workbook not found: " + XLSX)
wbv = openpyxl.load_workbook(XLSX, data_only=True)
wbf = openpyxl.load_workbook(XLSX, data_only=False)
if wbv["Summary"]["B6"].value is None:
    sys.exit("Workbook has no calculated values. Run recalc_with_excel.ps1 (or open and save in Excel) first.")


def table_rows(sheet):
    ws = wbv[sheet]
    rows = list(ws.iter_rows(values_only=True))
    hdrs = rows[0]
    return [dict(zip(hdrs, r)) for r in rows[1:] if r[0] is not None]


def num(v):
    return 0.0 if v in (None, "", "-") else float(v)


def todate(v):
    return v.date() if isinstance(v, datetime) else v


# Row-level: invoices
xs = table_rows("Sales_Invoices")
check("AR", "Invoice rows in workbook", len(inv_calc), len(xs))
bad = [x["InvoiceID"] for x, i in zip(xs, inv_calc)
       if not (x["Include"] == i["include"] and abs(num(x["Outstanding"]) - i["out"]) < 0.01
               and num(x["OverdueDays"]) == i["days"] and x["AgeingBucket"] == i["bucket"])]
check("AR", "Every invoice: Include, Outstanding, OverdueDays, AgeingBucket", 0, len(bad))
xb = table_rows("Vendor_Invoices")
bad = [x["BillID"] for x, b in zip(xb, bill_calc)
       if not (abs(num(x["Outstanding"]) - b["out"]) < 0.01 and num(x["OverdueDays"]) == b["days"] and x["AgeingBucket"] == b["bucket"])]
check("AP", "Every bill: Outstanding, OverdueDays, AgeingBucket", 0, len(bad))
for bk in ["Not due", "1-30", "31-60", "61-90", "90+"]:
    row = 13 + ["Not due", "1-30", "31-60", "61-90", "90+"].index(bk)
    check("AR", f"AR ageing bucket {bk}", round(ar_b[bk], 2), num(wbv["AR_Summary"][f"B{row}"].value))
    check("AP", f"AP ageing bucket {bk}",
          round(sum(b["out"] for b in bill_calc if b["bucket"] == bk), 2), num(wbv["AP_Summary"][f"B{row}"].value))

# Party-level AR/AP
for sheet, calc, key, n in (("AR_Summary", inv_calc, "cust", 18), ("AP_Summary", bill_calc, "vend", 15)):
    ws = wbv[sheet]
    bad = 0
    for r in range(23, 23 + n):
        pid = ws[f"B{r}"].value
        if abs(num(ws[f"G{r}"].value) - sum(x["out"] for x in calc if x[key] == pid)) > 0.01:
            bad += 1
    check(sheet[:2], f"{sheet}: outstanding per party ({n} parties)", 0, bad)
    bad = sum(num(ws[f"N{r}"].value) != max([x["days"] for x in calc if x[key] == ws[f"B{r}"].value] or [0])
              for r in range(23, 23 + n))
    check(sheet[:2], f"{sheet}: max days overdue per party", 0, bad)
    over = sorted(((sum(x["out"] for x in calc if x[key] == ws[f"B{r}"].value and x["days"] > 0), ws[f"C{r}"].value)
                   for r in range(23, 23 + n)), reverse=True)
    check(sheet[:2], f"{sheet}: top overdue party", over[0][1], ws["H6"].value)

# Bank reconciliation
xc = table_rows("Cashbook")
check("Bank rec", "Every cashbook row: MatchStatus", 0, sum(x["MatchStatus"] != s for x, s in zip(xc, cb_status)))
xbk = table_rows("Bank_Statement")
check("Bank rec", "Every bank row: MatchStatus", 0, sum(x["MatchStatus"] != s for x, s in zip(xbk, bk_status)))
br = wbv["Bank_Reconciliation"]
check("Bank rec", "Balance per bank statement", round(bk_close, 2), num(br["B5"].value))
check("Bank rec", "Deposits in transit", round(dit, 2), num(br["B6"].value))
check("Bank rec", "Outstanding cheques", round(-oc, 2), num(br["B7"].value))
check("Bank rec", "Balance per cashbook", round(cb_close, 2), num(br["B10"].value))
check("Bank rec", "Adjusted bank balance", round(adj_bank, 2), num(br["B8"].value))
check("Bank rec", "Adjusted cashbook balance", round(adj_book, 2), num(br["B15"].value))
check("Bank rec", "Status", "RECONCILED", br["B18"].value)
check("Bank rec", "Exceptions listed", sum(s not in ("Matched", "Matched - timing difference") for s in cb_status)
      + sum(s not in ("Matched", "Amount mismatch") for s in bk_status), num(br["K22"].value))

# P&L monthly
pl = wbv["PnL"]
labels = {pl[f"A{r}"].value: r for r in range(5, 60) if pl[f"A{r}"].value}
cols = [chr(ord("C") + i) for i in range(12)]
for name_, src in (("Revenue", rev), ("Cost of goods sold (COGS)", cogs), ("Total operating expenses", opex), ("Finance costs", fin)):
    bad = sum(abs(num(pl[f"{c}{labels[name_]}"].value) - src[m]) > 0.01 for c, m in zip(cols, MONTHS))
    check("P&L", f"{name_}: all 12 months", 0, bad)
pbt_fy = sum(rev.values()) - sum(cogs.values()) - sum(opex.values()) - sum(fin.values())
check("P&L", "FY revenue", round(sum(rev.values()), 2), num(pl[f"O{labels['Revenue']}"].value))
check("P&L", "FY gross profit", round(sum(rev.values()) - sum(cogs.values()), 2), num(pl[f"O{labels['Gross profit']}"].value))
check("P&L", "FY profit before tax", round(pbt_fy, 2), num(pl[f"O{labels['Profit before tax (PBT)']}"].value))
check("P&L", "FY net profit", round(pbt_fy * (1 - TAX), 2), num(pl[f"O{labels['Net profit (PAT)']}"].value))

# Budget vs actual (row level)
xm = table_rows("Monthly_Budget")
bad = 0
for x in xm:
    m, d = todate(x["Month"]), x["DepartmentID"]
    a = act_exp[(m, d)]
    bud = num(x["ExpenseBudget"])
    exp_pct = "n.a." if bud == 0 else (a - bud) / bud
    ok = abs(num(x["ActualExpense"]) - a) < 0.01 and (
        x["ExpVarPct"] == exp_pct if exp_pct == "n.a." else abs(num(x["ExpVarPct"]) - exp_pct) < 1e-9)
    if d == "D01":
        ok = ok and abs(num(x["ActualRevenue"]) - rev[m]) < 0.01
    bad += not ok
check("Budget", "Every budget row: actuals and variance %", 0, bad)
check("Budget", "Zero-budget rows show 'n.a.'", 12, sum(x["ExpVarPct"] == "n.a." for x in xm if x["DepartmentID"] == "D06"))

# Cash flow monthly
cf = wbv["Cash_Flow"]
bad = sum(abs(num(cf[f"{c}17"].value) - closing[m]) > 0.01 for c, m in zip(cols, MONTHS))
check("Cash flow", "Closing cash: all 12 months", 0, bad)
check("Cash flow", "FY inflows", round(sum(cf_in.values()), 2), num(cf["O9"].value))
check("Cash flow", "FY outflows", round(sum(cf_out.values()), 2), num(cf["O15"].value))

# Forecast
fcw = wbv["Cash_Forecast"]
fc_val = next(num(fcw[f"D{r}"].value) for r in range(6, 60) if fcw[f"A{r}"].value == "Forecast closing cash (book)")
check("Forecast", "Forecast closing cash", round(fc_closing, 2), fc_val)
check("Forecast", "GST payable for March", 166807.44, round(gst_pay, 2))

# In-workbook status cells
for sheet, col in (("Data_Checks", "F"), ("Test_Log", "F")):
    ws = wbv[sheet]
    vals = [ws[f"{col}{r}"].value for r in range(5, ws.max_row + 1) if ws[f"{col}{r}"].value]
    c = Counter(vals)
    check("In-workbook", f"{sheet}: no FAIL", 0, c.get("FAIL", 0))
    results.append(("In-workbook", f"{sheet}: status counts", "-", dict(c), True))

# Errors and Excel 2013 compatibility
err_cells = []
for ws in wbv.worksheets:
    for row in ws.iter_rows():
        for c in row:
            if isinstance(c.value, str) and c.value.startswith("#") and c.value.rstrip("!?0/").upper() in ("#N/A", "#VALUE", "#REF", "#DIV", "#NAME", "#NUM", "#NULL"):
                err_cells.append(f"{ws.title}!{c.coordinate}")
check("Integrity", "Cells showing an Excel error", 0, len(err_cells))
BANNED = re.compile(r"\b(XLOOKUP|XMATCH|FILTER|UNIQUE|SORT|SORTBY|SEQUENCE|IFS|MAXIFS|MINIFS|TEXTJOIN|CONCAT|SWITCH|LET|LAMBDA)\s*\(", re.I)
n_formulas = 0
banned_hits = []
for ws in wbf.worksheets:
    for row in ws.iter_rows():
        for c in row:
            if isinstance(c.value, str) and c.value.startswith("="):
                n_formulas += 1
                if BANNED.search(c.value):
                    banned_hits.append(f"{ws.title}!{c.coordinate}")
check("Integrity", "Functions not available in Excel 2013", 0, len(banned_hits))
results.append(("Integrity", "Formula cells in workbook", "-", n_formulas, True))

# Source files untouched
for n in ["Sales_Invoices", "Customer_Receipts", "Vendor_Invoices", "Vendor_Payments", "Expenses", "Bank_Statement", "Cashbook", "Monthly_Budget"]:
    same = open(os.path.join(SRC, n + ".csv"), "rb").read() == open(os.path.join(SRC, "_Original_Backup", n + ".csv"), "rb").read()
    check("Integrity", f"{n}.csv identical to original backup", True, same)

# ----------------------------------------------------------------------------- report
fails = [r for r in results if not r[4]]
fmt = lambda v: f"{v:,.2f}" if isinstance(v, float) else str(v)
lines = [
    "# Excel Model — Independent Test Report",
    "",
    f"- Workbook: `02_Excel_Model/Finance_FPA_Model_FY2025-26.xlsx` (values calculated by Microsoft Excel 2013)",
    f"- Method: every figure recomputed from the source CSVs in plain Python and compared with Excel's saved results.",
    f"- Run date: {date.today().isoformat()}",
    f"- **Result: {len(results) - len(fails)} passed, {len(fails)} failed**",
    "",
    "| Area | Test | Expected | Excel | Result |",
    "|---|---|---:|---:|:---:|",
]
for area, test, exp, act, ok in results:
    lines.append(f"| {area} | {test} | {fmt(exp)} | {fmt(act)} | {'PASS' if ok else '**FAIL**'} |")
lines += ["", "Pending (later modules): Excel vs Power BI totals (Day 2), Infosys source check (Day 2)."]
os.makedirs(os.path.dirname(REPORT), exist_ok=True)
with open(REPORT, "w", encoding="utf-8") as f:
    f.write("\n".join(lines) + "\n")

for area, test, exp, act, ok in results:
    print(f"{'PASS' if ok else 'FAIL'}  [{area}] {test}: expected {fmt(exp)} | excel {fmt(act)}")
print(f"\n{len(results) - len(fails)} passed, {len(fails)} failed. Report: {REPORT}")
if err_cells:
    print("Error cells:", err_cells[:20])
if banned_hits:
    print("Banned functions:", banned_hits[:20])
sys.exit(1 if fails else 0)
