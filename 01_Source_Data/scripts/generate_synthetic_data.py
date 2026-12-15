"""
Synthetic source-data generator for the Finance Operations & FP&A Reporting Prototype.

ALL DATA PRODUCED BY THIS SCRIPT IS SIMULATED. The company, customers, vendors,
transactions and bank records are fictional. No real company, person or bank data
is used. Real Infosys figures live separately in 04_Infosys_Analysis and are never
mixed into these tables.

Run from anywhere:   python3 generate_synthetic_data.py
Output:              CSV files + Data_Dictionary files in the parent folder (01_Source_Data),
                     and an untouched copy in 01_Source_Data/_Original_Backup.
The random seed is fixed, so every run produces identical data.
"""

import csv
import os
import random
import shutil
from collections import defaultdict
from datetime import date, timedelta

SEED = 2526
rng = random.Random(SEED)

OUT_DIR = os.path.abspath(os.path.join(os.path.dirname(__file__), ".."))
BACKUP_DIR = os.path.join(OUT_DIR, "_Original_Backup")

COMPANY = "Nilgiri Lane Retail Pvt. Ltd. (fictional)"
FY_START = date(2025, 4, 1)
FY_END = date(2026, 3, 31)
REPORT_DATE = FY_END
GST_RATE = 0.18
OPENING_CASH = 7_500_000.00

MONTHS = [date(2025 + (m // 12), m % 12 + 1, 1) for m in range(3, 15)]  # Apr-2025 .. Mar-2026


# ----------------------------------------------------------------------------- helpers
def r2(x):
    return round(x + 1e-9, 2)


def month_end(d):
    nxt = date(d.year + (d.month // 12), d.month % 12 + 1, 1)
    return nxt - timedelta(days=1)


def weekday_on_or_after(d):
    while d.weekday() >= 5:
        d += timedelta(days=1)
    return d


def weekday_on_or_before(d):
    while d.weekday() >= 5:
        d -= timedelta(days=1)
    return d


def random_weekday_in_month(m, first_day=1, last_day=None):
    last = month_end(m).day if last_day is None else last_day
    d = date(m.year, m.month, rng.randint(first_day, last))
    d = weekday_on_or_after(d)
    if d > month_end(m):
        d = weekday_on_or_before(month_end(m))
    return d


def split_total(total, rate=GST_RATE):
    """Split a GST-inclusive total into net + tax that add back exactly."""
    net = r2(total / (1 + rate))
    return net, r2(total - net)


def iso(d):
    return d.isoformat()


def write_csv(name, fields, rows):
    path = os.path.join(OUT_DIR, name)
    with open(path, "w", newline="", encoding="utf-8") as f:
        w = csv.DictWriter(f, fieldnames=fields)
        w.writeheader()
        for row in rows:
            w.writerow({k: (iso(v) if isinstance(v, date) else v) for k, v in row.items()})
    return path


# ----------------------------------------------------------------------------- masters
departments = [
    ("D01", "Sales & Marketing"),
    ("D02", "Operations & Warehouse"),
    ("D03", "Technology"),
    ("D04", "Finance & Administration"),
    ("D05", "Human Resources"),
    ("D06", "Store Expansion Project"),
]

# CustomerID, Name, Segment, CreditTerms(days), behaviour
customers = [
    ("CUST-001", "Sundaram Wholesale Traders", "Wholesale", 45, "prompt"),
    ("CUST-002", "Mehta Distribution Co.", "Wholesale", 45, "partial"),
    ("CUST-003", "Kaveri Agencies", "Wholesale", 30, "slow"),
    ("CUST-004", "Rathore Trading House", "Wholesale", 45, "defaulter"),
    ("CUST-005", "Lakshmi Wholesale Mart", "Wholesale", 30, "prompt"),
    ("CUST-006", "Deccan Retail Supply", "Wholesale", 45, "prompt"),
    ("CUST-007", "Nilgiri Lane Franchise - Pune", "Franchise Store", 30, "prompt"),
    ("CUST-008", "Nilgiri Lane Franchise - Indore", "Franchise Store", 30, "prompt"),
    ("CUST-009", "Nilgiri Lane Franchise - Kochi", "Franchise Store", 30, "prompt"),
    ("CUST-010", "Nilgiri Lane Franchise - Jaipur", "Franchise Store", 30, "prompt"),
    ("CUST-011", "Nilgiri Lane Franchise - Lucknow", "Franchise Store", 30, "slow"),
    ("CUST-012", "Tarang Events & Gifting", "Corporate", 30, "slow"),
    ("CUST-013", "Vedanshi Corporate Services", "Corporate", 30, "prompt"),
    ("CUST-014", "Kalpavriksh Hospitality", "Corporate", 45, "prompt"),
    ("CUST-015", "Moksha Wellness Pvt. Ltd.", "Corporate", 30, "prompt"),
    ("CUST-016", "ShopSetu Marketplace", "Marketplace Partner", 15, "prompt"),
    ("CUST-017", "KartKhazana Online", "Marketplace Partner", 15, "prompt"),
    ("CUST-018", "Bazaarwala Digital", "Marketplace Partner", 15, "partial"),
]
cust_by_id = {c[0]: c for c in customers}

# VendorID, Name, Category, PaymentTerms(days), preferred payment mode
vendors = [
    ("VEND-001", "Surat Textile Mills Supply", "Inventory - Apparel", 60, "RTGS"),
    ("VEND-002", "Ludhiana Knitwear Co.", "Inventory - Apparel", 45, "RTGS"),
    ("VEND-003", "Jaipur Handloom House", "Inventory - Home Furnishing", 45, "Cheque"),
    ("VEND-004", "Moradabad Brass & Decor Works", "Inventory - Home Decor", 60, "RTGS"),
    ("VEND-005", "Coimbatore Kitchenware Works", "Inventory - Kitchenware", 45, "RTGS"),
    ("VEND-006", "Delhi Electro Accessories", "Inventory - Electronics Accessories", 30, "NEFT"),
    ("VEND-007", "Agra Footwear Traders", "Inventory - Footwear", 45, "RTGS"),
    ("VEND-008", "SwiftRoute Logistics", "Freight & Logistics", 30, "NEFT"),
    ("VEND-009", "Konkan Cargo Movers", "Freight & Logistics", 30, "Cheque"),
    ("VEND-010", "Last Mile Express Services", "Freight & Logistics", 15, "NEFT"),
    ("VEND-011", "PackRight Corrugators", "Packaging", 30, "Cheque"),
    ("VEND-012", "EcoWrap Packaging", "Packaging", 30, "NEFT"),
    ("VEND-013", "Brandwave Digital Agency", "Marketing Services", 30, "NEFT"),
    ("VEND-014", "Pixel Mantra Creatives", "Marketing Services", 30, "NEFT"),
    ("VEND-015", "CloudNine IT Services", "IT Services", 15, "NEFT"),
]
vend_by_id = {v[0]: v for v in vendors}

# Vendor master category -> bill category, department, P&L line
BILL_MAP = {
    "Inventory": ("Inventory Purchase", "D02", "COGS"),
    "Freight & Logistics": ("Freight & Logistics", "D02", "Operating Expense"),
    "Packaging": ("Packaging", "D02", "Operating Expense"),
    "Marketing Services": ("Marketing Services", "D01", "Operating Expense"),
    "IT Services": ("IT Services", "D03", "Operating Expense"),
}


def bill_map(vendor_category):
    key = "Inventory" if vendor_category.startswith("Inventory") else vendor_category
    return BILL_MAP[key]


# ----------------------------------------------------------------------------- sales invoices
INVOICES_PER_MONTH = [5, 5, 5, 5, 6, 6, 8, 8, 6, 5, 5, 6]          # Apr..Mar (festive peak Oct-Nov)
SEGMENT_RANGE = {                                                   # net amount range (INR)
    "Wholesale": (700_000, 1_800_000),
    "Franchise Store": (400_000, 1_000_000),
    "Corporate": (250_000, 1_100_000),
    "Marketplace Partner": (900_000, 2_200_000),
}
SEASON = [0.95, 0.95, 0.9, 0.95, 1.0, 1.05, 1.25, 1.3, 1.05, 0.95, 0.95, 1.05]

PLANT_AR = dict(cust="CUST-013", inv_date=date(2026, 2, 10), total=80_000.00, receipt=50_000.00,
                receipt_date=date(2026, 3, 5))

raw_invoices = []
for mi, m in enumerate(MONTHS):
    for _ in range(INVOICES_PER_MONTH[mi]):
        c = rng.choice(customers)
        lo, hi = SEGMENT_RANGE[c[2]]
        net = round(rng.uniform(lo, hi) * SEASON[mi], -2)  # whole rupees
        raw_invoices.append(dict(cust=c[0], date=random_weekday_in_month(m), net=float(net)))
raw_invoices.append(dict(cust=PLANT_AR["cust"], date=PLANT_AR["inv_date"], planted=True,
                         net=split_total(PLANT_AR["total"])[0]))
raw_invoices.sort(key=lambda x: (x["date"], x["cust"]))

sales_invoices = []
for i, ri in enumerate(raw_invoices, 1):
    c = cust_by_id[ri["cust"]]
    if ri.get("planted"):
        net, tax = split_total(PLANT_AR["total"])
    else:
        net = ri["net"]
        tax = r2(net * GST_RATE)
    sales_invoices.append(dict(
        InvoiceID=f"INV-2526-{i:04d}", CustomerID=c[0], InvoiceDate=ri["date"],
        DueDate=ri["date"] + timedelta(days=c[3]), NetAmount=f"{net:.2f}", Tax=f"{tax:.2f}",
        Total=f"{r2(net + tax):.2f}", _planted=ri.get("planted", False)))

planted_ar_inv = next(s for s in sales_invoices if s["_planted"])

# ----------------------------------------------------------------------------- customer receipts
RECEIPT_MODES = ["NEFT", "NEFT", "RTGS", "RTGS", "UPI", "Cheque"]
# Planted disputed invoice: first January-2026 invoice to a non-franchise customer is held unpaid
disputed_invoice = next(s for s in sales_invoices if s["InvoiceDate"] >= date(2026, 1, 1) and not s["_planted"]
                        and cust_by_id[s["CustomerID"]][2] != "Franchise Store")
raw_receipts = []
for inv in sales_invoices:
    c = cust_by_id[inv["CustomerID"]]
    total = float(inv["Total"])
    if inv["_planted"]:
        raw_receipts.append(dict(inv=inv, date=PLANT_AR["receipt_date"], amt=PLANT_AR["receipt"], mode="NEFT"))
        continue
    beh = c[4]
    due = inv["DueDate"]
    if beh == "defaulter" and inv["InvoiceDate"] >= date(2025, 10, 1):
        continue                                            # stops paying -> 90+ day bucket
    if inv is disputed_invoice:
        continue                                            # quality dispute: held unpaid -> 31-60 bucket
    if beh == "prompt":
        plan = [(due + timedelta(days=rng.randint(-6, 6)), total)]
    elif beh == "slow":
        plan = [(due + timedelta(days=rng.randint(12, 80)), total)]
    elif beh == "partial":
        first = round(total * rng.choice([0.4, 0.5, 0.6]), -3)
        plan = [(due + timedelta(days=rng.randint(-3, 5)), first),
                (due + timedelta(days=rng.randint(25, 55)), r2(total - first))]
        if inv["InvoiceDate"] >= date(2025, 12, 1):
            plan = plan[:1]                                 # balance on Dec-2025+ invoices not yet received
    else:  # defaulter, earlier invoices paid late
        plan = [(due + timedelta(days=rng.randint(20, 40)), total)]
    mode = "Cheque" if c[2] == "Franchise Store" and rng.random() < 0.5 else rng.choice(RECEIPT_MODES)
    for d, amt in plan:
        d = weekday_on_or_after(d)
        if d <= REPORT_DATE:
            raw_receipts.append(dict(inv=inv, date=d, amt=amt, mode=mode))

# Planted deposits in transit: two cheques deposited on the last two working days of March
dit_targets = [s for s in sales_invoices
               if cust_by_id[s["CustomerID"]][2] == "Franchise Store" and not s["_planted"]
               and date(2026, 1, 15) <= s["InvoiceDate"] <= date(2026, 3, 10)][-2:]
dit_dates = [date(2026, 3, 30), date(2026, 3, 31)]
dit_refs = []
for tgt, d in zip(dit_targets[:2], dit_dates):
    raw_receipts = [r for r in raw_receipts if r["inv"] is not tgt]
    raw_receipts.append(dict(inv=tgt, date=d, amt=float(tgt["Total"]), mode="Cheque", dit=True))

raw_receipts.sort(key=lambda r: (r["date"], r["inv"]["InvoiceID"]))
customer_receipts = []
for i, r in enumerate(raw_receipts, 1):
    rid = f"REC-{i:04d}"
    r["id"] = rid
    if r.get("dit"):
        dit_refs.append(rid)
    customer_receipts.append(dict(ReceiptID=rid, CustomerID=r["inv"]["CustomerID"], InvoiceID=r["inv"]["InvoiceID"],
                                  ReceiptDate=r["date"], Amount=f"{r['amt']:.2f}", Mode=r["mode"]))

# Planted duplicate: one November invoice keyed in twice (exact copy, same InvoiceID)
dup_src = [s for s in sales_invoices if s["InvoiceDate"].month == 11 and not s["_planted"]][2]
dup_index = sales_invoices.index(dup_src)
sales_rows = [dict(s) for s in sales_invoices]
sales_rows.insert(dup_index + 1, dict(dup_src))

# ----------------------------------------------------------------------------- vendor invoices (bills)
unique_net_revenue = sum(float(s["NetAmount"]) for s in sales_invoices)
COGS_RATIO = 0.58
inventory_vendors = [v for v in vendors if v[2].startswith("Inventory")]
INV_BILLS_PER_MONTH = [3, 3, 3, 3, 4, 5, 4, 3, 3, 3, 3, 3]  # stock-up before festive season
raw_bills = []
for mi, m in enumerate(MONTHS):
    for _ in range(INV_BILLS_PER_MONTH[mi]):
        raw_bills.append(dict(vend=rng.choice(inventory_vendors)[0], date=random_weekday_in_month(m),
                              w=rng.uniform(0.7, 1.3)))
target_cogs = unique_net_revenue * COGS_RATIO
wsum = sum(b["w"] for b in raw_bills)
for b in raw_bills:
    b["net"] = float(round(target_cogs * b["w"] / wsum, -2))

SERVICE_BILLS = [  # vendor, months (index), net range
    ("VEND-008", [0, 2, 4, 6, 7, 9, 11], (90_000, 180_000)),
    ("VEND-009", [1, 5, 8], (60_000, 120_000)),
    ("VEND-010", [3, 6, 10], (40_000, 90_000)),
    ("VEND-011", [0, 4, 6, 9], (50_000, 110_000)),
    ("VEND-012", [2, 7], (40_000, 80_000)),
    ("VEND-013", [5, 6], (150_000, 300_000)),
    ("VEND-014", [1, 10], (80_000, 160_000)),
    ("VEND-015", [0, 3, 6, 9], (55_000, 75_000)),
]
for vid, mlist, (lo, hi) in SERVICE_BILLS:
    for mi in mlist:
        raw_bills.append(dict(vend=vid, date=random_weekday_in_month(MONTHS[mi]),
                              net=float(round(rng.uniform(lo, hi), -2))))

PLANT_AP = dict(vend="VEND-012", bill_date=date(2026, 2, 19), total=50_000.00, payment=20_000.00,
                pay_date=date(2026, 3, 10))
raw_bills.append(dict(vend=PLANT_AP["vend"], date=PLANT_AP["bill_date"], planted=True, net=0.0))
raw_bills.sort(key=lambda b: (b["date"], b["vend"]))

vendor_invoices = []
for i, b in enumerate(raw_bills, 1):
    v = vend_by_id[b["vend"]]
    cat, dept, _ = bill_map(v[2])
    if b.get("planted"):
        net, tax = split_total(PLANT_AP["total"])
    else:
        net, tax = b["net"], r2(b["net"] * GST_RATE)
    vendor_invoices.append(dict(
        BillID=f"BILL-2526-{i:04d}", VendorID=v[0], BillDate=b["date"], DueDate=b["date"] + timedelta(days=v[3]),
        DepartmentID=dept, Category=cat, NetAmount=f"{net:.2f}", Tax=f"{tax:.2f}", Total=f"{r2(net + tax):.2f}",
        _planted=b.get("planted", False)))
planted_ap_bill = next(b for b in vendor_invoices if b["_planted"])

# ----------------------------------------------------------------------------- vendor payments
# Planted disputed bill: first logistics bill of November 2025 is held unpaid (drives AP 61-90 / 90+ ageing)
disputed_bill = next(b for b in vendor_invoices
                     if b["Category"] == "Freight & Logistics" and b["BillDate"] >= date(2025, 11, 1))
# Planted short-supply bills: 50% paid, balance withheld pending supplier credit note (AP 61-90 and 31-60)
withheld_bills = []
for lo, hi in [(date(2026, 1, 1), date(2026, 1, 29)), (date(2026, 1, 31), date(2026, 2, 27))]:
    withheld_bills.append(next(b for b in vendor_invoices if b["Category"] == "Inventory Purchase"
                               and vend_by_id[b["VendorID"]][4] != "Cheque" and lo <= b["DueDate"] <= hi))
raw_payments = []
for bill in vendor_invoices:
    v = vend_by_id[bill["VendorID"]]
    total = float(bill["Total"])
    if bill["_planted"]:
        raw_payments.append(dict(bill=bill, date=PLANT_AP["pay_date"], amt=PLANT_AP["payment"], mode="NEFT"))
        continue
    due = bill["DueDate"]
    if bill is disputed_bill:
        continue                                                      # held: quantity dispute with supplier
    if bill in withheld_bills:
        d = weekday_on_or_before(due - timedelta(days=2))
        raw_payments.append(dict(bill=bill, date=d, amt=float(round(total * 0.5, -3)),
                                 mode="RTGS" if total * 0.5 >= 200_000 else "NEFT"))
        continue
    roll = rng.random()
    if roll < 0.12 and bill["Category"] == "Inventory Purchase":       # split into two instalments
        first = round(total * 0.5, -3)
        plan = [(due + timedelta(days=rng.randint(-5, 2)), first),
                (due + timedelta(days=rng.randint(20, 40)), r2(total - first))]
    elif roll < 0.22:                                                 # paid late (cash management)
        plan = [(due + timedelta(days=rng.randint(15, 75)), total)]
    else:
        plan = [(due + timedelta(days=rng.randint(-5, 3)), total)]
    mode = v[4] if v[4] == "Cheque" else ("RTGS" if total >= 200_000 else "NEFT")
    for d, amt in plan:
        d = weekday_on_or_after(d)
        if d <= REPORT_DATE:
            raw_payments.append(dict(bill=bill, date=d, amt=amt, mode=mode))

# Planted outstanding cheques: two cheque payments issued at the very end of March
oc_dates = [date(2026, 3, 27), date(2026, 3, 30)]
cheque_bills = [b for b in vendor_invoices
                if vend_by_id[b["VendorID"]][4] == "Cheque" and b is not disputed_bill
                and date(2025, 12, 1) <= b["BillDate"] <= date(2026, 3, 10)][-2:]
for tgt, d in zip(cheque_bills[:2], oc_dates):
    raw_payments = [p for p in raw_payments if p["bill"] is not tgt]
    raw_payments.append(dict(bill=tgt, date=d, amt=float(tgt["Total"]), mode="Cheque", oc=True))

raw_payments.sort(key=lambda p: (p["date"], p["bill"]["BillID"]))
vendor_payments = []
oc_refs = []
for i, p in enumerate(raw_payments, 1):
    pid = f"PAY-{i:04d}"
    p["id"] = pid
    if p.get("oc"):
        oc_refs.append(pid)
    vendor_payments.append(dict(PaymentID=pid, VendorID=p["bill"]["VendorID"], BillID=p["bill"]["BillID"],
                                PaymentDate=p["date"], Amount=f"{p['amt']:.2f}", Mode=p["mode"]))

# ----------------------------------------------------------------------------- expenses
SALARY = {"D01": 260_000, "D02": 300_000, "D03": 200_000, "D04": 130_000, "D05": 75_000}
raw_exp = []


def add_exp(d, dept, cat, desc, amount, gst):
    amount = float(round(amount, 0))
    raw_exp.append(dict(date=d, dept=dept, cat=cat, desc=desc, amt=amount, tax=r2(amount * gst) if gst else 0.0))


for mi, m in enumerate(MONTHS):
    mname = m.strftime("%b-%Y")
    hike = 1.08 if m >= date(2025, 10, 1) else 1.0          # annual increment from October
    pay_day = weekday_on_or_before(month_end(m))
    for dept, base in SALARY.items():
        add_exp(pay_day, dept, "Salaries & Wages", f"Salary payout {mname}", base * hike * rng.uniform(0.98, 1.02), 0)
    add_exp(weekday_on_or_after(date(m.year, m.month, 5)), "D02", "Rent",
            f"Warehouse & office rent {mname}", 220_000, GST_RATE)
    add_exp(random_weekday_in_month(m, 8, 14), "D02", "Utilities",
            f"Electricity & water {mname}", rng.uniform(52_000, 78_000) * (1.15 if m.month in (4, 5, 6) else 1), GST_RATE)
    add_exp(weekday_on_or_after(date(m.year, m.month, 3)), "D03", "Software Subscriptions",
            f"ERP, e-commerce platform & cloud subscriptions {mname}", rng.uniform(88_000, 98_000), GST_RATE)
    add_exp(weekday_on_or_after(date(m.year, m.month, 7)), "D04", "Finance Cost - Loan Interest",
            f"Interest on working capital loan {mname}", 5_000_000 * 0.105 / 12, 0)
    add_exp(random_weekday_in_month(m, 10, 20), "D01", "Digital Advertising",
            f"Online ads & marketplace promotions {mname}", rng.uniform(160_000, 240_000) * SEASON[mi], GST_RATE)
    if mi in (0, 3, 6, 9):
        add_exp(random_weekday_in_month(m, 15, 25), "D01", "Travel & Conveyance",
                f"Sales team travel Q{mi // 3 + 1}", rng.uniform(70_000, 120_000), 0.05)
    if mi in (1, 6, 11):
        add_exp(random_weekday_in_month(m, 18, 26), "D05", "Recruitment",
                f"Recruitment agency & job portal fees {mname}", rng.uniform(45_000, 90_000), GST_RATE)
    if mi in (5, 11):
        add_exp(random_weekday_in_month(m, 20, 27), "D04", "Professional Fees",
                "Statutory audit & tax advisory fees" if mi == 11 else "Half-year review & GST compliance fees",
                rng.uniform(110_000, 160_000), GST_RATE)
    if mi < 11:  # bank charges booked in the cashbook on the date debited; March left unrecorded (planted)
        add_exp(month_end(m), "D04", "Bank Charges", f"Bank charges {mname}", rng.uniform(800, 2_400), GST_RATE)

# Store Expansion Project (D06): unbudgeted initiative approved in January 2026 (zero-budget test)
for d, desc, amt in [
    (date(2026, 1, 12), "Bengaluru store - site survey & design fees", 180_000),
    (date(2026, 1, 28), "Bengaluru store - lease deposit facilitation charges", 95_000),
    (date(2026, 2, 9), "Bengaluru store - interior fit-out (stage 1)", 420_000),
    (date(2026, 2, 24), "Bengaluru store - signage & fixtures", 160_000),
    (date(2026, 3, 11), "Bengaluru store - interior fit-out (stage 2)", 380_000),
    (date(2026, 3, 23), "Bengaluru store - launch event & local promotion", 140_000),
]:
    add_exp(d, "D06", "Store Expansion", desc, amt, GST_RATE)

raw_exp.sort(key=lambda e: (e["date"], e["dept"], e["cat"]))
expenses = []
for i, e in enumerate(raw_exp, 1):
    e["id"] = f"EXP-{i:04d}"
    expenses.append(dict(ExpenseID=e["id"], Date=e["date"], DepartmentID=e["dept"], Category=e["cat"],
                         Description=e["desc"], Amount=f"{e['amt']:.2f}", Tax=f"{e['tax']:.2f}",
                         Total=f"{r2(e['amt'] + e['tax']):.2f}"))

# ----------------------------------------------------------------------------- GST remittance (cash only)
out_tax = defaultdict(float)
in_tax = defaultdict(float)
for s in sales_invoices:
    out_tax[s["InvoiceDate"].replace(day=1)] += float(s["Tax"])
for b in vendor_invoices:
    in_tax[b["BillDate"].replace(day=1)] += float(b["Tax"])
for e in expenses:
    in_tax[e["Date"].replace(day=1)] += float(e["Tax"])
gst_payments = []
credit = 0.0
for m in MONTHS:
    net_liab = out_tax[m] - in_tax[m] - credit
    if net_liab > 0:
        credit = 0.0
        nm = date(m.year + (m.month // 12), m.month % 12 + 1, 20)
        nm = weekday_on_or_after(nm)
        if nm <= REPORT_DATE:
            gst_payments.append(dict(date=nm, amt=r2(net_liab), ref=f"GSTPMT-{m.strftime('%Y%m')}",
                                     desc=f"GST paid for {m.strftime('%b-%Y')} (GSTR-3B)"))
    else:
        credit = -net_liab
gst_payable_year_end = r2(sum(out_tax.values()) - sum(in_tax.values()) - sum(g["amt"] for g in gst_payments))

# ----------------------------------------------------------------------------- cashbook & bank statement
cash_events = []   # one per real-world bank movement
for r in raw_receipts:
    cname = cust_by_id[r["inv"]["CustomerID"]][1]
    clear = r["date"] + timedelta(days=rng.randint(1, 2)) if r["mode"] == "Cheque" else r["date"]
    if r.get("dit"):
        clear = date(2026, 4, 2)
    cash_events.append(dict(book_date=r["date"], bank_date=weekday_on_or_after(clear), type="Customer Receipt",
                            inflow=r["amt"], ref=r["id"],
                            book_desc=f"Receipt from {cname} against {r['inv']['InvoiceID']}",
                            bank_desc=f"{'CHQ DEP' if r['mode'] == 'Cheque' else r['mode'] + ' CR'}-{cname.upper()}-{r['id']}"))
for p in raw_payments:
    vname = vend_by_id[p["bill"]["VendorID"]][1]
    clear = p["date"] + timedelta(days=rng.randint(1, 3)) if p["mode"] == "Cheque" else p["date"]
    if p.get("oc"):
        clear = date(2026, 4, 6)
    cash_events.append(dict(book_date=p["date"], bank_date=weekday_on_or_after(clear), type="Vendor Payment",
                            outflow=p["amt"], ref=p["id"],
                            book_desc=f"Payment to {vname} against {p['bill']['BillID']}",
                            bank_desc=f"{'CHQ PAID' if p['mode'] == 'Cheque' else p['mode'] + ' DR'}-{vname.upper()}-{p['id']}"))
TRANSPOSE_ID = None
for e in raw_exp:
    total = r2(e["amt"] + e["tax"])
    ev = dict(book_date=e["date"], bank_date=e["date"], type="Expense Payment", outflow=total, ref=e["id"],
              book_desc=f"{e['cat']} - {e['desc']}", bank_desc=f"NEFT DR-{e['cat'].upper()}-{e['id']}")
    if e["cat"] == "Bank Charges":
        ev["bank_desc"] = f"SERVICE CHARGES INCL GST-{e['date'].strftime('%b%Y').upper()}"
    if e["cat"] == "Digital Advertising" and e["date"].month == 3 and e["date"].year == 2026:
        TRANSPOSE_ID = e["id"]
        ev["book_outflow"] = None  # filled below
    cash_events.append(ev)
for g in gst_payments:
    cash_events.append(dict(book_date=g["date"], bank_date=g["date"], type="GST Payment", outflow=g["amt"],
                            ref=g["ref"], book_desc=g["desc"], bank_desc=f"GST CHALLAN PMT-{g['ref']}"))

# Planted transposition error: book amount keyed with two digits swapped
for ev in cash_events:
    if ev["ref"] == TRANSPOSE_ID:
        s = f"{ev['outflow']:.2f}"
        intpart, dec = s.split(".")
        digits = list(intpart)
        for k in range(len(digits) - 4, -1, -1):           # swap thousands/hundreds digits (move left if equal)
            if digits[k] != digits[k + 1]:
                digits[k], digits[k + 1] = digits[k + 1], digits[k]
                break
        ev["book_outflow"] = float("".join(digits) + "." + dec)

# Bank-only items (not in the cashbook at 31-Mar-2026)
march_charges = r2(rng.uniform(900, 2_200) * 1.18)
bank_only = [
    dict(bank_date=date(2026, 3, 16), outflow=38_940.00, ref="NACH-INS-0326",
         bank_desc="NACH DR-SECURESHIELD GENERAL INSURANCE-STOCK POLICY PREMIUM"),
    dict(bank_date=date(2026, 3, 31), outflow=march_charges, ref="SVC-CHG-MAR2026",
         bank_desc="SERVICE CHARGES INCL GST-MAR2026"),
]

cashbook = []
for ev in sorted(cash_events, key=lambda e: (e["book_date"], e["ref"])):
    inflow = ev.get("inflow", 0.0)
    outflow = ev.get("book_outflow") or ev.get("outflow", 0.0)
    cashbook.append(dict(Date=ev["book_date"], Description=ev["book_desc"],
                         Debit=f"{inflow:.2f}" if inflow else "0.00", Credit=f"{outflow:.2f}" if outflow else "0.00",
                         Reference=ev["ref"], TxnType=ev["type"]))
for i, row in enumerate(cashbook, 1):
    row_id = {"BookTxnID": f"CB-{i:05d}"}
    row_id.update(row)
    cashbook[i - 1] = row_id

bank_rows = []
for ev in cash_events:
    if ev["bank_date"] > REPORT_DATE:
        continue
    bank_rows.append(dict(Date=ev["bank_date"], Description=ev["bank_desc"],
                          Debit=f"{ev.get('outflow', 0.0):.2f}", Credit=f"{ev.get('inflow', 0.0):.2f}",
                          Reference=ev["ref"]))
for b in bank_only:
    bank_rows.append(dict(Date=b["bank_date"], Description=b["bank_desc"], Debit=f"{b['outflow']:.2f}",
                          Credit="0.00", Reference=b["ref"]))
bank_rows.sort(key=lambda r: (r["Date"], r["Reference"]))
bank_statement = []
for i, row in enumerate(bank_rows, 1):
    d = {"BankTxnID": f"BNK-{i:05d}"}
    d.update(row)
    bank_statement.append(d)

# ----------------------------------------------------------------------------- monthly budget
actual_rev = defaultdict(float)
for s in sales_invoices:
    actual_rev[s["InvoiceDate"].replace(day=1)] += float(s["NetAmount"])
actual_exp = defaultdict(float)
for b in vendor_invoices:
    actual_exp[(b["BillDate"].replace(day=1), b["DepartmentID"])] += float(b["NetAmount"])
for e in expenses:
    actual_exp[(e["Date"].replace(day=1), e["DepartmentID"])] += float(e["Amount"])

monthly_budget = []
for dept, _ in departments:
    flat = sum(actual_exp[(m, dept)] for m in MONTHS) / 12
    for m in MONTHS:
        if dept == "D06":
            rev_b, exp_b = 0.0, 0.0                                 # unbudgeted project
        else:
            rev_b = float(round(actual_rev[m] * rng.uniform(0.92, 1.12), -3)) if dept == "D01" else 0.0
            basis = actual_exp[(m, dept)] if dept in ("D01", "D02") else flat
            exp_b = float(round(basis * rng.uniform(0.92, 1.08), -3))
        monthly_budget.append(dict(Month=m, DepartmentID=dept, RevenueBudget=f"{rev_b:.2f}",
                                   ExpenseBudget=f"{exp_b:.2f}"))

# ----------------------------------------------------------------------------- opening balances
opening_balances = [
    dict(AsOfDate=FY_START, Account="Cash at Bank - Cashbook", OpeningAmount=f"{OPENING_CASH:.2f}"),
    dict(AsOfDate=FY_START, Account="Cash at Bank - Bank Statement", OpeningAmount=f"{OPENING_CASH:.2f}"),
    dict(AsOfDate=FY_START, Account="Accounts Receivable", OpeningAmount="0.00"),
    dict(AsOfDate=FY_START, Account="Accounts Payable", OpeningAmount="0.00"),
    dict(AsOfDate=FY_START, Account="Inventory", OpeningAmount="4800000.00"),
    dict(AsOfDate=FY_START, Account="Working Capital Loan", OpeningAmount="5000000.00"),
    dict(AsOfDate=FY_START, Account="GST Payable", OpeningAmount="0.00"),
]

# ----------------------------------------------------------------------------- write CSVs
def strip_private(rows):
    return [{k: v for k, v in r.items() if not k.startswith("_")} for r in rows]


TABLES = [
    ("Vendor_Master.csv", ["VendorID", "VendorName", "Category", "PaymentTerms"],
     [dict(VendorID=v[0], VendorName=v[1], Category=v[2], PaymentTerms=v[3]) for v in vendors]),
    ("Customer_Master.csv", ["CustomerID", "CustomerName", "Segment", "CreditTerms"],
     [dict(CustomerID=c[0], CustomerName=c[1], Segment=c[2], CreditTerms=c[3]) for c in customers]),
    ("Department_Master.csv", ["DepartmentID", "DepartmentName"],
     [dict(DepartmentID=d[0], DepartmentName=d[1]) for d in departments]),
    ("Sales_Invoices.csv", ["InvoiceID", "CustomerID", "InvoiceDate", "DueDate", "NetAmount", "Tax", "Total"],
     strip_private(sales_rows)),
    ("Customer_Receipts.csv", ["ReceiptID", "CustomerID", "InvoiceID", "ReceiptDate", "Amount", "Mode"],
     customer_receipts),
    ("Vendor_Invoices.csv", ["BillID", "VendorID", "BillDate", "DueDate", "DepartmentID", "Category",
                             "NetAmount", "Tax", "Total"], strip_private(vendor_invoices)),
    ("Vendor_Payments.csv", ["PaymentID", "VendorID", "BillID", "PaymentDate", "Amount", "Mode"], vendor_payments),
    ("Expenses.csv", ["ExpenseID", "Date", "DepartmentID", "Category", "Description", "Amount", "Tax", "Total"],
     expenses),
    ("Bank_Statement.csv", ["BankTxnID", "Date", "Description", "Debit", "Credit", "Reference"], bank_statement),
    ("Cashbook.csv", ["BookTxnID", "Date", "Description", "Debit", "Credit", "Reference", "TxnType"], cashbook),
    ("Monthly_Budget.csv", ["Month", "DepartmentID", "RevenueBudget", "ExpenseBudget"], monthly_budget),
    ("Opening_Balances.csv", ["AsOfDate", "Account", "OpeningAmount"], opening_balances),
]
for name, fields, rows in TABLES:
    write_csv(name, fields, rows)

# ----------------------------------------------------------------------------- control totals for documentation
def s(rows, col):
    return r2(sum(float(r[col]) for r in rows))


def inr(x):
    """Indian digit grouping, e.g. 12345678.9 -> 1,23,45,678.90"""
    neg = x < 0
    whole, dec = f"{abs(x):.2f}".split(".")
    if len(whole) > 3:
        head, tail = whole[:-3], whole[-3:]
        groups = []
        while len(head) > 2:
            groups.insert(0, head[-2:])
            head = head[:-2]
        if head:
            groups.insert(0, head)
        whole = ",".join(groups + [tail])
    return ("-" if neg else "") + "₹" + whole + "." + dec


cogs = sum(float(b["NetAmount"]) for b in vendor_invoices if b["Category"] == "Inventory Purchase")
opex_bills = sum(float(b["NetAmount"]) for b in vendor_invoices if b["Category"] != "Inventory Purchase")
fin_cost = sum(float(e["Amount"]) for e in expenses if e["Category"] == "Finance Cost - Loan Interest")
opex_exp = sum(float(e["Amount"]) for e in expenses if e["Category"] != "Finance Cost - Loan Interest")
gross_profit = unique_net_revenue - cogs
op_profit = gross_profit - opex_bills - opex_exp
pbt = op_profit - fin_cost

cb_in = s(cashbook, "Debit")
cb_out = s(cashbook, "Credit")
bk_in = s(bank_statement, "Credit")
bk_out = s(bank_statement, "Debit")
cb_close = r2(OPENING_CASH + cb_in - cb_out)
bk_close = r2(OPENING_CASH + bk_in - bk_out)

paid_by_inv = defaultdict(float)
for r in customer_receipts:
    paid_by_inv[r["InvoiceID"]] += float(r["Amount"])
ar_open = r2(sum(float(si["Total"]) - paid_by_inv[si["InvoiceID"]] for si in sales_invoices))
paid_by_bill = defaultdict(float)
for p in vendor_payments:
    paid_by_bill[p["BillID"]] += float(p["Amount"])
ap_open = r2(sum(float(b["Total"]) - paid_by_bill[b["BillID"]] for b in vendor_invoices))

# running minimum cash balance (cashbook)
bal, min_bal, min_date = OPENING_CASH, OPENING_CASH, FY_START
for row in cashbook:
    bal += float(row["Debit"]) - float(row["Credit"])
    if bal < min_bal:
        min_bal, min_date = bal, row["Date"]

transpose_book = next(r for r in cashbook if r["Reference"] == TRANSPOSE_ID)
transpose_bank = next(r for r in bank_statement if r["Reference"] == TRANSPOSE_ID)
dit_rows = [r for r in cashbook if r["Reference"] in dit_refs]
oc_rows = [r for r in cashbook if r["Reference"] in oc_refs]

dit_total = r2(sum(float(r["Debit"]) for r in dit_rows))
oc_total = r2(sum(float(r["Credit"]) for r in oc_rows))
transpose_corr = r2(float(transpose_book["Credit"]) - float(transpose_bank["Debit"]))
adj_bank = r2(bk_close + dit_total - oc_total)
adj_book = r2(cb_close - march_charges - 38_940.00 + transpose_corr)
assert abs(adj_bank - adj_book) < 0.005, (adj_bank, adj_book)

CONTROL = dict(
    counts={name: len(rows) for name, _, rows in TABLES},
    revenue=unique_net_revenue, cogs=cogs, gross_profit=gross_profit, opex_bills=opex_bills, opex_exp=opex_exp,
    op_profit=op_profit, fin_cost=fin_cost, pbt=pbt,
    sales_total_raw=s(sales_rows, "Total"), sales_total_unique=s(sales_invoices, "Total"),
    receipts=s(customer_receipts, "Amount"), bills_total=s(vendor_invoices, "Total"),
    payments=s(vendor_payments, "Amount"), exp_total=s(expenses, "Total"),
    gst_paid=r2(sum(g["amt"] for g in gst_payments)), gst_payable=gst_payable_year_end,
    cb_in=cb_in, cb_out=cb_out, cb_close=cb_close, bk_in=bk_in, bk_out=bk_out, bk_close=bk_close,
    ar_open=ar_open, ap_open=ap_open, min_bal=r2(min_bal), min_date=min_date,
)

# ----------------------------------------------------------------------------- data dictionary (CSV)
DD = [
    # table, field, type, key/rule, description, example
    ("Vendor_Master", "VendorID", "Text", "Primary key", "Unique supplier code", "VEND-001"),
    ("Vendor_Master", "VendorName", "Text", "Required", "Fictional supplier name", "Surat Textile Mills Supply"),
    ("Vendor_Master", "Category", "Text", "Required", "Supplier type. 'Inventory - *' vendors supply goods for resale (COGS); others supply services", "Inventory - Apparel"),
    ("Vendor_Master", "PaymentTerms", "Whole number (days)", "Required", "Credit days allowed by the supplier; DueDate = BillDate + PaymentTerms", "60"),
    ("Customer_Master", "CustomerID", "Text", "Primary key", "Unique customer code", "CUST-001"),
    ("Customer_Master", "CustomerName", "Text", "Required", "Fictional customer name", "Sundaram Wholesale Traders"),
    ("Customer_Master", "Segment", "Text", "Wholesale / Franchise Store / Corporate / Marketplace Partner", "Customer segment for AR and revenue analysis", "Wholesale"),
    ("Customer_Master", "CreditTerms", "Whole number (days)", "Required", "Credit days given to the customer; DueDate = InvoiceDate + CreditTerms", "45"),
    ("Department_Master", "DepartmentID", "Text", "Primary key", "Unique department code", "D01"),
    ("Department_Master", "DepartmentName", "Text", "Required", "Department name", "Sales & Marketing"),
    ("Sales_Invoices", "InvoiceID", "Text", "Should be unique (one planted duplicate)", "Sales invoice number", "INV-2526-0001"),
    ("Sales_Invoices", "CustomerID", "Text", "FK -> Customer_Master", "Customer billed", "CUST-001"),
    ("Sales_Invoices", "InvoiceDate", "Date (YYYY-MM-DD)", "Within FY 2025-26", "Date of sale / revenue recognition", "2025-04-03"),
    ("Sales_Invoices", "DueDate", "Date (YYYY-MM-DD)", "= InvoiceDate + CreditTerms", "Date payment is due", "2025-05-18"),
    ("Sales_Invoices", "NetAmount", "Decimal (INR)", ">= 0", "Taxable value excluding GST = REVENUE", "980000.00"),
    ("Sales_Invoices", "Tax", "Decimal (INR)", "= NetAmount x 18%", "Output GST charged (not revenue)", "176400.00"),
    ("Sales_Invoices", "Total", "Decimal (INR)", "= NetAmount + Tax", "Amount receivable from customer (used for AR)", "1156400.00"),
    ("Customer_Receipts", "ReceiptID", "Text", "Primary key", "Collection reference", "REC-0001"),
    ("Customer_Receipts", "CustomerID", "Text", "FK -> Customer_Master", "Paying customer", "CUST-005"),
    ("Customer_Receipts", "InvoiceID", "Text", "FK -> Sales_Invoices", "Invoice the receipt is allocated to (one invoice may have several receipts)", "INV-2526-0003"),
    ("Customer_Receipts", "ReceiptDate", "Date (YYYY-MM-DD)", "<= 2026-03-31", "Date money received / cheque deposited (book date)", "2025-05-02"),
    ("Customer_Receipts", "Amount", "Decimal (INR)", "> 0", "Amount collected, GST-inclusive", "1156400.00"),
    ("Customer_Receipts", "Mode", "Text", "NEFT / RTGS / UPI / Cheque", "Payment channel; cheques clear in the bank 1-2 days later", "NEFT"),
    ("Vendor_Invoices", "BillID", "Text", "Primary key", "Supplier bill reference (company's internal number)", "BILL-2526-0001"),
    ("Vendor_Invoices", "VendorID", "Text", "FK -> Vendor_Master", "Supplier", "VEND-001"),
    ("Vendor_Invoices", "BillDate", "Date (YYYY-MM-DD)", "Within FY 2025-26", "Date of bill / cost recognition", "2025-04-02"),
    ("Vendor_Invoices", "DueDate", "Date (YYYY-MM-DD)", "= BillDate + PaymentTerms", "Date payment is due to supplier", "2025-06-01"),
    ("Vendor_Invoices", "DepartmentID", "Text", "FK -> Department_Master", "Department charged with the cost", "D02"),
    ("Vendor_Invoices", "Category", "Text", "Inventory Purchase / Freight & Logistics / Packaging / Marketing Services / IT Services", "Cost category. 'Inventory Purchase' = COGS; all others = operating expense", "Inventory Purchase"),
    ("Vendor_Invoices", "NetAmount", "Decimal (INR)", ">= 0", "Cost excluding GST (used for P&L and budget)", "1250000.00"),
    ("Vendor_Invoices", "Tax", "Decimal (INR)", "= NetAmount x 18%", "Input GST (recoverable, not a cost)", "225000.00"),
    ("Vendor_Invoices", "Total", "Decimal (INR)", "= NetAmount + Tax", "Amount payable to supplier (used for AP)", "1475000.00"),
    ("Vendor_Payments", "PaymentID", "Text", "Primary key", "Supplier payment reference", "PAY-0001"),
    ("Vendor_Payments", "VendorID", "Text", "FK -> Vendor_Master", "Supplier paid", "VEND-008"),
    ("Vendor_Payments", "BillID", "Text", "FK -> Vendor_Invoices", "Bill the payment is allocated to (one bill may have several payments)", "BILL-2526-0002"),
    ("Vendor_Payments", "PaymentDate", "Date (YYYY-MM-DD)", "<= 2026-03-31", "Date payment released / cheque issued (book date)", "2025-05-05"),
    ("Vendor_Payments", "Amount", "Decimal (INR)", "> 0", "Amount paid, GST-inclusive", "150000.00"),
    ("Vendor_Payments", "Mode", "Text", "NEFT / RTGS / Cheque", "Payment channel; cheques are debited by the bank 1-3 days later", "RTGS"),
    ("Expenses", "ExpenseID", "Text", "Primary key", "Expense voucher reference", "EXP-0001"),
    ("Expenses", "Date", "Date (YYYY-MM-DD)", "Within FY 2025-26", "Date incurred and paid (direct bank payment, no credit period)", "2025-04-03"),
    ("Expenses", "DepartmentID", "Text", "FK -> Department_Master", "Department charged", "D03"),
    ("Expenses", "Category", "Text", "See list in Data_Dictionary.md", "Expense type. 'Finance Cost - Loan Interest' is a finance cost (below operating profit)", "Salaries & Wages"),
    ("Expenses", "Description", "Text", "Optional", "Narration", "Salary payout Apr-2025"),
    ("Expenses", "Amount", "Decimal (INR)", ">= 0", "Expense excluding GST (used for P&L and budget)", "520000.00"),
    ("Expenses", "Tax", "Decimal (INR)", "0 / 5% / 18% of Amount", "Input GST paid (recoverable, not a cost)", "0.00"),
    ("Expenses", "Total", "Decimal (INR)", "= Amount + Tax", "Cash paid", "520000.00"),
    ("Bank_Statement", "BankTxnID", "Text", "Primary key", "Bank statement line number", "BNK-00001"),
    ("Bank_Statement", "Date", "Date (YYYY-MM-DD)", "<= 2026-03-31", "Value date in the bank (may lag book date for cheques)", "2025-04-03"),
    ("Bank_Statement", "Description", "Text", "Bank narration", "Bank's narration (wording differs from cashbook)", "NEFT CR-LAKSHMI WHOLESALE MART-REC-0001"),
    ("Bank_Statement", "Debit", "Decimal (INR)", ">= 0", "BANK VIEW: money withdrawn from the account (outflow)", "520000.00"),
    ("Bank_Statement", "Credit", "Decimal (INR)", ">= 0", "BANK VIEW: money deposited into the account (inflow)", "1156400.00"),
    ("Bank_Statement", "Reference", "Text", "Matching key", "Company document ID (REC-/PAY-/EXP-/GSTPMT-) or bank's own reference for bank-only items", "REC-0001"),
    ("Cashbook", "BookTxnID", "Text", "Primary key", "Cashbook line number", "CB-00001"),
    ("Cashbook", "Date", "Date (YYYY-MM-DD)", "<= 2026-03-31", "Book date (date recorded by the company)", "2025-04-03"),
    ("Cashbook", "Description", "Text", "Company narration", "Company's narration", "Receipt from Lakshmi Wholesale Mart against INV-2526-0001"),
    ("Cashbook", "Debit", "Decimal (INR)", ">= 0", "BOOK VIEW: money received into bank (inflow)", "1156400.00"),
    ("Cashbook", "Credit", "Decimal (INR)", ">= 0", "BOOK VIEW: money paid out of bank (outflow)", "520000.00"),
    ("Cashbook", "Reference", "Text", "Matching key", "Source document ID: ReceiptID / PaymentID / ExpenseID / GSTPMT-YYYYMM", "REC-0001"),
    ("Cashbook", "TxnType", "Text", "Customer Receipt / Vendor Payment / Expense Payment / GST Payment", "Added field (not in guide) to classify cash flows without lookups", "Customer Receipt"),
    ("Monthly_Budget", "Month", "Date (YYYY-MM-01)", "First day of month", "Budget month", "2025-04-01"),
    ("Monthly_Budget", "DepartmentID", "Text", "FK -> Department_Master", "Department", "D01"),
    ("Monthly_Budget", "RevenueBudget", "Decimal (INR)", ">= 0", "Budgeted revenue excl. GST. Only D01 Sales & Marketing carries revenue; other departments are 0", "6500000.00"),
    ("Monthly_Budget", "ExpenseBudget", "Decimal (INR)", ">= 0", "Budgeted cost excl. GST (vendor bills + expenses charged to the department, incl. inventory purchases for D02). D06 = 0 all year", "1200000.00"),
    ("Opening_Balances", "AsOfDate", "Date (YYYY-MM-DD)", "= 2025-04-01", "Opening date", "2025-04-01"),
    ("Opening_Balances", "Account", "Text", "Required", "Balance sheet account", "Cash at Bank - Cashbook"),
    ("Opening_Balances", "OpeningAmount", "Decimal (INR)", ">= 0", "Opening balance (positive number; nature implied by account)", "7500000.00"),
]
write_csv("Data_Dictionary.csv", ["Table", "Field", "DataType", "KeyOrRule", "Description", "Example"],
          [dict(zip(["Table", "Field", "DataType", "KeyOrRule", "Description", "Example"], row)) for row in DD])

# ----------------------------------------------------------------------------- data dictionary (Markdown)
c = CONTROL
cnt = c["counts"]
exp_cats = sorted({e["Category"] for e in expenses})
md = f"""# Data Dictionary — Synthetic Source Data

> **SIMULATED DATA.** Every company, customer, vendor, transaction and bank record in this folder is fictional and
> was generated by `scripts/generate_synthetic_data.py` (fixed seed {SEED}, so it can be regenerated identically).
> No real company, personal or bank data is used. Real Infosys figures are kept separately in `04_Infosys_Analysis`.

## 1. Company profile and scope

| Item | Value |
|---|---|
| Company | {COMPANY} — retail & e-commerce, sells home, apparel and lifestyle goods to wholesale, franchise, corporate and marketplace customers |
| Period | FY 2025-26: 1-Apr-2025 to 31-Mar-2026 (Indian financial year) |
| Report / ageing date | {REPORT_DATE.strftime('%d-%b-%Y')} |
| Currency | INR (₹), amounts in rupees with 2 decimals, no thousand separators in the CSVs |
| Date format | ISO `YYYY-MM-DD` (opens correctly in Excel and Power BI regardless of regional settings) |
| File format | UTF-8 CSV, one file per table; `_Original_Backup/` holds an untouched copy |

## 2. Files and row counts

| File | Rows | Purpose |
|---|---:|---|
""" + "\n".join(f"| `{n}` | {cnt[n]} | {p} |" for n, p in [
    ("Vendor_Master.csv", "Supplier reference list"),
    ("Customer_Master.csv", "Customer reference list"),
    ("Department_Master.csv", "Department reporting"),
    ("Sales_Invoices.csv", "Revenue and AR (includes 1 planted duplicate row)"),
    ("Customer_Receipts.csv", "Collections and cash inflow"),
    ("Vendor_Invoices.csv", "AP and cost source"),
    ("Vendor_Payments.csv", "Supplier payments and cash outflow"),
    ("Expenses.csv", "Directly paid operating expenses and finance cost"),
    ("Bank_Statement.csv", "Bank-side transactions"),
    ("Cashbook.csv", "Company-side bank records (master for cash flow)"),
    ("Monthly_Budget.csv", "Budget vs actual (12 months x 6 departments)"),
    ("Opening_Balances.csv", "Opening cash / AR / AP / inventory / loan"),
]) + f"""

Field-level definitions (type, key, rule, example) are in **`Data_Dictionary.csv`**.

The cashbook and bank statement have more rows than the guide's 100–150 suggestion. That's because every receipt,
payment and expense goes through the bank, so the two cash records stay fully consistent with the transaction tables.

## 3. Key conventions (read before building formulas)

1. **Debit/Credit direction differs between the two cash records.**
   - `Cashbook` (company view, bank is an asset): **Debit = inflow**, **Credit = outflow**.
   - `Bank_Statement` (bank's view): **Credit = inflow**, **Debit = outflow**.
   - So match `Cashbook.Debit` ↔ `Bank_Statement.Credit` and `Cashbook.Credit` ↔ `Bank_Statement.Debit`.
2. **Reference is the matching key.** Cashbook and bank share the source document ID (`REC-`, `PAY-`, `EXP-`, `GSTPMT-`).
   Bank-only items carry the bank's own reference.
3. **GST is not revenue or cost.** Use `NetAmount` / `Amount` for P&L and budget; use `Total` for AR, AP and cash.
4. **Allocation:** receipts link to invoices via `InvoiceID`, payments link to bills via `BillID`. Several receipts or
   payments can be allocated to one document (partial settlement).
5. **Month key:** derive a month column from the date (e.g. `=DATE(YEAR([@Date]),MONTH([@Date]),1)`) to join to
   `Monthly_Budget[Month]`.

## 4. P&L mapping

| P&L line | Source | Rule |
|---|---|---|
| Revenue | `Sales_Invoices[NetAmount]` | Excl. GST; count each InvoiceID once (exclude the duplicate) |
| COGS | `Vendor_Invoices[NetAmount]` where `Category = "Inventory Purchase"` | Assumes stock level constant (closing inventory = opening ₹48,00,000), so COGS = purchases |
| Operating expenses | `Vendor_Invoices[NetAmount]` (all other categories) + `Expenses[Amount]` except finance cost | Excl. GST |
| Finance costs | `Expenses[Amount]` where `Category = "Finance Cost - Loan Interest"` | 10.5% p.a. on ₹50,00,000 working-capital loan |
| Tax | Calculated in the model | Assumption: 25.17% (section 115BAA rate) on profit before tax, provision only (no tax cash paid in data) |

Expense categories: {", ".join(exp_cats)}.

There is no double counting. Supplier credit purchases are only in `Vendor_Invoices`, and directly paid expenses
(salaries, rent, utilities, subscriptions, ads, interest, bank charges, store project) are only in `Expenses`.

## 5. Key assumptions

- GST is a flat 18% on sales and on most purchases. Travel is at 5%. Salaries and loan interest carry no GST.
  This is a simplification; real product-wise GST slabs are not modelled.
- Net GST (output minus input) is paid on the 20th of the following month and appears **only in the Cashbook /
  Bank Statement** (`TxnType = "GST Payment"`). March 2026 GST is paid in April, so it remains payable at year end.
- Opening AR, AP and GST payable are zero (simplification: prior-year balances settled before 1-Apr-2025). Opening
  cashbook and bank balances are equal, so the account was reconciled at the start.
- Salaries rise 8% from October 2025 (annual increment). Sales are seasonal and peak in October–November (festive season).
- Customer payment behaviour: most pay around the due date; some are slow (12–80 days late); two pay in instalments (their balances on Dec-2025 onward invoices are still open);
  **CUST-004 Rathore Trading House stopped paying from October 2025** (drives the 90+ day bucket).
- **Disputed customer invoice:** `{disputed_invoice['InvoiceID']}` ({cust_by_id[disputed_invoice['CustomerID']][1]}, {inr(float(disputed_invoice['Total']))})
  is held unpaid over a quality dispute, which drives the AR 31–60 bucket.
- **Disputed supplier bill:** `{disputed_bill['BillID']}` ({vend_by_id[disputed_bill['VendorID']][1]}, {inr(float(disputed_bill['Total']))})
  is held unpaid because of a quantity dispute, which drives the older AP ageing buckets.
- **Short-supply bills:** {", ".join(f"`{b['BillID']}`" for b in withheld_bills)} were paid 50% before the due date;
  the balance is withheld pending a supplier credit note.
- **D06 Store Expansion Project** was approved mid-year without a budget, so every budget row is 0 but it has actual
  spend in Jan–Mar 2026.

## 6. Planted test cases (for 08_Testing)

| # | Test | Where | Expected result |
|---|---|---|---|
| 1 | AP partial payment | `{planted_ap_bill['BillID']}` ({vend_by_id[planted_ap_bill['VendorID']][1]}), Total ₹50,000.00, due {planted_ap_bill['DueDate']} | Paid ₹20,000.00 → outstanding **₹30,000.00**, overdue **10 days** at 31-Mar-2026 (1–30 bucket) |
| 2 | AR partial receipt | `{planted_ar_inv['InvoiceID']}` ({cust_by_id[planted_ar_inv['CustomerID']][1]}), Total ₹80,000.00, due {planted_ar_inv['DueDate']} | Received ₹50,000.00 → outstanding **₹30,000.00**, overdue **{(REPORT_DATE - planted_ar_inv['DueDate']).days} days** |
| 3 | Duplicate invoice ID | `{dup_src['InvoiceID']}` appears twice in `Sales_Invoices.csv` | Flag it (e.g. `COUNTIF>1`) and count once. Raw total {inr(c['sales_total_raw'])} vs correct {inr(c['sales_total_unique'])} |
| 4 | Deposits in transit | {", ".join(f"`{r['Reference']}` {inr(float(r['Debit']))} on {r['Date']}" for r in dit_rows)} | In Cashbook only; bank credits them on 2-Apr-2026 |
| 5 | Outstanding cheques | {", ".join(f"`{r['Reference']}` {inr(float(r['Credit']))} on {r['Date']}" for r in oc_rows)} | In Cashbook only; presented after 31-Mar-2026 |
| 6 | Bank charges not booked | `SVC-CHG-MAR2026` {inr(march_charges)} on 2026-03-31 | Bank only; earlier months' charges are booked (Expenses, Bank Charges) |
| 7 | Unrecorded direct debit | `NACH-INS-0326` ₹38,940.00 on 2026-03-16 (insurance premium) | Bank only; books not yet updated |
| 8 | Transposition error | `{TRANSPOSE_ID}`: bank {inr(float(transpose_bank['Debit']))}, cashbook {inr(float(transpose_book['Credit']))} | Reference matches, amount differs by {inr(abs(float(transpose_bank['Debit']) - float(transpose_book['Credit'])))} (divisible by 9 → digit swap). Bank and `Expenses` agree; cashbook was keyed wrongly |
| 9 | Timing differences | All cheque receipts/payments | Bank date 1–5 days after book date (incl. weekends); match within a date tolerance of ≤ 5 days |
| 10 | Zero budget | `D06` all months | Variance % must show a defined blank / "n.a." treatment, not a divide-by-zero error or a misleading 0% |
| 11 | Multiple receipts per invoice / payments per bill | CUST-002, CUST-018 invoices; some inventory bills | Allocated amounts summed per document; no receipt counted twice |
| 12 | Cash flow check | Cashbook | Opening + inflows − outflows = closing (see control totals) |

## 7. Control totals (use these to check the Excel model and Power BI)

| Measure | Value |
|---|---:|
| Revenue (net, unique invoices) | {inr(c['revenue'])} |
| COGS (inventory purchases, net) | {inr(c['cogs'])} |
| Gross profit | {inr(c['gross_profit'])} ({c['gross_profit'] / c['revenue']:.1%}) |
| Operating expenses — vendor bills (net) | {inr(c['opex_bills'])} |
| Operating expenses — Expenses table (net, excl. finance cost) | {inr(c['opex_exp'])} |
| Operating profit | {inr(c['op_profit'])} |
| Finance costs | {inr(c['fin_cost'])} |
| Profit before tax | {inr(c['pbt'])} |
| Sales invoices Total (unique) | {inr(c['sales_total_unique'])} |
| Customer receipts | {inr(c['receipts'])} |
| **AR outstanding at 31-Mar-2026** | **{inr(c['ar_open'])}** |
| Vendor bills Total | {inr(c['bills_total'])} |
| Vendor payments | {inr(c['payments'])} |
| **AP outstanding at 31-Mar-2026** | **{inr(c['ap_open'])}** |
| Expenses Total (incl. GST) | {inr(c['exp_total'])} |
| GST paid during year | {inr(c['gst_paid'])} |
| GST payable at year end (March liability) | {inr(c['gst_payable'])} |
| Cashbook: opening / inflows / outflows / **closing** | {inr(OPENING_CASH)} / {inr(c['cb_in'])} / {inr(c['cb_out'])} / **{inr(c['cb_close'])}** |
| Bank statement: opening / credits / debits / **closing** | {inr(OPENING_CASH)} / {inr(c['bk_in'])} / {inr(c['bk_out'])} / **{inr(c['bk_close'])}** |
| Lowest cashbook balance during the year | {inr(c['min_bal'])} on {c['min_date']} |

### Bank reconciliation proof at 31-Mar-2026

| Bank side | ₹ | Book side | ₹ |
|---|---:|---|---:|
| Balance per bank statement | {inr(c['bk_close'])} | Balance per cashbook | {inr(c['cb_close'])} |
| Add: deposits in transit | {inr(dit_total)} | Less: bank charges not booked | {inr(march_charges)} |
| Less: outstanding cheques | {inr(oc_total)} | Less: NACH insurance debit not booked | ₹38,940.00 |
| | | Add: transposition correction (`{TRANSPOSE_ID}` outflow overstated) | {inr(transpose_corr)} |
| **Adjusted bank balance** | **{inr(adj_bank)}** | **Adjusted book balance** | **{inr(adj_book)}** |

Difference: {inr(r2(adj_bank - adj_book))}
"""
with open(os.path.join(OUT_DIR, "Data_Dictionary.md"), "w", encoding="utf-8") as f:
    f.write(md)

# ----------------------------------------------------------------------------- backup copy
os.makedirs(BACKUP_DIR, exist_ok=True)
for name, _, _ in TABLES:
    shutil.copy2(os.path.join(OUT_DIR, name), os.path.join(BACKUP_DIR, name))

print("Generated in", OUT_DIR)
for k, v in CONTROL["counts"].items():
    print(f"  {k:<24}{v:>5}")
for k in ["revenue", "cogs", "gross_profit", "op_profit", "fin_cost", "pbt", "ar_open", "ap_open",
          "cb_close", "bk_close", "min_bal", "gst_payable"]:
    print(f"  {k:<24}{inr(CONTROL[k]):>20}")
