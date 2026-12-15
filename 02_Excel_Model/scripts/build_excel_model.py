"""
Builds the Excel finance model (Modules 1-8 + in-workbook checks/test log) for the
Finance Operations & FP&A Reporting Prototype.

- Reads the synthetic CSVs in 01_Source_Data (read-only; source files are never changed).
- Writes 02_Excel_Model/Finance_FPA_Model_FY2025-26.xlsx.
- Every calculation is a live Excel formula (Excel 2013-compatible: SUMIFS, COUNTIFS, INDEX-MATCH,
  IFERROR, SUMPRODUCT, EDATE/EOMONTH). No XLOOKUP / FILTER / UNIQUE / IFS / MAXIFS.
- openpyxl does not calculate formulas: run scripts/recalc_with_excel.ps1 afterwards so Excel
  computes and stores the values (or simply open the file in Excel and save).

Requires: openpyxl  (pip install openpyxl)
"""

import csv
import os
import re
from datetime import date, datetime

from openpyxl import Workbook
from openpyxl.formatting.rule import CellIsRule, FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.table import Table, TableStyleInfo

ROOT = os.path.abspath(os.path.join(os.path.dirname(__file__), "..", ".."))
SRC = os.path.join(ROOT, "01_Source_Data")
OUT = os.path.join(ROOT, "02_Excel_Model", "Finance_FPA_Model_FY2025-26.xlsx")

# ----------------------------------------------------------------------------- styles
NAVY, ORANGE, GREY = "1F3864", "C65911", "D9D9D9"
F_TITLE = Font(bold=True, size=14, color=NAVY)
F_SUB = Font(italic=True, size=9, color="595959")
F_HDR = Font(bold=True, color="FFFFFF")
F_BOLD = Font(bold=True)
F_INPUT = Font(color="0000FF", bold=True)
FILL_SRC = PatternFill("solid", fgColor=NAVY)
FILL_CALC = PatternFill("solid", fgColor=ORANGE)
FILL_SEC = PatternFill("solid", fgColor="DDEBF7")
FILL_INPUT = PatternFill("solid", fgColor="FFF2CC")
FILL_TOTAL = PatternFill("solid", fgColor="F2F2F2")
THIN = Side(style="thin", color="808080")
B_TOP = Border(top=THIN)
B_TOTAL = Border(top=THIN, bottom=Side(style="double", color="808080"))

AMT = '#,##0.00;[Red]-#,##0.00;"-"'
AMT0 = '#,##0;[Red]-#,##0;"-"'
PCT = '0.0%;[Red]-0.0%;"-"'
DATE_F = "dd-mmm-yyyy"
MON_F = "mmm-yy"
INT_F = "0"

GREEN_FILL, GREEN_FONT = PatternFill("solid", fgColor="C6EFCE"), Font(color="006100", bold=True)
RED_FILL, RED_FONT = PatternFill("solid", fgColor="FFC7CE"), Font(color="9C0006", bold=True)
AMBER_FILL, AMBER_FONT = PatternFill("solid", fgColor="FFEB9C"), Font(color="9C5700", bold=True)

MONTH_COLS = [get_column_letter(c) for c in range(3, 15)]   # C..N = Apr..Mar
FY_COL = "O"

wb = Workbook()
wb.remove(wb.active)


# ----------------------------------------------------------------------------- helpers
def put(ws, ref, value, fmt=None, font=None, fill=None, align=None, border=None):
    c = ws[ref]
    c.value = value
    if fmt:
        c.number_format = fmt
    if font:
        c.font = font
    if fill:
        c.fill = fill
    if align:
        c.alignment = align
    if border:
        c.border = border
    return c


def hdr(ws, row, col, labels, fill=FILL_SRC):
    for i, lab in enumerate(labels):
        c = ws.cell(row=row, column=col + i, value=lab)
        c.font, c.fill = F_HDR, fill
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)


def title(ws, text, sub=None):
    put(ws, "A1", text, font=F_TITLE)
    if sub:
        put(ws, "A2", sub, font=F_SUB)


def section(ws, ref, text, width=8):
    r = ws[ref].row
    c0 = ws[ref].column
    for i in range(width):
        ws.cell(row=r, column=c0 + i).fill = FILL_SEC
    put(ws, ref, text, font=Font(bold=True, color=NAVY))


def widths(ws, mapping):
    for col, w in mapping.items():
        ws.column_dimensions[col].width = w


def status_cf(ws, rng):
    ws.conditional_formatting.add(rng, CellIsRule(operator="equal", formula=['"PASS"'], fill=GREEN_FILL, font=GREEN_FONT))
    ws.conditional_formatting.add(rng, CellIsRule(operator="equal", formula=['"RECONCILED"'], fill=GREEN_FILL, font=GREEN_FONT))
    ws.conditional_formatting.add(rng, CellIsRule(operator="equal", formula=['"FAIL"'], fill=RED_FILL, font=RED_FONT))
    ws.conditional_formatting.add(rng, CellIsRule(operator="equal", formula=['"NOT RECONCILED"'], fill=RED_FILL, font=RED_FONT))
    ws.conditional_formatting.add(rng, CellIsRule(operator="equal", formula=['"PENDING"'], fill=AMBER_FILL, font=AMBER_FONT))
    ws.conditional_formatting.add(rng, CellIsRule(operator="equal", formula=['"FLAGGED"'], fill=AMBER_FILL, font=AMBER_FONT))


def fu_cf(ws, rng):
    first = rng.split(":")[0]
    ws.conditional_formatting.add(rng, FormulaRule(formula=[f'LEFT({first},4)="Unfa"'], font=Font(color="9C0006", bold=True)))
    ws.conditional_formatting.add(rng, FormulaRule(formula=[f'LEFT({first},4)="Unbu"'], font=Font(color="9C0006", bold=True)))
    ws.conditional_formatting.add(rng, FormulaRule(formula=[f'LEFT({first},4)="Favo"'], font=Font(color="006100", bold=True)))


def name(nm, sheet, ref):
    wb.defined_names[nm] = DefinedName(nm, attr_text=f"'{sheet}'!{ref}")


def sr(table, formula):
    """Convert guide-style [@Col] row references into Excel file-format structured references."""
    return re.sub(r"\[@([A-Za-z0-9_]+)\]", lambda m: f"{table}[[#This Row],[{m.group(1)}]]", formula)


def load_csv(fname):
    with open(os.path.join(SRC, fname), encoding="utf-8") as f:
        return list(csv.DictReader(f))


DATE_COLS = {"InvoiceDate", "DueDate", "ReceiptDate", "BillDate", "PaymentDate", "Date", "Month", "AsOfDate"}
NUM_COLS = {"NetAmount", "Tax", "Total", "Amount", "Debit", "Credit", "RevenueBudget", "ExpenseBudget",
            "OpeningAmount", "PaymentTerms", "CreditTerms"}


def conv(col, v):
    if col in DATE_COLS:
        return datetime.strptime(v, "%Y-%m-%d")
    if col in NUM_COLS:
        x = float(v)
        return int(x) if col in ("PaymentTerms", "CreditTerms") else x
    return v


def data_sheet(tname, calc_cols=(), col_widths=None, note=None):
    """Source table (navy headers) + calculated columns (orange headers) as one Excel Table."""
    rows = load_csv(tname + ".csv")
    src_cols = list(rows[0].keys())
    ws = wb.create_sheet(tname)
    all_cols = src_cols + [c[0] for c in calc_cols]
    hdr(ws, 1, 1, src_cols, FILL_SRC)
    hdr(ws, 1, len(src_cols) + 1, [c[0] for c in calc_cols], FILL_CALC)
    for i, row in enumerate(rows, start=2):
        for j, col in enumerate(src_cols, start=1):
            c = ws.cell(row=i, column=j, value=conv(col, row[col]))
            if col in DATE_COLS:
                c.number_format = MON_F if col == "Month" else DATE_F
            elif col in NUM_COLS and col not in ("PaymentTerms", "CreditTerms"):
                c.number_format = AMT
        for k, (cname, formula, fmt) in enumerate(calc_cols, start=len(src_cols) + 1):
            c = ws.cell(row=i, column=k, value="=" + sr(tname, formula))
            if fmt:
                c.number_format = fmt
    ref = f"A1:{get_column_letter(len(all_cols))}{len(rows) + 1}"
    t = Table(displayName=tname, ref=ref)
    t.tableStyleInfo = TableStyleInfo(name="TableStyleLight9", showRowStripes=True)
    ws.add_table(t)
    ws.freeze_panes = "B2"
    ws.row_dimensions[1].height = 30
    for j, col in enumerate(all_cols, start=1):
        w = (col_widths or {}).get(col, max(11, min(40, len(col) + 3)))
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.sheet_properties.tabColor = "8EA9DB"
    return rows


# ============================================================================= 0. Cover + Assumptions
cover = wb.create_sheet("Cover")
asm = wb.create_sheet("Assumptions")

title(asm, "Assumptions & Inputs", "Yellow cells are inputs (blue text). Every other number in the workbook is a formula.")
hdr(asm, 4, 1, ["Parameter", "Value", "Excel name", "Notes"])
A_ROWS = [
    ("Company", "Nilgiri Lane Retail Pvt. Ltd. (fictional)", None, None, "Synthetic data — simulated company", False),
    ("Financial year start", datetime(2025, 4, 1), "FYStart", DATE_F, "Indian FY April–March", True),
    ("Report / ageing date", datetime(2026, 3, 31), "ReportDate", DATE_F, "All ageing, reconciliation and balances are as at this date", True),
    ("Opening cash — cashbook", "=SUMIFS(Opening_Balances[OpeningAmount],Opening_Balances[Account],\"Cash at Bank - Cashbook\")", "OpeningCash", AMT, "From Opening_Balances", False),
    ("Opening cash — bank statement", "=SUMIFS(Opening_Balances[OpeningAmount],Opening_Balances[Account],\"Cash at Bank - Bank Statement\")", "OpeningBank", AMT, "From Opening_Balances", False),
    ("GST rate (information)", 0.18, "GSTRate", PCT, "Flat-rate simplification used in source data", True),
    ("Income-tax rate", 0.2517, "TaxRate", PCT, "Section 115BAA effective rate; applied to profit before tax (provision only)", True),
    ("Bank-match date tolerance (days)", 5, "DateTolerance", INT_F, "Bank date may lag book date by up to this many days (cheque clearing, weekends)", True),
    ("Variance review threshold", 0.10, "VarThreshold", PCT, "Budget variances beyond ± this % are flagged for review", True),
    (None, None, None, None, None, False),
    ("CASH FORECAST ASSUMPTIONS", None, None, None, None, False),
    ("Forecast period start", "=ReportDate+1", "FcStart", DATE_F, "Next month after report date", False),
    ("Forecast period end", "=EOMONTH(ReportDate,1)", "FcEnd", DATE_F, None, False),
    ("Collect: AR falling due in forecast month", 0.90, "Coll_DueInMonth", PCT, "Share of not-yet-due AR (due within forecast month) expected to be collected", True),
    ("Collect: AR overdue 1–30 days", 0.70, "Coll_1_30", PCT, "Older debts are less likely to be collected", True),
    ("Collect: AR overdue 31–60 days", 0.50, "Coll_31_60", PCT, None, True),
    ("Collect: AR overdue 61–90 days", 0.30, "Coll_61_90", PCT, None, True),
    ("Collect: AR overdue 90+ days", 0.00, "Coll_90Plus", PCT, "Conservative: 90+ (defaulting customer) not assumed", True),
    ("Pay: AP falling due in forecast month", 1.00, "Pay_DueInMonth", PCT, "Company pays suppliers on due date", True),
    ("Pay: AP already overdue", 0.80, "Pay_Overdue", PCT, "Some overdue bills are disputed / withheld", True),
    ("Recurring-expense averaging window (months)", 3, "Fc_RecurringMonths", INT_F, "Average of the last N months' paid expenses", True),
    ("Store expansion committed spend", 300000, "Fc_ProjectSpend", AMT0, "Assumption: balance of Bengaluru store launch costs (incl. GST)", True),
]
for i, (lab, val, nm, fmt, note, is_input) in enumerate(A_ROWS, start=5):
    if lab is None:
        continue
    if val is None:
        section(asm, f"A{i}", lab, 4)
        continue
    put(asm, f"A{i}", lab)
    c = put(asm, f"B{i}", val, fmt=fmt)
    if is_input:
        c.fill, c.font = FILL_INPUT, F_INPUT
    if nm:
        put(asm, f"C{i}", nm, font=Font(italic=True, color="595959"))
        name(nm, "Assumptions", f"$B${i}")
    if note:
        put(asm, f"D{i}", note, font=F_SUB)
widths(asm, {"A": 44, "B": 22, "C": 20, "D": 80})
asm.sheet_properties.tabColor = "FFC000"

# ============================================================================= 1. Source data (Module 1)
data_sheet("Vendor_Master", col_widths={"VendorName": 32, "Category": 34})
data_sheet("Customer_Master", col_widths={"CustomerName": 34, "Segment": 20})
data_sheet("Department_Master", col_widths={"DepartmentName": 28})
data_sheet("Opening_Balances", col_widths={"Account": 32, "OpeningAmount": 18})

data_sheet("Sales_Invoices", [
    ("CustomerName", "INDEX(Customer_Master[CustomerName],MATCH([@CustomerID],Customer_Master[CustomerID],0))", None),
    ("Segment", "INDEX(Customer_Master[Segment],MATCH([@CustomerID],Customer_Master[CustomerID],0))", None),
    ("Month", "DATE(YEAR([@InvoiceDate]),MONTH([@InvoiceDate]),1)", MON_F),
    ("OccurrenceNo", "COUNTIF(INDEX(Sales_Invoices[InvoiceID],1):[@InvoiceID],[@InvoiceID])", INT_F),
    ("DuplicateFlag", 'IF([@OccurrenceNo]>1,"Duplicate - excluded",IF(COUNTIF(Sales_Invoices[InvoiceID],[@InvoiceID])>1,"Original (duplicate exists)","OK"))', None),
    ("Include", "IF([@OccurrenceNo]=1,1,0)", INT_F),
    ("Received", "IF([@Include]=1,SUMIFS(Customer_Receipts[Amount],Customer_Receipts[InvoiceID],[@InvoiceID]),0)", AMT),
    ("Outstanding", "IF([@Include]=1,ROUND([@Total]-[@Received],2),0)", AMT),
    ("OverdueDays", "IF([@Outstanding]>0,MAX(0,ReportDate-[@DueDate]),0)", INT_F),
    ("AgeingBucket", 'IF([@Outstanding]<=0,"Settled",IF([@OverdueDays]=0,"Not due",IF([@OverdueDays]<=30,"1-30",IF([@OverdueDays]<=60,"31-60",IF([@OverdueDays]<=90,"61-90","90+")))))', None),
    ("NotDue", "IF(AND([@Outstanding]>0,[@OverdueDays]=0),[@Outstanding],0)", AMT),
    ("Age_1_30", "IF(AND([@Outstanding]>0,[@OverdueDays]>=1,[@OverdueDays]<=30),[@Outstanding],0)", AMT),
    ("Age_31_60", "IF(AND([@Outstanding]>0,[@OverdueDays]>=31,[@OverdueDays]<=60),[@Outstanding],0)", AMT),
    ("Age_61_90", "IF(AND([@Outstanding]>0,[@OverdueDays]>=61,[@OverdueDays]<=90),[@Outstanding],0)", AMT),
    ("Age_90Plus", "IF(AND([@Outstanding]>0,[@OverdueDays]>90),[@Outstanding],0)", AMT),
    ("Status", 'IF([@Include]=0,"Excluded duplicate",IF([@Outstanding]<=0,"Paid",IF([@Received]=0,"Unpaid","Partially paid")))', None),
], col_widths={"CustomerName": 30, "DuplicateFlag": 24, "Segment": 18})

data_sheet("Customer_Receipts", [
    ("CustomerName", "INDEX(Customer_Master[CustomerName],MATCH([@CustomerID],Customer_Master[CustomerID],0))", None),
    ("Month", "DATE(YEAR([@ReceiptDate]),MONTH([@ReceiptDate]),1)", MON_F),
    ("InvoiceFound", 'IF(COUNTIF(Sales_Invoices[InvoiceID],[@InvoiceID])>0,"Yes","No")', None),
    ("CustomerCheck", 'IF(IFERROR(INDEX(Sales_Invoices[CustomerID],MATCH([@InvoiceID],Sales_Invoices[InvoiceID],0)),"")=[@CustomerID],"OK","Mismatch")', None),
], col_widths={"CustomerName": 30})

data_sheet("Vendor_Invoices", [
    ("VendorName", "INDEX(Vendor_Master[VendorName],MATCH([@VendorID],Vendor_Master[VendorID],0))", None),
    ("Month", "DATE(YEAR([@BillDate]),MONTH([@BillDate]),1)", MON_F),
    ("PLLine", 'IF([@Category]="Inventory Purchase","COGS","Operating Expense")', None),
    ("DupCount", "COUNTIF(Vendor_Invoices[BillID],[@BillID])", INT_F),
    ("Paid", "SUMIFS(Vendor_Payments[Amount],Vendor_Payments[BillID],[@BillID])", AMT),
    ("Outstanding", "ROUND([@Total]-[@Paid],2)", AMT),
    ("OverdueDays", "IF([@Outstanding]>0,MAX(0,ReportDate-[@DueDate]),0)", INT_F),
    ("AgeingBucket", 'IF([@Outstanding]<=0,"Settled",IF([@OverdueDays]=0,"Not due",IF([@OverdueDays]<=30,"1-30",IF([@OverdueDays]<=60,"31-60",IF([@OverdueDays]<=90,"61-90","90+")))))', None),
    ("NotDue", "IF(AND([@Outstanding]>0,[@OverdueDays]=0),[@Outstanding],0)", AMT),
    ("Age_1_30", "IF(AND([@Outstanding]>0,[@OverdueDays]>=1,[@OverdueDays]<=30),[@Outstanding],0)", AMT),
    ("Age_31_60", "IF(AND([@Outstanding]>0,[@OverdueDays]>=31,[@OverdueDays]<=60),[@Outstanding],0)", AMT),
    ("Age_61_90", "IF(AND([@Outstanding]>0,[@OverdueDays]>=61,[@OverdueDays]<=90),[@Outstanding],0)", AMT),
    ("Age_90Plus", "IF(AND([@Outstanding]>0,[@OverdueDays]>90),[@Outstanding],0)", AMT),
    ("Status", 'IF([@Outstanding]<=0,"Paid",IF([@Paid]=0,"Unpaid","Partially paid"))', None),
], col_widths={"VendorName": 30, "Category": 20})

data_sheet("Vendor_Payments", [
    ("VendorName", "INDEX(Vendor_Master[VendorName],MATCH([@VendorID],Vendor_Master[VendorID],0))", None),
    ("Month", "DATE(YEAR([@PaymentDate]),MONTH([@PaymentDate]),1)", MON_F),
    ("BillFound", 'IF(COUNTIF(Vendor_Invoices[BillID],[@BillID])>0,"Yes","No")', None),
    ("VendorCheck", 'IF(IFERROR(INDEX(Vendor_Invoices[VendorID],MATCH([@BillID],Vendor_Invoices[BillID],0)),"")=[@VendorID],"OK","Mismatch")', None),
], col_widths={"VendorName": 30})

expense_rows = data_sheet("Expenses", [
    ("Month", "DATE(YEAR([@Date]),MONTH([@Date]),1)", MON_F),
    ("DepartmentName", "INDEX(Department_Master[DepartmentName],MATCH([@DepartmentID],Department_Master[DepartmentID],0))", None),
    ("PLLine", 'IF([@Category]="Finance Cost - Loan Interest","Finance Cost","Operating Expense")', None),
], col_widths={"Description": 48, "Category": 26, "DepartmentName": 24})

data_sheet("Bank_Statement", [
    ("Month", "DATE(YEAR([@Date]),MONTH([@Date]),1)", MON_F),
    ("NetFlow", "[@Credit]-[@Debit]", AMT),
    ("InBook", "COUNTIF(Cashbook[Reference],[@Reference])", INT_F),
    ("BookNetFlow", "SUMIFS(Cashbook[Debit],Cashbook[Reference],[@Reference])-SUMIFS(Cashbook[Credit],Cashbook[Reference],[@Reference])", AMT),
    ("AmountDiff", "IF([@InBook]=0,0,ROUND([@NetFlow]-[@BookNetFlow],2))", AMT),
    ("MatchStatus", 'IF([@InBook]=0,IF(ISNUMBER(SEARCH("SERVICE CHARGES",[@Description])),"Bank charges not in books",IF([@Debit]>0,"Direct debit not in books","Direct credit not in books")),IF([@AmountDiff]<>0,"Amount mismatch","Matched"))', None),
    ("IsException", 'IF(OR([@MatchStatus]="Matched",[@MatchStatus]="Amount mismatch"),0,1)', INT_F),
    ("ExceptionNo", 'IF([@IsException]=1,COUNTIF(Cashbook[IsException],1)+SUM(INDEX(Bank_Statement[IsException],1):[@IsException]),"")', INT_F),
], col_widths={"Description": 58, "MatchStatus": 26})

data_sheet("Cashbook", [
    ("Month", "DATE(YEAR([@Date]),MONTH([@Date]),1)", MON_F),
    ("NetFlow", "[@Debit]-[@Credit]", AMT),
    ("InBank", "COUNTIF(Bank_Statement[Reference],[@Reference])", INT_F),
    ("BankDate", 'IF([@InBank]=0,"",INDEX(Bank_Statement[Date],MATCH([@Reference],Bank_Statement[Reference],0)))', DATE_F),
    ("BankNetFlow", "SUMIFS(Bank_Statement[Credit],Bank_Statement[Reference],[@Reference])-SUMIFS(Bank_Statement[Debit],Bank_Statement[Reference],[@Reference])", AMT),
    ("AmountDiff", "IF([@InBank]=0,0,ROUND([@NetFlow]-[@BankNetFlow],2))", AMT),
    ("DayLag", 'IF([@InBank]=0,"",[@BankDate]-[@Date])', INT_F),
    ("MatchStatus", 'IF([@InBank]=0,IF(ReportDate-[@Date]>DateTolerance,"Unmatched - investigate",IF([@NetFlow]>0,"Deposit in transit","Outstanding cheque")),IF([@AmountDiff]<>0,"Amount mismatch",IF([@DayLag]>DateTolerance,"Date outside tolerance",IF([@DayLag]>0,"Matched - timing difference","Matched"))))', None),
    ("IsException", 'IF(OR([@MatchStatus]="Matched",[@MatchStatus]="Matched - timing difference"),0,1)', INT_F),
    ("ExceptionNo", 'IF([@IsException]=1,SUM(INDEX(Cashbook[IsException],1):[@IsException]),"")', INT_F),
], col_widths={"Description": 58, "MatchStatus": 28, "TxnType": 18})

data_sheet("Monthly_Budget", [
    ("DepartmentName", "INDEX(Department_Master[DepartmentName],MATCH([@DepartmentID],Department_Master[DepartmentID],0))", None),
    ("ActualRevenue", 'IF([@DepartmentID]="D01",SUMIFS(Sales_Invoices[NetAmount],Sales_Invoices[Month],[@Month],Sales_Invoices[Include],1),0)', AMT),
    ("RevVariance", "[@ActualRevenue]-[@RevenueBudget]", AMT),
    ("RevVarPct", 'IF([@RevenueBudget]=0,"n.a.",[@RevVariance]/[@RevenueBudget])', PCT),
    ("RevFlag", 'IF([@RevenueBudget]=0,IF([@ActualRevenue]=0,"No budget, no activity","Unbudgeted revenue"),IF([@RevVariance]>=0,"Favourable","Unfavourable"))', None),
    ("ActualExpense", "SUMIFS(Expenses[Amount],Expenses[Month],[@Month],Expenses[DepartmentID],[@DepartmentID])+SUMIFS(Vendor_Invoices[NetAmount],Vendor_Invoices[Month],[@Month],Vendor_Invoices[DepartmentID],[@DepartmentID])", AMT),
    ("ExpVariance", "[@ActualExpense]-[@ExpenseBudget]", AMT),
    ("ExpVarPct", 'IF([@ExpenseBudget]=0,"n.a.",[@ExpVariance]/[@ExpenseBudget])', PCT),
    ("ExpFlag", 'IF([@ExpenseBudget]=0,IF([@ActualExpense]=0,"No budget, no activity","Unbudgeted spend"),IF([@ExpVariance]<=0,"Favourable","Unfavourable"))', None),
], col_widths={"DepartmentName": 26, "RevFlag": 22, "ExpFlag": 22})

# ============================================================================= Data_Checks (Module 1 quality checks)
dc = wb.create_sheet("Data_Checks")
title(dc, "Module 1 — Source Data Quality Checks",
      "Live checks on the source tables. 'FLAGGED' = a known, planted issue that the model detects and handles.")
hdr(dc, 4, 1, ["#", "Check", "Table", "Result", "Expected", "Status", "How it is handled"])


def dup_count(tbl, col):
    return f"SUMPRODUCT(--(COUNTIF({tbl}[{col}],{tbl}[{col}])>1))"


def amount_mismatch(tbl, a, b, t):
    return f"SUMPRODUCT(--(ABS({tbl}[{a}]+{tbl}[{b}]-{tbl}[{t}])>0.005))"


def outside_fy(tbl, col):
    return f'COUNTIFS({tbl}[{col}],"<"&FYStart)+COUNTIFS({tbl}[{col}],">"&ReportDate)'


CHECKS = [
    ("Rows loaded — Sales_Invoices", "Sales_Invoices", "ROWS(Sales_Invoices[InvoiceID])", 72, ""),
    ("Rows loaded — Customer_Receipts", "Customer_Receipts", "ROWS(Customer_Receipts[ReceiptID])", 66, ""),
    ("Rows loaded — Vendor_Invoices", "Vendor_Invoices", "ROWS(Vendor_Invoices[BillID])", 68, ""),
    ("Rows loaded — Vendor_Payments", "Vendor_Payments", "ROWS(Vendor_Payments[PaymentID])", 63, ""),
    ("Rows loaded — Expenses", "Expenses", "ROWS(Expenses[ExpenseID])", 146, ""),
    ("Rows loaded — Bank_Statement", "Bank_Statement", "ROWS(Bank_Statement[BankTxnID])", 281, ""),
    ("Rows loaded — Cashbook", "Cashbook", "ROWS(Cashbook[BookTxnID])", 283, ""),
    ("Rows loaded — Monthly_Budget (12 months x 6 depts)", "Monthly_Budget", "ROWS(Monthly_Budget[Month])", 72, ""),
    ("Duplicate InvoiceID rows (planted test case)", "Sales_Invoices", "COUNTIF(Sales_Invoices[OccurrenceNo],\">1\")", 1,
     "FLAG:Second occurrence gets Include = 0 and is excluded from revenue, AR and ageing"),
    ("Duplicate BillID", "Vendor_Invoices", dup_count("Vendor_Invoices", "BillID"), 0, ""),
    ("Duplicate ReceiptID", "Customer_Receipts", dup_count("Customer_Receipts", "ReceiptID"), 0, ""),
    ("Duplicate PaymentID", "Vendor_Payments", dup_count("Vendor_Payments", "PaymentID"), 0, ""),
    ("Duplicate ExpenseID", "Expenses", dup_count("Expenses", "ExpenseID"), 0, ""),
    ("Duplicate cashbook Reference", "Cashbook", dup_count("Cashbook", "Reference"), 0, ""),
    ("Duplicate bank Reference", "Bank_Statement", dup_count("Bank_Statement", "Reference"), 0, ""),
    ("Invoices with unknown CustomerID", "Sales_Invoices", "SUMPRODUCT(--(COUNTIF(Customer_Master[CustomerID],Sales_Invoices[CustomerID])=0))", 0, ""),
    ("Receipts not linked to an invoice", "Customer_Receipts", 'COUNTIF(Customer_Receipts[InvoiceFound],"No")', 0, ""),
    ("Receipts where customer differs from invoice", "Customer_Receipts", 'COUNTIF(Customer_Receipts[CustomerCheck],"Mismatch")', 0, ""),
    ("Bills with unknown VendorID", "Vendor_Invoices", "SUMPRODUCT(--(COUNTIF(Vendor_Master[VendorID],Vendor_Invoices[VendorID])=0))", 0, ""),
    ("Payments not linked to a bill", "Vendor_Payments", 'COUNTIF(Vendor_Payments[BillFound],"No")', 0, ""),
    ("Payments where vendor differs from bill", "Vendor_Payments", 'COUNTIF(Vendor_Payments[VendorCheck],"Mismatch")', 0, ""),
    ("Expenses with unknown DepartmentID", "Expenses", "SUMPRODUCT(--(COUNTIF(Department_Master[DepartmentID],Expenses[DepartmentID])=0))", 0, ""),
    ("Bills with unknown DepartmentID", "Vendor_Invoices", "SUMPRODUCT(--(COUNTIF(Department_Master[DepartmentID],Vendor_Invoices[DepartmentID])=0))", 0, ""),
    ("Invoices where Net + Tax <> Total", "Sales_Invoices", amount_mismatch("Sales_Invoices", "NetAmount", "Tax", "Total"), 0, ""),
    ("Bills where Net + Tax <> Total", "Vendor_Invoices", amount_mismatch("Vendor_Invoices", "NetAmount", "Tax", "Total"), 0, ""),
    ("Expenses where Amount + Tax <> Total", "Expenses", amount_mismatch("Expenses", "Amount", "Tax", "Total"), 0, ""),
    ("Invoice dates outside FY", "Sales_Invoices", outside_fy("Sales_Invoices", "InvoiceDate"), 0, ""),
    ("Bill dates outside FY", "Vendor_Invoices", outside_fy("Vendor_Invoices", "BillDate"), 0, ""),
    ("Expense dates outside FY", "Expenses", outside_fy("Expenses", "Date"), 0, ""),
    ("Cashbook dates outside FY", "Cashbook", outside_fy("Cashbook", "Date"), 0, ""),
    ("Invoices collected more than billed", "Sales_Invoices", 'COUNTIF(Sales_Invoices[Outstanding],"<0")', 0, ""),
    ("Bills paid more than billed", "Vendor_Invoices", 'COUNTIF(Vendor_Invoices[Outstanding],"<0")', 0, ""),
    ("Negative amounts in transaction tables", "All",
     'COUNTIF(Sales_Invoices[Total],"<0")+COUNTIF(Vendor_Invoices[Total],"<0")+COUNTIF(Expenses[Total],"<0")+COUNTIF(Customer_Receipts[Amount],"<0")+COUNTIF(Vendor_Payments[Amount],"<0")', 0, ""),
    ("Blank key fields", "All",
     "COUNTBLANK(Sales_Invoices[InvoiceID])+COUNTBLANK(Customer_Receipts[InvoiceID])+COUNTBLANK(Vendor_Invoices[BillID])+COUNTBLANK(Vendor_Payments[BillID])+COUNTBLANK(Cashbook[Reference])+COUNTBLANK(Bank_Statement[Reference])", 0, ""),
]
for i, (lab, tbl, f, exp, note) in enumerate(CHECKS, start=5):
    flagged = note.startswith("FLAG:")
    put(dc, f"A{i}", i - 4)
    put(dc, f"B{i}", lab)
    put(dc, f"C{i}", tbl)
    put(dc, f"D{i}", "=" + f, fmt=INT_F)
    put(dc, f"E{i}", exp, fmt=INT_F)
    put(dc, f"F{i}", f'=IF(D{i}=E{i},"{"FLAGGED" if flagged else "PASS"}","FAIL")')
    put(dc, f"G{i}", note[5:] if flagged else note, font=F_SUB)
last_dc = 4 + len(CHECKS)
put(dc, f"B{last_dc + 2}", "Overall data quality status", font=F_BOLD)
put(dc, f"F{last_dc + 2}", f'=IF(COUNTIF(F5:F{last_dc},"FAIL")=0,"PASS","FAIL")', font=F_BOLD)
name("DataCheckStatus", "Data_Checks", f"$F${last_dc + 2}")
status_cf(dc, f"F5:F{last_dc + 2}")
widths(dc, {"A": 5, "B": 52, "C": 20, "D": 10, "E": 10, "F": 12, "G": 80})
dc.freeze_panes = "A5"


# ============================================================================= AP / AR summaries (Modules 2 & 3)
def ageing_summary(sheet, label, doc_tbl, master_tbl, id_col, name_col, extra_col, alloc_label,
                   billed_formula, alloc_formula, n_parties, key_col_in_doc, party_label):
    ws = wb.create_sheet(sheet)
    title(ws, f"{label}", None)
    put(ws, "A2", f'="As at "&TEXT(ReportDate,"dd-mmm-yyyy")&"  |  amounts in INR incl. GST"', font=F_SUB)

    section(ws, "A4", "Headline figures", 6)
    kpis = [
        ("Total billed", f"SUMPRODUCT({doc_tbl}[Total]*({doc_tbl}[{'Include' if doc_tbl == 'Sales_Invoices' else 'DupCount'}]{'=1' if doc_tbl == 'Sales_Invoices' else '>0'}))"),
        (f"Total {alloc_label.lower()}", f"SUM({doc_tbl}[{alloc_label}])"),
        ("Total outstanding", f"SUM({doc_tbl}[Outstanding])"),
        ("Overdue (1+ days)", f"SUM({doc_tbl}[Age_1_30])+SUM({doc_tbl}[Age_31_60])+SUM({doc_tbl}[Age_61_90])+SUM({doc_tbl}[Age_90Plus])"),
        ("Overdue % of outstanding", "IFERROR(B8/B7,0)"),
    ]
    for i, (lab, f) in enumerate(kpis, start=5):
        put(ws, f"A{i}", lab)
        put(ws, f"B{i}", "=" + f, fmt=PCT if "%" in lab else AMT0, font=F_BOLD)

    section(ws, "A11", "Ageing analysis", 6)
    hdr(ws, 12, 1, ["Bucket", "Outstanding", "% of total", "No. of documents"])
    buckets = [("Not due", "NotDue"), ("1-30", "Age_1_30"), ("31-60", "Age_31_60"), ("61-90", "Age_61_90"), ("90+", "Age_90Plus")]
    for i, (lab, col) in enumerate(buckets, start=13):
        put(ws, f"A{i}", lab)
        put(ws, f"B{i}", f"=SUM({doc_tbl}[{col}])", fmt=AMT0)
        put(ws, f"C{i}", f"=IFERROR(B{i}/$B$18,0)", fmt=PCT)
        put(ws, f"D{i}", f'=COUNTIF({doc_tbl}[AgeingBucket],A{i})', fmt=INT_F)
    put(ws, "A18", "Total", font=F_BOLD)
    for col, fmt in (("B", AMT0), ("C", PCT), ("D", INT_F)):
        put(ws, f"{col}18", f"=SUM({col}13:{col}17)", fmt=fmt, font=F_BOLD, border=B_TOTAL)
    put(ws, "A19", "Check: buckets = total outstanding")
    put(ws, "B19", f'=IF(ABS(B18-SUM({doc_tbl}[Outstanding]))<0.01,"PASS","FAIL")')
    status_cf(ws, "B19")

    start = 22
    section(ws, f"A{start - 1}", f"{party_label}-wise outstanding and ageing", 15)
    cols = ["#", f"{party_label}ID", f"{party_label} name", extra_col, "Billed", alloc_label, "Outstanding",
            "Not due", "1-30", "31-60", "61-90", "90+", "Overdue", "Max days overdue", "Rank key"]
    hdr(ws, start, 1, cols)
    for k in range(1, n_parties + 1):
        r = start + k
        put(ws, f"A{r}", k)
        put(ws, f"B{r}", f"=INDEX({master_tbl}[{id_col}],A{r})")
        put(ws, f"C{r}", f"=INDEX({master_tbl}[{name_col}],A{r})")
        put(ws, f"D{r}", f"=INDEX({master_tbl}[{extra_col}],A{r})")
        put(ws, f"E{r}", "=" + billed_formula.format(r=r), fmt=AMT0)
        put(ws, f"F{r}", "=" + alloc_formula.format(r=r), fmt=AMT0)
        put(ws, f"G{r}", f"=SUMIFS({doc_tbl}[Outstanding],{doc_tbl}[{key_col_in_doc}],B{r})", fmt=AMT0)
        for j, (_, col) in enumerate(buckets):
            cl = get_column_letter(8 + j)
            put(ws, f"{cl}{r}", f"=SUMIFS({doc_tbl}[{col}],{doc_tbl}[{key_col_in_doc}],B{r})", fmt=AMT0)
        put(ws, f"M{r}", f"=SUM(I{r}:L{r})", fmt=AMT0)
        put(ws, f"N{r}", f"=SUMPRODUCT(MAX(({doc_tbl}[{key_col_in_doc}]=B{r})*{doc_tbl}[OverdueDays]))", fmt=INT_F)
        put(ws, f"O{r}", f"=M{r}+A{r}/1000000", fmt="0.000000", font=Font(color="A6A6A6"))
    tot = start + n_parties + 1
    put(ws, f"C{tot}", "Total", font=F_BOLD)
    for cl in "EFGHIJKLM":
        put(ws, f"{cl}{tot}", f"=SUM({cl}{start + 1}:{cl}{tot - 1})", fmt=AMT0, font=F_BOLD, border=B_TOTAL)
    put(ws, f"C{tot + 1}", "Check: party total = ledger total")
    put(ws, f"G{tot + 1}", f'=IF(ABS(G{tot}-SUM({doc_tbl}[Outstanding]))<0.01,"PASS","FAIL")')
    status_cf(ws, f"G{tot + 1}")

    # Top 5 overdue
    section(ws, "G4", f"Top 5 overdue {party_label.lower()}s", 6)
    hdr(ws, 5, 7, ["Rank", f"{party_label}", "Overdue", "Max days", "% of overdue"])
    rk = f"$O${start + 1}:$O${tot - 1}"
    for k in range(1, 6):
        r = 5 + k
        put(ws, f"G{r}", k)
        m = f"MATCH(LARGE({rk},G{r}),{rk},0)"
        put(ws, f"H{r}", f'=IF(LARGE({rk},G{r})<1,"",INDEX($C${start + 1}:$C${tot - 1},{m}))')
        put(ws, f"I{r}", f'=IF(H{r}="","",INDEX($M${start + 1}:$M${tot - 1},{m}))', fmt=AMT0)
        put(ws, f"J{r}", f'=IF(H{r}="","",INDEX($N${start + 1}:$N${tot - 1},{m}))', fmt=INT_F)
        put(ws, f"K{r}", f'=IF(H{r}="","",IFERROR(I{r}/$B$8,0))', fmt=PCT)
    widths(ws, {"A": 26, "B": 16, "C": 34, "D": 22, "E": 15, "F": 15, "G": 15, "H": 30, "I": 14,
                "J": 12, "K": 13, "L": 13, "M": 14, "N": 12, "O": 10})
    ws.column_dimensions["O"].hidden = False
    ws.sheet_properties.tabColor = "70AD47"
    return ws, tot


ap_ws, ap_tot = ageing_summary(
    "AP_Summary", "Module 2 — Accounts Payable (AP)", "Vendor_Invoices", "Vendor_Master", "VendorID", "VendorName",
    "Category", "Paid",
    "SUMIFS(Vendor_Invoices[Total],Vendor_Invoices[VendorID],B{r})",
    "SUMIFS(Vendor_Payments[Amount],Vendor_Payments[VendorID],B{r})", 15, "VendorID", "Vendor")

ar_ws, ar_tot = ageing_summary(
    "AR_Summary", "Module 3 — Accounts Receivable (AR)", "Sales_Invoices", "Customer_Master", "CustomerID", "CustomerName",
    "Segment", "Received",
    "SUMIFS(Sales_Invoices[Total],Sales_Invoices[CustomerID],B{r},Sales_Invoices[Include],1)",
    "SUMIFS(Customer_Receipts[Amount],Customer_Receipts[CustomerID],B{r})", 18, "CustomerID", "Customer")
# AR segment summary
seg_r = ar_tot + 4
section(ar_ws, f"A{seg_r}", "Segment summary", 6)
hdr(ar_ws, seg_r + 1, 1, ["Segment", "Billed", "Outstanding", "Overdue", "Overdue %"])
for i, seg in enumerate(["Wholesale", "Franchise Store", "Corporate", "Marketplace Partner"], start=seg_r + 2):
    put(ar_ws, f"A{i}", seg)
    put(ar_ws, f"B{i}", f"=SUMIFS(Sales_Invoices[Total],Sales_Invoices[Segment],A{i},Sales_Invoices[Include],1)", fmt=AMT0)
    put(ar_ws, f"C{i}", f"=SUMIFS(Sales_Invoices[Outstanding],Sales_Invoices[Segment],A{i})", fmt=AMT0)
    put(ar_ws, f"D{i}", f"=C{i}-SUMIFS(Sales_Invoices[NotDue],Sales_Invoices[Segment],A{i})", fmt=AMT0)
    put(ar_ws, f"E{i}", f"=IFERROR(D{i}/C{i},0)", fmt=PCT)
put(ar_ws, f"A{seg_r + 6}", "Total", font=F_BOLD)
for cl in "BCD":
    put(ar_ws, f"{cl}{seg_r + 6}", f"=SUM({cl}{seg_r + 2}:{cl}{seg_r + 5})", fmt=AMT0, font=F_BOLD, border=B_TOTAL)
put(ar_ws, f"E{seg_r + 6}", f"=IFERROR(D{seg_r + 6}/C{seg_r + 6},0)", fmt=PCT, font=F_BOLD, border=B_TOTAL)

# ============================================================================= Bank reconciliation (Module 4)
br = wb.create_sheet("Bank_Reconciliation")
title(br, "Module 4 — Bank Reconciliation Statement")
put(br, "A2", '="As at "&TEXT(ReportDate,"dd-mmm-yyyy")&"  |  matched on Reference + amount, date tolerance "&DateTolerance&" days  |  source data unchanged"', font=F_SUB)
section(br, "A4", "Reconciliation statement", 3)
REC = [
    (5, "Balance as per bank statement", '=OpeningBank+SUMIFS(Bank_Statement[Credit],Bank_Statement[Date],"<="&ReportDate)-SUMIFS(Bank_Statement[Debit],Bank_Statement[Date],"<="&ReportDate)', True),
    (6, "Add: deposits in transit (in books, not yet credited by bank)", '=SUMIFS(Cashbook[Debit],Cashbook[MatchStatus],"Deposit in transit")', False),
    (7, "Less: outstanding cheques (issued, not yet presented)", '=-SUMIFS(Cashbook[Credit],Cashbook[MatchStatus],"Outstanding cheque")', False),
    (8, "Adjusted bank balance", "=SUM(B5:B7)", True),
    (10, "Balance as per cashbook", "=OpeningCash+SUM(Cashbook[Debit])-SUM(Cashbook[Credit])", True),
    (11, "Less: bank charges not recorded in books", '=-SUMIFS(Bank_Statement[Debit],Bank_Statement[MatchStatus],"Bank charges not in books")', False),
    (12, "Less: direct debits not recorded in books", '=-SUMIFS(Bank_Statement[Debit],Bank_Statement[MatchStatus],"Direct debit not in books")', False),
    (13, "Add: direct credits not recorded in books", '=SUMIFS(Bank_Statement[Credit],Bank_Statement[MatchStatus],"Direct credit not in books")', False),
    (14, "Add/(less): correction of cashbook errors (amount mismatch)", '=-SUMIFS(Cashbook[AmountDiff],Cashbook[MatchStatus],"Amount mismatch")', False),
    (15, "Adjusted cashbook balance", "=SUM(B10:B14)", True),
    (17, "Difference (adjusted bank − adjusted cashbook)", "=ROUND(B8-B15,2)", True),
]
for r, lab, f, bold in REC:
    put(br, f"A{r}", lab, font=F_BOLD if bold else None)
    put(br, f"B{r}", f, fmt=AMT, font=F_BOLD if bold else None, border=B_TOTAL if r in (8, 15) else None)
put(br, "A18", "Reconciliation status", font=F_BOLD)
put(br, "B18", '=IF(ABS(B17)<0.01,"RECONCILED","NOT RECONCILED")', font=F_BOLD)
status_cf(br, "B18")
name("BankRecStatus", "Bank_Reconciliation", "$B$18")
put(br, "A19", "Unmatched items older than the tolerance (should be 0)")
put(br, "B19", '=COUNTIF(Cashbook[MatchStatus],"Unmatched - investigate")+COUNTIF(Cashbook[MatchStatus],"Date outside tolerance")', fmt=INT_F)

section(br, "D4", "Matching summary", 4)
hdr(br, 5, 4, ["Side", "Match status", "Count", "Amount (net)"])
STAT = [("Cashbook", s) for s in ["Matched", "Matched - timing difference", "Deposit in transit", "Outstanding cheque",
                                  "Amount mismatch", "Date outside tolerance", "Unmatched - investigate"]] + \
       [("Bank statement", s) for s in ["Matched", "Bank charges not in books", "Direct debit not in books",
                                        "Direct credit not in books", "Amount mismatch"]]
for i, (side, s) in enumerate(STAT, start=6):
    tbl = "Cashbook" if side == "Cashbook" else "Bank_Statement"
    put(br, f"D{i}", side)
    put(br, f"E{i}", s)
    put(br, f"F{i}", f'=COUNTIF({tbl}[MatchStatus],E{i})', fmt=INT_F)
    put(br, f"G{i}", f'=SUMIFS({tbl}[NetFlow],{tbl}[MatchStatus],E{i})', fmt=AMT)
end_stat = 5 + len(STAT)
put(br, f"E{end_stat + 1}", "Check: all cashbook rows classified")
put(br, f"F{end_stat + 1}", f'=IF(SUM(F6:F12)=ROWS(Cashbook[Reference]),"PASS","FAIL")')
put(br, f"E{end_stat + 2}", "Check: all bank rows classified")
put(br, f"F{end_stat + 2}", f'=IF(SUM(F13:F{end_stat})=ROWS(Bank_Statement[Reference]),"PASS","FAIL")')
status_cf(br, f"F{end_stat + 1}:F{end_stat + 2}")

# Exception register
ex0 = 23
section(br, f"A{ex0 - 1}", "Reconciling items / exception register (auto-listed)", 8)
hdr(br, ex0, 1, ["#", "Side", "Date", "Reference", "Description", "Amount (net)", "Match status", "Treatment"])
put(br, "J22", "Total exceptions:")
put(br, "K22", "=COUNTIF(Cashbook[IsException],1)+COUNTIF(Bank_Statement[IsException],1)", fmt=INT_F)
for k in range(1, 16):
    r = ex0 + k
    put(br, f"A{r}", k)
    put(br, f"B{r}", f'=IF(A{r}>$K$22,"",IF(A{r}<=COUNTIF(Cashbook[IsException],1),"Cashbook","Bank statement"))')
    for col, field, fmt in (("C", "Date", DATE_F), ("D", "Reference", None), ("E", "Description", None),
                            ("F", "NetFlow", AMT), ("G", "MatchStatus", None)):
        put(br, f"{col}{r}",
            f'=IF(B{r}="","",IF(B{r}="Cashbook",INDEX(Cashbook[{field}],MATCH(A{r},Cashbook[ExceptionNo],0)),'
            f'INDEX(Bank_Statement[{field}],MATCH(A{r},Bank_Statement[ExceptionNo],0))))', fmt=fmt)
    put(br, f"H{r}", f'=IF(G{r}="","",IFERROR(INDEX($K$41:$K$48,MATCH(G{r},$J$41:$J$48,0)),""))')
# Treatment map
section(br, "J40", "Treatment map (status → action)", 2)
TREAT = [
    ("Deposit in transit", "Timing: add to bank balance; bank will credit it in April. No book entry."),
    ("Outstanding cheque", "Timing: deduct from bank balance; cheque not yet presented. No book entry."),
    ("Amount mismatch", "Book error (digit transposition): pass a correcting entry in the cashbook."),
    ("Bank charges not in books", "Record bank charges in the books (expense + GST input)."),
    ("Direct debit not in books", "Verify the mandate, then record the payment in the books."),
    ("Direct credit not in books", "Identify the payer, then record the receipt."),
    ("Unmatched - investigate", "No bank entry after tolerance period: investigate."),
    ("Date outside tolerance", "Same reference but date gap above tolerance: review."),
]
for i, (s, t) in enumerate(TREAT, start=41):
    put(br, f"J{i}", s)
    put(br, f"K{i}", t, font=F_SUB)
widths(br, {"A": 58, "B": 18, "C": 13, "D": 18, "E": 52, "F": 15, "G": 26, "H": 70, "J": 26, "K": 70})
br.sheet_properties.tabColor = "70AD47"

# ============================================================================= Expense analysis (Module 5)
ea = wb.create_sheet("Expense_Analysis")
title(ea, "Module 5 — Expense Management", "Amounts exclude GST (input GST is recoverable, not a cost).")
exp_cats = ["Salaries & Wages", "Rent", "Utilities", "Software Subscriptions", "Digital Advertising",
            "Travel & Conveyance", "Recruitment", "Professional Fees", "Bank Charges", "Store Expansion",
            "Finance Cost - Loan Interest"]
assert set(exp_cats) == {r["Category"] for r in expense_rows}, "expense category list out of date"
section(ea, "A4", "A. Expenses by month and category (Expenses table)", 14)
hdr(ea, 5, 1, ["Month"] + exp_cats + ["Total"])
for i in range(12):
    r = 6 + i
    put(ea, f"A{r}", "=FYStart" if i == 0 else f"=EDATE(A{r - 1},1)", fmt=MON_F)
    for j in range(len(exp_cats)):
        cl = get_column_letter(2 + j)
        put(ea, f"{cl}{r}", f"=SUMIFS(Expenses[Amount],Expenses[Month],$A{r},Expenses[Category],{cl}$5)", fmt=AMT0)
    tc = get_column_letter(2 + len(exp_cats))
    put(ea, f"{tc}{r}", f"=SUM(B{r}:{get_column_letter(1 + len(exp_cats))}{r})", fmt=AMT0, font=F_BOLD)
put(ea, "A18", "FY Total", font=F_BOLD)
put(ea, "A19", "% of total")
for j in range(len(exp_cats) + 1):
    cl = get_column_letter(2 + j)
    put(ea, f"{cl}18", f"=SUM({cl}6:{cl}17)", fmt=AMT0, font=F_BOLD, border=B_TOTAL)
    put(ea, f"{cl}19", f"=IFERROR({cl}18/${get_column_letter(2 + len(exp_cats))}$18,0)", fmt=PCT)
tcol = get_column_letter(2 + len(exp_cats))
put(ea, "A20", "Check: = SUM(Expenses[Amount])")
put(ea, f"{tcol}20", f'=IF(ABS({tcol}18-SUM(Expenses[Amount]))<0.01,"PASS","FAIL")')
status_cf(ea, f"{tcol}20")

section(ea, "A23", "B. Total cost charged by department and month (Expenses + vendor bills, net of GST)", 14)
hdr(ea, 24, 1, ["Department", "Name"] + [""] * 12 + ["FY Total"])
for i in range(12):
    cl = get_column_letter(3 + i)
    put(ea, f"{cl}24", f"=$A$6" if i == 0 else f"=EDATE({get_column_letter(2 + i)}24,1)", fmt=MON_F,
        font=F_HDR, fill=FILL_SRC)
for k in range(6):
    r = 25 + k
    put(ea, f"A{r}", f"=INDEX(Department_Master[DepartmentID],{k + 1})")
    put(ea, f"B{r}", f"=INDEX(Department_Master[DepartmentName],{k + 1})")
    for i in range(12):
        cl = get_column_letter(3 + i)
        put(ea, f"{cl}{r}", f"=SUMIFS(Expenses[Amount],Expenses[DepartmentID],$A{r},Expenses[Month],{cl}$24)"
                            f"+SUMIFS(Vendor_Invoices[NetAmount],Vendor_Invoices[DepartmentID],$A{r},Vendor_Invoices[Month],{cl}$24)", fmt=AMT0)
    put(ea, f"O{r}", f"=SUM(C{r}:N{r})", fmt=AMT0, font=F_BOLD)
put(ea, "B31", "Total", font=F_BOLD)
for i in range(13):
    cl = get_column_letter(3 + i)
    put(ea, f"{cl}31", f"=SUM({cl}25:{cl}30)", fmt=AMT0, font=F_BOLD, border=B_TOTAL)
put(ea, "B32", "Check: = all expenses + all bills (net)")
put(ea, "O32", '=IF(ABS(O31-SUM(Expenses[Amount])-SUM(Vendor_Invoices[NetAmount]))<0.01,"PASS","FAIL")')
status_cf(ea, "O32")

section(ea, "A35", "C. Vendor bills by category and month (net of GST)", 14)
bill_cats = ["Inventory Purchase", "Freight & Logistics", "Packaging", "Marketing Services", "IT Services"]
hdr(ea, 36, 1, ["Category", ""] + [""] * 12 + ["FY Total"])
for i in range(12):
    cl = get_column_letter(3 + i)
    put(ea, f"{cl}36", f"={cl}24", fmt=MON_F, font=F_HDR, fill=FILL_SRC)
for k, cat in enumerate(bill_cats):
    r = 37 + k
    put(ea, f"A{r}", cat)
    put(ea, f"B{r}", "COGS" if cat == "Inventory Purchase" else "Opex", font=F_SUB)
    for i in range(12):
        cl = get_column_letter(3 + i)
        put(ea, f"{cl}{r}", f"=SUMIFS(Vendor_Invoices[NetAmount],Vendor_Invoices[Category],$A{r},Vendor_Invoices[Month],{cl}$36)", fmt=AMT0)
    put(ea, f"O{r}", f"=SUM(C{r}:N{r})", fmt=AMT0, font=F_BOLD)
put(ea, "A42", "Total", font=F_BOLD)
for i in range(13):
    cl = get_column_letter(3 + i)
    put(ea, f"{cl}42", f"=SUM({cl}37:{cl}41)", fmt=AMT0, font=F_BOLD, border=B_TOTAL)
widths(ea, {"A": 24, "B": 24})
for j in range(3, 16):
    ea.column_dimensions[get_column_letter(j)].width = 14
ea.freeze_panes = "B6"
ea.sheet_properties.tabColor = "70AD47"

# ============================================================================= P&L (Module 6)
pl = wb.create_sheet("PnL")
title(pl, "Module 6 — Profit & Loss Statement (FY 2025-26)",
      "Revenue and costs exclude GST. Duplicate invoice excluded. Tax = PBT x TaxRate (provision).")
hdr(pl, 4, 1, ["Line item", "Source"])
for i, cl in enumerate(MONTH_COLS):
    put(pl, f"{cl}4", "=FYStart" if i == 0 else f"=EDATE({MONTH_COLS[i - 1]}4,1)", fmt=MON_F, font=F_HDR, fill=FILL_SRC)
put(pl, f"{FY_COL}4", "FY 2025-26", font=F_HDR, fill=FILL_SRC)

PL = {}  # label -> row
row = 5


def pl_row(label, src, monthly, fmt=AMT0, bold=False, border=None, fy="sum", fill=None):
    global row
    PL[label] = row
    put(pl, f"A{row}", label, font=F_BOLD if bold else None, fill=fill)
    put(pl, f"B{row}", src, font=F_SUB, fill=fill)
    for cl in MONTH_COLS:
        put(pl, f"{cl}{row}", "=" + monthly(cl, row), fmt=fmt, font=F_BOLD if bold else None, border=border, fill=fill)
    fyf = f"=SUM(C{row}:N{row})" if fy == "sum" else "=" + fy(row)
    put(pl, f"{FY_COL}{row}", fyf, fmt=fmt, font=F_BOLD, border=border, fill=fill)
    row += 1


pl_row("Revenue", "Sales_Invoices[NetAmount]",
       lambda c, r: f"SUMIFS(Sales_Invoices[NetAmount],Sales_Invoices[Month],{c}$4,Sales_Invoices[Include],1)", bold=True)
pl_row("Cost of goods sold (COGS)", "Bills: Inventory Purchase",
       lambda c, r: f'SUMIFS(Vendor_Invoices[NetAmount],Vendor_Invoices[Month],{c}$4,Vendor_Invoices[Category],"Inventory Purchase")')
rv, cg = PL["Revenue"], PL["Cost of goods sold (COGS)"]
pl_row("Gross profit", "Revenue − COGS", lambda c, r: f"{c}{rv}-{c}{cg}", bold=True, border=B_TOP, fill=FILL_TOTAL)
gp = PL["Gross profit"]
pl_row("Gross margin %", "GP ÷ Revenue", lambda c, r: f"IFERROR({c}{gp}/{c}{rv},0)", fmt=PCT,
       fy=lambda r: f"IFERROR({FY_COL}{gp}/{FY_COL}{rv},0)")
row += 1
put(pl, f"A{row}", "Operating expenses", font=F_BOLD)
row += 1
opex_first = row
for cat in ["Freight & Logistics", "Packaging", "Marketing Services", "IT Services"]:
    pl_row(cat, "Vendor bill", lambda c, r: f"SUMIFS(Vendor_Invoices[NetAmount],Vendor_Invoices[Month],{c}$4,Vendor_Invoices[Category],$A{r})")
for cat in exp_cats[:-1]:
    pl_row(cat, "Expense", lambda c, r: f"SUMIFS(Expenses[Amount],Expenses[Month],{c}$4,Expenses[Category],$A{r})")
opex_last = row - 1
pl_row("Total operating expenses", "Sum of above", lambda c, r: f"SUM({c}{opex_first}:{c}{opex_last})", bold=True, border=B_TOP)
tox = PL["Total operating expenses"]
row += 1
pl_row("Operating profit (EBIT)", "GP − Opex", lambda c, r: f"{c}{gp}-{c}{tox}", bold=True, fill=FILL_TOTAL)
op = PL["Operating profit (EBIT)"]
pl_row("Operating margin %", "EBIT ÷ Revenue", lambda c, r: f"IFERROR({c}{op}/{c}{rv},0)", fmt=PCT,
       fy=lambda r: f"IFERROR({FY_COL}{op}/{FY_COL}{rv},0)")
pl_row("Finance costs", "Expense: loan interest",
       lambda c, r: f'SUMIFS(Expenses[Amount],Expenses[Month],{c}$4,Expenses[Category],"Finance Cost - Loan Interest")')
fc = PL["Finance costs"]
pl_row("Profit before tax (PBT)", "EBIT − finance costs", lambda c, r: f"{c}{op}-{c}{fc}", bold=True, border=B_TOP, fill=FILL_TOTAL)
pbt = PL["Profit before tax (PBT)"]
pl_row("Tax provision", "PBT × TaxRate", lambda c, r: f"{c}{pbt}*TaxRate")
tx = PL["Tax provision"]
pl_row("Net profit (PAT)", "PBT − tax", lambda c, r: f"{c}{pbt}-{c}{tx}", bold=True, border=B_TOTAL, fill=FILL_TOTAL)
npr = PL["Net profit (PAT)"]
pl_row("Net margin %", "PAT ÷ Revenue", lambda c, r: f"IFERROR({c}{npr}/{c}{rv},0)", fmt=PCT,
       fy=lambda r: f"IFERROR({FY_COL}{npr}/{FY_COL}{rv},0)")
row += 1
put(pl, f"A{row}", "Checks", font=F_BOLD)
CHK_PL = [
    ("Revenue = unique invoices' net amount", f'=IF(ABS({FY_COL}{rv}-SUMPRODUCT(Sales_Invoices[NetAmount]*Sales_Invoices[Include]))<0.01,"PASS","FAIL")'),
    ("All costs captured (COGS + opex + finance = all bills + all expenses)",
     f'=IF(ABS({FY_COL}{cg}+{FY_COL}{tox}+{FY_COL}{fc}-SUM(Vendor_Invoices[NetAmount])-SUM(Expenses[Amount]))<0.01,"PASS","FAIL")'),
    ("Net profit = PBT × (1 − TaxRate)", f'=IF(ABS({FY_COL}{npr}-{FY_COL}{pbt}*(1-TaxRate))<0.01,"PASS","FAIL")'),
]
for lab, f in CHK_PL:
    row += 1
    put(pl, f"A{row}", lab)
    put(pl, f"{FY_COL}{row}", f)
    status_cf(pl, f"{FY_COL}{row}")
widths(pl, {"A": 40, "B": 26, FY_COL: 16})
for cl in MONTH_COLS:
    pl.column_dimensions[cl].width = 13
pl.freeze_panes = "C5"
pl.sheet_properties.tabColor = "70AD47"
for nm, r in (("FY_Revenue", rv), ("FY_GrossProfit", gp), ("FY_OperatingProfit", op), ("FY_PBT", pbt), ("FY_NetProfit", npr)):
    name(nm, "PnL", f"${FY_COL}${r}")

# ============================================================================= Budget vs Actual (Module 7)
bv = wb.create_sheet("Budget_vs_Actual")
title(bv, "Module 7 — Budget vs Actual",
      "Variance = Actual − Budget. Revenue above budget is favourable; expense above budget is unfavourable. Zero budget → 'n.a.'.")
COMMENT_REV = ('IF(B{r}=0,IF(C{r}=0,"No budget, no activity","Unbudgeted revenue"),IF(ABS(D{r}/B{r})<=VarThreshold,'
               '"Within ±"&TEXT(VarThreshold,"0%")&" tolerance",IF(D{r}>0,"Ahead of budget by "&TEXT(D{r}/B{r},"0.0%")&" – review drivers",'
               '"Behind budget by "&TEXT(-D{r}/B{r},"0.0%")&" – review sales pipeline")))')
COMMENT_EXP = ('IF({b}{r}=0,IF({a}{r}=0,"No budget, no activity","Unbudgeted spend – needs approval / re-forecast"),'
               'IF(ABS({v}{r}/{b}{r})<=VarThreshold,"Within ±"&TEXT(VarThreshold,"0%")&" tolerance",'
               'IF({v}{r}>0,"Overspent by "&TEXT({v}{r}/{b}{r},"0.0%")&" – investigate","Underspent by "&TEXT(-{v}{r}/{b}{r},"0.0%")&" – check timing / savings")))')
section(bv, "A4", "A. Revenue — monthly", 7)
hdr(bv, 5, 1, ["Month", "Budget", "Actual", "Variance", "Variance %", "Favourable / Unfavourable", "Comment"])
for i in range(12):
    r = 6 + i
    put(bv, f"A{r}", "=FYStart" if i == 0 else f"=EDATE(A{r - 1},1)", fmt=MON_F)
    put(bv, f"B{r}", f"=SUMIFS(Monthly_Budget[RevenueBudget],Monthly_Budget[Month],A{r})", fmt=AMT0)
    put(bv, f"C{r}", f"=SUMIFS(Monthly_Budget[ActualRevenue],Monthly_Budget[Month],A{r})", fmt=AMT0)
    put(bv, f"D{r}", f"=C{r}-B{r}", fmt=AMT0)
    put(bv, f"E{r}", f'=IF(B{r}=0,"n.a.",D{r}/B{r})', fmt=PCT)
    put(bv, f"F{r}", f'=IF(B{r}=0,"n.a.",IF(D{r}>=0,"Favourable","Unfavourable"))')
    put(bv, f"G{r}", "=" + COMMENT_REV.format(r=r), font=F_SUB)
put(bv, "A18", "FY Total", font=F_BOLD)
for cl in "BCD":
    put(bv, f"{cl}18", f"=SUM({cl}6:{cl}17)", fmt=AMT0, font=F_BOLD, border=B_TOTAL)
put(bv, "E18", '=IF(B18=0,"n.a.",D18/B18)', fmt=PCT, font=F_BOLD, border=B_TOTAL)
put(bv, "F18", '=IF(B18=0,"n.a.",IF(D18>=0,"Favourable","Unfavourable"))', font=F_BOLD)
put(bv, "G18", "=" + COMMENT_REV.format(r=18), font=F_SUB)
fu_cf(bv, "F6:F18")
name("FY_RevVarPct", "Budget_vs_Actual", "$E$18")

section(bv, "A21", "B. Expenses — department-wise, full year (net of GST, incl. COGS for Operations)", 8)
hdr(bv, 22, 1, ["Dept", "Department", "Budget", "Actual", "Variance", "Variance %", "Favourable / Unfavourable", "Comment"])
for k in range(6):
    r = 23 + k
    put(bv, f"A{r}", f"=INDEX(Department_Master[DepartmentID],{k + 1})")
    put(bv, f"B{r}", f"=INDEX(Department_Master[DepartmentName],{k + 1})")
    put(bv, f"C{r}", f"=SUMIFS(Monthly_Budget[ExpenseBudget],Monthly_Budget[DepartmentID],A{r})", fmt=AMT0)
    put(bv, f"D{r}", f"=SUMIFS(Monthly_Budget[ActualExpense],Monthly_Budget[DepartmentID],A{r})", fmt=AMT0)
    put(bv, f"E{r}", f"=D{r}-C{r}", fmt=AMT0)
    put(bv, f"F{r}", f'=IF(C{r}=0,"n.a.",E{r}/C{r})', fmt=PCT)
    put(bv, f"G{r}", f'=IF(C{r}=0,IF(D{r}>0,"Unbudgeted spend","n.a."),IF(E{r}<=0,"Favourable","Unfavourable"))')
    put(bv, f"H{r}", "=" + COMMENT_EXP.format(b="C", a="D", v="E", r=r), font=F_SUB)
put(bv, "B29", "Total", font=F_BOLD)
for cl in "CDE":
    put(bv, f"{cl}29", f"=SUM({cl}23:{cl}28)", fmt=AMT0, font=F_BOLD, border=B_TOTAL)
put(bv, "F29", '=IF(C29=0,"n.a.",E29/C29)', fmt=PCT, font=F_BOLD, border=B_TOTAL)
put(bv, "G29", '=IF(C29=0,"n.a.",IF(E29<=0,"Favourable","Unfavourable"))', font=F_BOLD)
put(bv, "H29", "=" + COMMENT_EXP.format(b="C", a="D", v="E", r=29), font=F_SUB)
fu_cf(bv, "G23:G29")
name("FY_ExpVarPct", "Budget_vs_Actual", "$F$29")
put(bv, "B30", "Check: actual = P&L COGS + opex + finance cost")
put(bv, "D30", f"=IF(ABS(D29-PnL!{FY_COL}{cg}-PnL!{FY_COL}{tox}-PnL!{FY_COL}{fc})<0.01,\"PASS\",\"FAIL\")")
status_cf(bv, "D30")

section(bv, "A33", "C. Expense variance by department and month (Actual − Budget; positive = overspend)", 15)
hdr(bv, 34, 1, ["Dept", "Department"] + [""] * 12 + ["FY"])
for i in range(12):
    cl = get_column_letter(3 + i)
    put(bv, f"{cl}34", f"=A{6 + i}", fmt=MON_F, font=F_HDR, fill=FILL_SRC)
for k in range(6):
    r = 35 + k
    put(bv, f"A{r}", f"=A{23 + k}")
    put(bv, f"B{r}", f"=B{23 + k}")
    for i in range(12):
        cl = get_column_letter(3 + i)
        put(bv, f"{cl}{r}", f"=SUMIFS(Monthly_Budget[ExpVariance],Monthly_Budget[DepartmentID],$A{r},Monthly_Budget[Month],{cl}$34)", fmt=AMT0)
    put(bv, f"O{r}", f"=SUM(C{r}:N{r})", fmt=AMT0, font=F_BOLD)
bv.conditional_formatting.add("C35:N40", CellIsRule(operator="greaterThan", formula=["0"], fill=PatternFill("solid", fgColor="FCE4D6")))
bv.conditional_formatting.add("C35:N40", CellIsRule(operator="lessThan", formula=["0"], fill=PatternFill("solid", fgColor="E2EFDA")))
widths(bv, {"A": 12, "B": 26, "C": 15, "D": 15, "E": 15, "F": 22, "G": 24, "H": 60})
for j in range(9, 16):
    bv.column_dimensions[get_column_letter(j)].width = 13
bv.sheet_properties.tabColor = "70AD47"

# ============================================================================= Cash flow (Module 8)
cf = wb.create_sheet("Cash_Flow")
title(cf, "Module 8 — Cash Flow (direct method, from the Cashbook)",
      "Closing cash = opening cash + inflows − outflows. Cashbook is the company's record of the bank account.")
hdr(cf, 4, 1, ["Line item", "Cashbook TxnType"])
for i, cl in enumerate(MONTH_COLS):
    put(cf, f"{cl}4", "=FYStart" if i == 0 else f"=EDATE({MONTH_COLS[i - 1]}4,1)", fmt=MON_F, font=F_HDR, fill=FILL_SRC)
put(cf, f"{FY_COL}4", "FY 2025-26", font=F_HDR, fill=FILL_SRC)


def cf_line(r, label, ttype, monthly, fy=None, bold=False, border=None, fmt=AMT0, fill=None):
    put(cf, f"A{r}", label, font=F_BOLD if bold else None, fill=fill)
    if ttype:
        put(cf, f"B{r}", ttype, font=F_SUB, fill=fill)
    for i, cl in enumerate(MONTH_COLS):
        put(cf, f"{cl}{r}", "=" + monthly(cl, i), fmt=fmt, font=F_BOLD if bold else None, border=border, fill=fill)
    put(cf, f"{FY_COL}{r}", "=" + (fy or f"SUM(C{r}:N{r})"), fmt=fmt, font=F_BOLD, border=border, fill=fill)


cf_line(5, "Opening cash balance", None, lambda c, i: "OpeningCash" if i == 0 else f"{MONTH_COLS[i - 1]}17", fy="C5", bold=True, fill=FILL_TOTAL)
put(cf, "A7", "Cash inflows", font=F_BOLD)
cf_line(8, "Collections from customers", "Customer Receipt",
        lambda c, i: f"SUMIFS(Cashbook[Debit],Cashbook[Month],{c}$4,Cashbook[TxnType],$B8)")
cf_line(9, "Total inflows", None, lambda c, i: f"SUM({c}8:{c}8)", bold=True, border=B_TOP)
put(cf, "A11", "Cash outflows", font=F_BOLD)
cf_line(12, "Payments to suppliers", "Vendor Payment",
        lambda c, i: f"SUMIFS(Cashbook[Credit],Cashbook[Month],{c}$4,Cashbook[TxnType],$B12)")
cf_line(13, "Operating expenses & interest paid", "Expense Payment",
        lambda c, i: f"SUMIFS(Cashbook[Credit],Cashbook[Month],{c}$4,Cashbook[TxnType],$B13)")
cf_line(14, "GST paid to government", "GST Payment",
        lambda c, i: f"SUMIFS(Cashbook[Credit],Cashbook[Month],{c}$4,Cashbook[TxnType],$B14)")
cf_line(15, "Total outflows", None, lambda c, i: f"SUM({c}12:{c}14)", bold=True, border=B_TOP)
cf_line(16, "Net cash movement", None, lambda c, i: f"{c}9-{c}15", bold=True)
cf_line(17, "Closing cash balance (book)", None, lambda c, i: f"{c}5+{c}16", fy="N17", bold=True, border=B_TOTAL, fill=FILL_TOTAL)
cf_line(19, "Check: opening + inflows − outflows − closing", None, lambda c, i: f"ROUND({c}5+{c}9-{c}15-{c}17,2)",
        fy=f"ROUND(O5+O9-O15-O17,2)")
cf_line(21, "Bank statement closing balance", None,
        lambda c, i: f'OpeningBank+SUMIFS(Bank_Statement[Credit],Bank_Statement[Date],"<="&EOMONTH({c}$4,0))-SUMIFS(Bank_Statement[Debit],Bank_Statement[Date],"<="&EOMONTH({c}$4,0))',
        fy="N21")
cf_line(22, "Book − bank difference (reconciling items)", None, lambda c, i: f"{c}17-{c}21", fy="N22")
put(cf, "A24", "Checks", font=F_BOLD)
CF_CHECKS = [
    ("FY closing = opening + all cashbook debits − credits", '=IF(ABS(O17-(OpeningCash+SUM(Cashbook[Debit])-SUM(Cashbook[Credit])))<0.01,"PASS","FAIL")'),
    ("Monthly roll-forward holds every month", '=IF(SUMPRODUCT(ABS(C19:N19))<0.01,"PASS","FAIL")'),
    ("Every cashbook row classified into a cash-flow line", '=IF(ABS(O9+O15-SUM(Cashbook[Debit])-SUM(Cashbook[Credit]))<0.01,"PASS","FAIL")'),
    ("Year-end book − bank difference explained by bank reconciliation", '=IF(ABS(O22-(Bank_Reconciliation!B10-Bank_Reconciliation!B5))<0.01,"PASS","FAIL")'),
]
for i, (lab, f) in enumerate(CF_CHECKS, start=25):
    put(cf, f"A{i}", lab)
    put(cf, f"{FY_COL}{i}", f)
status_cf(cf, f"{FY_COL}25:{FY_COL}28")
section(cf, "A31", "Cashbook vs source documents (information)", 6)
hdr(cf, 32, 1, ["Item", "Source documents", "", "Cashbook", "", "Difference"])
SRC_CMP = [
    ("Customer receipts", "SUM(Customer_Receipts[Amount])", 'SUMIFS(Cashbook[Debit],Cashbook[TxnType],"Customer Receipt")'),
    ("Vendor payments", "SUM(Vendor_Payments[Amount])", 'SUMIFS(Cashbook[Credit],Cashbook[TxnType],"Vendor Payment")'),
    ("Expense payments (incl. GST)", "SUM(Expenses[Total])", 'SUMIFS(Cashbook[Credit],Cashbook[TxnType],"Expense Payment")'),
]
for i, (lab, s, c) in enumerate(SRC_CMP, start=33):
    put(cf, f"A{i}", lab)
    put(cf, f"B{i}", "=" + s, fmt=AMT)
    put(cf, f"D{i}", "=" + c, fmt=AMT)
    put(cf, f"F{i}", f"=ROUND(D{i}-B{i},2)", fmt=AMT)
put(cf, "A36", "A non-zero expense difference is the cashbook keying error found in the bank reconciliation (Amount mismatch).", font=F_SUB)
widths(cf, {"A": 52, "B": 18, FY_COL: 16})
for cl in MONTH_COLS:
    cf.column_dimensions[cl].width = 13
cf.freeze_panes = "C5"
cf.sheet_properties.tabColor = "70AD47"
name("ClosingCash", "Cash_Flow", "$O$17")
name("BankClosing", "Cash_Flow", "$O$21")

# ============================================================================= Cash forecast (Module 8)
fc_ws = wb.create_sheet("Cash_Forecast")
title(fc_ws, "Module 8 — Next-Month Cash Forecast",
      "Assumption-based estimate, not a guarantee. Change the yellow inputs on the Assumptions sheet.")
put(fc_ws, "A3", '="Forecast period: "&TEXT(FcStart,"dd-mmm-yyyy")&" to "&TEXT(FcEnd,"dd-mmm-yyyy")', font=F_BOLD)
hdr(fc_ws, 5, 1, ["Line item", "Basis amount", "Assumption", "Forecast", "Basis / source"])
put(fc_ws, "A6", "Opening cash (book) at forecast start", font=F_BOLD)
put(fc_ws, "D6", "=ClosingCash", fmt=AMT0, font=F_BOLD)
put(fc_ws, "E6", "Cash_Flow closing balance", font=F_SUB)
section(fc_ws, "A8", "Expected inflows", 5)
INF = [
    ("AR falling due in forecast month", 'SUMIFS(Sales_Invoices[Outstanding],Sales_Invoices[DueDate],">="&FcStart,Sales_Invoices[DueDate],"<="&FcEnd)', "Coll_DueInMonth", "Not-yet-due invoices with due date inside forecast month"),
    ("AR overdue 1–30 days", "SUM(Sales_Invoices[Age_1_30])", "Coll_1_30", "Ageing bucket"),
    ("AR overdue 31–60 days", "SUM(Sales_Invoices[Age_31_60])", "Coll_31_60", "Ageing bucket"),
    ("AR overdue 61–90 days", "SUM(Sales_Invoices[Age_61_90])", "Coll_61_90", "Ageing bucket"),
    ("AR overdue 90+ days", "SUM(Sales_Invoices[Age_90Plus])", "Coll_90Plus", "Ageing bucket (defaulting customer)"),
]
for i, (lab, basis, a, note) in enumerate(INF, start=9):
    put(fc_ws, f"A{i}", lab)
    put(fc_ws, f"B{i}", "=" + basis, fmt=AMT0)
    put(fc_ws, f"C{i}", "=" + a, fmt=PCT)
    put(fc_ws, f"D{i}", f"=B{i}*C{i}", fmt=AMT0)
    put(fc_ws, f"E{i}", note, font=F_SUB)
put(fc_ws, "A14", "Total expected inflows", font=F_BOLD)
put(fc_ws, "D14", "=SUM(D9:D13)", fmt=AMT0, font=F_BOLD, border=B_TOP)
section(fc_ws, "A16", "Expected outflows", 5)
OUTF = [
    ("AP falling due in forecast month", 'SUMIFS(Vendor_Invoices[Outstanding],Vendor_Invoices[DueDate],">="&FcStart,Vendor_Invoices[DueDate],"<="&FcEnd)', "Pay_DueInMonth", "Supplier bills due inside forecast month"),
    ("AP already overdue", "SUM(Vendor_Invoices[Age_1_30])+SUM(Vendor_Invoices[Age_31_60])+SUM(Vendor_Invoices[Age_61_90])+SUM(Vendor_Invoices[Age_90Plus])", "Pay_Overdue", "Excludes part of disputed / withheld bills"),
]
r = 17
for lab, basis, a, note in OUTF:
    put(fc_ws, f"A{r}", lab)
    put(fc_ws, f"B{r}", "=" + basis, fmt=AMT0)
    put(fc_ws, f"C{r}", "=" + a, fmt=PCT)
    put(fc_ws, f"D{r}", f"=B{r}*C{r}", fmt=AMT0)
    put(fc_ws, f"E{r}", note, font=F_SUB)
    r += 1
for cat in ["Salaries & Wages", "Rent", "Utilities", "Software Subscriptions", "Digital Advertising",
            "Finance Cost - Loan Interest", "Bank Charges"]:
    put(fc_ws, f"A{r}", f"Recurring: {cat}")
    put(fc_ws, f"B{r}", f'=SUMIFS(Expenses[Total],Expenses[Category],"{cat}",Expenses[Date],">="&EDATE(FcStart,-Fc_RecurringMonths),Expenses[Date],"<="&ReportDate)/Fc_RecurringMonths', fmt=AMT0)
    put(fc_ws, f"C{r}", 1, fmt=PCT)
    put(fc_ws, f"D{r}", f"=B{r}*C{r}", fmt=AMT0)
    put(fc_ws, f"E{r}", "Average of last N months paid (incl. GST)", font=F_SUB)
    r += 1
put(fc_ws, f"A{r}", "GST payable for last month of FY")
put(fc_ws, f"B{r}", '=MAX(0,SUMPRODUCT(Sales_Invoices[Tax]*Sales_Invoices[Include])-SUM(Vendor_Invoices[Tax])-SUM(Expenses[Tax])-SUMIFS(Cashbook[Credit],Cashbook[TxnType],"GST Payment"))', fmt=AMT0)
put(fc_ws, f"C{r}", 1, fmt=PCT)
put(fc_ws, f"D{r}", f"=B{r}*C{r}", fmt=AMT0)
put(fc_ws, f"E{r}", "Output GST − input GST − GST already paid; due on the 20th", font=F_SUB)
gst_row = r
r += 1
put(fc_ws, f"A{r}", "Store expansion committed spend")
put(fc_ws, f"B{r}", "=Fc_ProjectSpend", fmt=AMT0)
put(fc_ws, f"C{r}", 1, fmt=PCT)
put(fc_ws, f"D{r}", f"=B{r}*C{r}", fmt=AMT0)
put(fc_ws, f"E{r}", "Assumption input", font=F_SUB)
r += 1
put(fc_ws, f"A{r}", "Bank-reconciliation items to be booked")
put(fc_ws, f"B{r}", "=-(Bank_Reconciliation!B15-Bank_Reconciliation!B10)", fmt=AMT0)
put(fc_ws, f"C{r}", 1, fmt=PCT)
put(fc_ws, f"D{r}", f"=B{r}*C{r}", fmt=AMT0)
put(fc_ws, f"E{r}", "Bank charges / NACH debit already left the bank, net of the cashbook correction", font=F_SUB)
out_last = r
r += 1
put(fc_ws, f"A{r}", "Total expected outflows", font=F_BOLD)
put(fc_ws, f"D{r}", f"=SUM(D17:D{out_last})", fmt=AMT0, font=F_BOLD, border=B_TOP)
tot_out = r
r += 2
put(fc_ws, f"A{r}", "Net forecast cash movement", font=F_BOLD)
put(fc_ws, f"D{r}", f"=D14-D{tot_out}", fmt=AMT0, font=F_BOLD)
net_r = r
r += 1
put(fc_ws, f"A{r}", "Forecast closing cash (book)", font=F_BOLD, fill=FILL_TOTAL)
put(fc_ws, f"D{r}", f"=D6+D{net_r}", fmt=AMT0, font=F_BOLD, border=B_TOTAL, fill=FILL_TOTAL)
name("ForecastClosingCash", "Cash_Forecast", f"$D${r}")
fc_close = r
r += 2
section(fc_ws, f"A{r}", "Not included (falls due after the forecast month) — information", 5)
put(fc_ws, f"A{r + 1}", "AR due after forecast month")
put(fc_ws, f"B{r + 1}", '=SUMIFS(Sales_Invoices[Outstanding],Sales_Invoices[DueDate],">"&FcEnd)', fmt=AMT0)
put(fc_ws, f"A{r + 2}", "AP due after forecast month")
put(fc_ws, f"B{r + 2}", '=SUMIFS(Vendor_Invoices[Outstanding],Vendor_Invoices[DueDate],">"&FcEnd)', fmt=AMT0)
put(fc_ws, f"A{r + 3}", "Check: AR basis lines + AR after month = AR outstanding")
put(fc_ws, f"D{r + 3}", f'=IF(ABS(SUM(B9:B13)+B{r + 1}-SUM(Sales_Invoices[Outstanding]))<0.01,"PASS","FAIL")')
put(fc_ws, f"A{r + 4}", "Check: AP basis lines + AP after month = AP outstanding")
put(fc_ws, f"D{r + 4}", f'=IF(ABS(B17+B18+B{r + 2}-SUM(Vendor_Invoices[Outstanding]))<0.01,"PASS","FAIL")')
status_cf(fc_ws, f"D{r + 3}:D{r + 4}")
widths(fc_ws, {"A": 46, "B": 16, "C": 12, "D": 16, "E": 62})
fc_ws.sheet_properties.tabColor = "70AD47"

# ============================================================================= Summary (MIS)
sm = wb.create_sheet("Summary")
title(sm, "MIS Summary — Nilgiri Lane Retail Pvt. Ltd. (fictional) — FY 2025-26")
put(sm, "A2", '="Synthetic data | as at "&TEXT(ReportDate,"dd-mmm-yyyy")&" | INR"', font=F_SUB)
section(sm, "A4", "Key performance indicators", 3)
hdr(sm, 5, 1, ["KPI", "Value", "Definition"])
KPI = [
    ("Revenue", "=FY_Revenue", AMT0, "Net sales excl. GST, duplicate excluded"),
    ("Gross profit", "=FY_GrossProfit", AMT0, "Revenue − COGS"),
    ("Gross margin %", "=IFERROR(FY_GrossProfit/FY_Revenue,0)", PCT, None),
    ("Operating profit (EBIT)", "=FY_OperatingProfit", AMT0, "Gross profit − operating expenses"),
    ("Net profit (PAT)", "=FY_NetProfit", AMT0, "PBT − tax provision"),
    ("Net margin %", "=IFERROR(FY_NetProfit/FY_Revenue,0)", PCT, None),
    ("Closing cash (book)", "=ClosingCash", AMT0, "Cashbook balance at report date"),
    ("Closing cash (bank statement)", "=BankClosing", AMT0, "Differs from book by reconciling items"),
    ("Accounts receivable outstanding", "=SUM(Sales_Invoices[Outstanding])", AMT0, "Customers yet to pay (incl. GST)"),
    ("AR overdue %", "=AR_Summary!B9", PCT, "Overdue ÷ AR outstanding"),
    ("DSO (days)", "=IFERROR(SUM(Sales_Invoices[Outstanding])/SUMPRODUCT(Sales_Invoices[Total]*Sales_Invoices[Include])*365,0)", "0.0", "AR ÷ annual credit sales × 365"),
    ("Accounts payable outstanding", "=SUM(Vendor_Invoices[Outstanding])", AMT0, "What we owe suppliers (incl. GST)"),
    ("AP overdue %", "=AP_Summary!B9", PCT, "Overdue ÷ AP outstanding"),
    ("DPO (days)", "=IFERROR(SUM(Vendor_Invoices[Outstanding])/SUM(Vendor_Invoices[Total])*365,0)", "0.0", "AP ÷ annual purchases × 365"),
    ("Revenue variance vs budget %", "=FY_RevVarPct", PCT, "Positive = favourable"),
    ("Expense variance vs budget %", "=FY_ExpVarPct", PCT, "Positive = overspend (unfavourable)"),
    ("Forecast closing cash (next month)", "=ForecastClosingCash", AMT0, "Assumption-based estimate"),
    ("Bank reconciliation", "=BankRecStatus", None, None),
    ("Data quality checks", "=DataCheckStatus", None, None),
    ("Model tests (Test_Log)", "=TestStatus", None, None),
]
for i, (lab, f, fmt, d) in enumerate(KPI, start=6):
    put(sm, f"A{i}", lab)
    put(sm, f"B{i}", f, fmt=fmt, font=F_BOLD)
    if d:
        put(sm, f"C{i}", d, font=F_SUB)
kpi_end = 5 + len(KPI)
status_cf(sm, f"B{kpi_end - 2}:B{kpi_end}")

section(sm, "E4", "Monthly trend", 8)
hdr(sm, 5, 5, ["Month", "Revenue", "Revenue budget", "Gross profit", "Net profit", "Cash inflows", "Cash outflows", "Closing cash"])
for i in range(12):
    r = 6 + i
    mc = MONTH_COLS[i]
    put(sm, f"E{r}", f"=PnL!{mc}4", fmt=MON_F)
    put(sm, f"F{r}", f"=PnL!{mc}{rv}", fmt=AMT0)
    put(sm, f"G{r}", f"=Budget_vs_Actual!B{6 + i}", fmt=AMT0)
    put(sm, f"H{r}", f"=PnL!{mc}{gp}", fmt=AMT0)
    put(sm, f"I{r}", f"=PnL!{mc}{npr}", fmt=AMT0)
    put(sm, f"J{r}", f"=Cash_Flow!{mc}9", fmt=AMT0)
    put(sm, f"K{r}", f"=Cash_Flow!{mc}15", fmt=AMT0)
    put(sm, f"L{r}", f"=Cash_Flow!{mc}17", fmt=AMT0)
put(sm, "E18", "FY", font=F_BOLD)
for cl in "FGHIJK":
    put(sm, f"{cl}18", f"=SUM({cl}6:{cl}17)", fmt=AMT0, font=F_BOLD, border=B_TOTAL)
put(sm, "L18", "=L17", fmt=AMT0, font=F_BOLD, border=B_TOTAL)

section(sm, "E21", "Ageing snapshot", 4)
hdr(sm, 22, 5, ["Bucket", "AR outstanding", "AP outstanding"])
for i, b in enumerate(["Not due", "1-30", "31-60", "61-90", "90+"]):
    put(sm, f"E{23 + i}", b)
    put(sm, f"F{23 + i}", f"=AR_Summary!B{13 + i}", fmt=AMT0)
    put(sm, f"G{23 + i}", f"=AP_Summary!B{13 + i}", fmt=AMT0)
put(sm, "E28", "Total", font=F_BOLD)
put(sm, "F28", "=SUM(F23:F27)", fmt=AMT0, font=F_BOLD, border=B_TOTAL)
put(sm, "G28", "=SUM(G23:G27)", fmt=AMT0, font=F_BOLD, border=B_TOTAL)
widths(sm, {"A": 36, "B": 18, "C": 40, "D": 3, "E": 10, "F": 15, "G": 15, "H": 15, "I": 14, "J": 15, "K": 15, "L": 15})
sm.sheet_properties.tabColor = "FFC000"

# ============================================================================= Test log (Module 10, in-workbook)
tl = wb.create_sheet("Test_Log")
title(tl, "Module 10 — Test Log (guide test cases + control totals)",
      "Expected values come from the planted test cases and the independent control totals in 01_Source_Data/Data_Dictionary.md.")
hdr(tl, 4, 1, ["#", "Test", "Guide requirement", "Expected", "Actual (formula)", "Status", "Notes"])
TESTS = [
    ("AP partial payment — outstanding", "Bill ₹50,000 less payment ₹20,000 = ₹30,000", 30000,
     'INDEX(Vendor_Invoices[Outstanding],MATCH("BILL-2526-0062",Vendor_Invoices[BillID],0))', AMT, "BILL-2526-0062"),
    ("AP partial payment — days overdue", "Due 10 days before report date", 10,
     'INDEX(Vendor_Invoices[OverdueDays],MATCH("BILL-2526-0062",Vendor_Invoices[BillID],0))', INT_F, "Bucket 1-30"),
    ("AR partial receipt — outstanding", "Invoice ₹80,000 less receipt ₹50,000 = ₹30,000", 30000,
     'INDEX(Sales_Invoices[Outstanding],MATCH("INV-2526-0063",Sales_Invoices[InvoiceID],0))', AMT, "INV-2526-0063"),
    ("Duplicate invoice flagged", "Duplicate is flagged", 1,
     'COUNTIF(Sales_Invoices[DuplicateFlag],"Duplicate - excluded")', INT_F, "INV-2526-0043"),
    ("Duplicate not counted twice", "Not silently counted twice (unique total)", 79933314.00,
     "SUMPRODUCT(Sales_Invoices[Total]*Sales_Invoices[Include])", AMT, "Raw total incl. duplicate = 80,695,122.00"),
    ("Bank charge → exception", "Unmatched item appears as reconciliation exception", 1,
     'COUNTIF(Bank_Statement[MatchStatus],"Bank charges not in books")', INT_F, "SVC-CHG-MAR2026"),
    ("Timing differences matched", "Cheques cleared later still match (tolerance)", 1,
     'IF(COUNTIF(Cashbook[MatchStatus],"Matched - timing difference")>0,1,0)', INT_F, "Count shown on Bank_Reconciliation"),
    ("Source records unchanged", "Bank data not changed to force reconciliation", 6502495.11,
     "OpeningBank+SUM(Bank_Statement[Credit])-SUM(Bank_Statement[Debit])", AMT, "Bank closing per raw statement"),
    ("Bank reconciliation difference", "Adjusted bank = adjusted book", 0, "Bank_Reconciliation!B17", AMT, "Adjusted balance 7,190,553.11"),
    ("Cash flow check", "Opening + inflows − outflows = closing", 0, "Cash_Flow!O19", AMT, None),
    ("Closing cash (book)", "Control total", 7227745.17, "ClosingCash", AMT, None),
    ("Zero budget — no divide-by-zero", "No error values in variance %", 0,
     "SUMPRODUCT(--ISERROR(Monthly_Budget[ExpVarPct]))+SUMPRODUCT(--ISERROR(Monthly_Budget[RevVarPct]))", INT_F, None),
    ("Zero budget — defined treatment", "D06 shows 'n.a.' for all 12 months", 12,
     'COUNTIFS(Monthly_Budget[DepartmentID],"D06",Monthly_Budget[ExpVarPct],"n.a.")', INT_F, "Flag = Unbudgeted spend"),
    ("Revenue", "Control total", 67740096.61, "FY_Revenue", AMT, None),
    ("Gross profit", "Control total", 28450896.61, "FY_GrossProfit", AMT, None),
    ("Operating profit", "Control total", 4327469.73, "FY_OperatingProfit", AMT, None),
    ("Profit before tax", "Control total", 3802469.73, "FY_PBT", AMT, None),
    ("AR outstanding", "Control total", 10633048.00, "SUM(Sales_Invoices[Outstanding])", AMT, None),
    ("AP outstanding", "Control total", 6395116.00, "SUM(Vendor_Invoices[Outstanding])", AMT, None),
    ("AR ageing = AR outstanding", "Buckets reconcile", 0, "ROUND(AR_Summary!B18-SUM(Sales_Invoices[Outstanding]),2)", AMT, None),
    ("AP ageing = AP outstanding", "Buckets reconcile", 0, "ROUND(AP_Summary!B18-SUM(Vendor_Invoices[Outstanding]),2)", AMT, None),
    ("GST payable at year end", "Control total", 166807.44, f"Cash_Forecast!B{gst_row}", AMT, None),
    ("Budget actuals = P&L costs", "Budget module ties to P&L", 0,
     f"ROUND(Budget_vs_Actual!D29-PnL!{FY_COL}{cg}-PnL!{FY_COL}{tox}-PnL!{FY_COL}{fc},2)", AMT, None),
    ("Excel vs Power BI totals", "Totals agree for same filters", "Day 2", None, None, "PENDING — Power BI not built yet"),
    ("Infosys source check", "Real values tie to annual report", "Day 2", None, None, "PENDING — Infosys analysis not started"),
]
for i, (lab, req, exp, f, fmt, note) in enumerate(TESTS, start=5):
    put(tl, f"A{i}", i - 4)
    put(tl, f"B{i}", lab)
    put(tl, f"C{i}", req, font=F_SUB)
    put(tl, f"D{i}", exp, fmt=fmt)
    if f is None:
        put(tl, f"E{i}", "—")
        put(tl, f"F{i}", "PENDING")
    else:
        put(tl, f"E{i}", "=" + f, fmt=fmt)
        put(tl, f"F{i}", f'=IF(ABS(E{i}-D{i})<0.01,"PASS","FAIL")')
    if note:
        put(tl, f"G{i}", note, font=F_SUB)
tl_end = 4 + len(TESTS)
put(tl, f"B{tl_end + 2}", "Overall test status (pending items excluded)", font=F_BOLD)
put(tl, f"F{tl_end + 2}", f'=IF(COUNTIF(F5:F{tl_end},"FAIL")=0,"PASS","FAIL")', font=F_BOLD)
put(tl, f"B{tl_end + 3}", "Passed / failed / pending")
put(tl, f"F{tl_end + 3}", f'=COUNTIF(F5:F{tl_end},"PASS")&" / "&COUNTIF(F5:F{tl_end},"FAIL")&" / "&COUNTIF(F5:F{tl_end},"PENDING")')
name("TestStatus", "Test_Log", f"$F${tl_end + 2}")
status_cf(tl, f"F5:F{tl_end + 2}")
widths(tl, {"A": 5, "B": 38, "C": 46, "D": 16, "E": 18, "F": 11, "G": 46})
tl.freeze_panes = "A5"
tl.sheet_properties.tabColor = "FFC000"

# ============================================================================= Cover
title(cover, "Finance Operations & FP&A Reporting Prototype — Excel Model")
put(cover, "A2", "FY 2025-26 | Nilgiri Lane Retail Pvt. Ltd. (fictional) | INR", font=F_SUB)
put(cover, "A4", "SIMULATED DATA: all transactions in this workbook are synthetic. Real Infosys figures are analysed separately and never mixed in.",
    font=Font(bold=True, color="9C0006"))
section(cover, "A6", "Sheet guide", 3)
hdr(cover, 7, 1, ["Sheet", "Module", "What it shows"])
GUIDE = [
    ("Summary", "MIS", "KPIs, monthly trend, ageing snapshot, model status"),
    ("Assumptions", "Inputs", "Report date, tax rate, tolerance, forecast assumptions (yellow = input)"),
    ("Data_Checks", "1. Source & master data", "Row counts, duplicates, broken links, amount and date checks"),
    ("AP_Summary", "2. Accounts payable", "Outstanding, ageing buckets, vendor-wise ageing, top overdue vendors"),
    ("AR_Summary", "3. Accounts receivable", "Outstanding, ageing buckets, customer-wise ageing, top overdue customers, segments"),
    ("Bank_Reconciliation", "4. Bank reconciliation", "Reconciliation statement, match summary, exception register"),
    ("Expense_Analysis", "5. Expense management", "Expenses by month × category, cost by department × month, vendor bills"),
    ("PnL", "6. Profit & loss", "Monthly P&L: revenue, COGS, gross profit, opex, EBIT, finance cost, tax, net profit"),
    ("Budget_vs_Actual", "7. Budget vs actual", "Revenue and department variances, variance %, F/U, comments"),
    ("Cash_Flow", "8. Cash flow", "Monthly inflows, outflows, closing cash, roll-forward checks"),
    ("Cash_Forecast", "8. Forecast", "Next-month assumption-based cash forecast"),
    ("Test_Log", "10. Testing", "Guide test cases and control totals with PASS / FAIL"),
    ("Vendor_Master … Monthly_Budget", "Source tables", "Excel Tables loaded from 01_Source_Data. Navy headers = source, orange headers = calculated columns"),
]
for i, (s, m, d) in enumerate(GUIDE, start=8):
    put(cover, f"A{i}", s, font=F_BOLD)
    put(cover, f"B{i}", m)
    put(cover, f"C{i}", d)
g_end = 7 + len(GUIDE)
section(cover, f"A{g_end + 2}", "Conventions", 3)
CONV = [
    "Navy header = source column (never edited). Orange header = calculated column (formula).",
    "Yellow cell with blue text = input assumption. Everything else is a formula.",
    "P&L and budget use amounts excluding GST; AR, AP and cash use GST-inclusive totals.",
    "Cashbook: Debit = money in, Credit = money out. Bank statement: Credit = money in, Debit = money out.",
    "Excel 2013-compatible formulas only (SUMIFS, COUNTIFS, INDEX-MATCH, IFERROR, SUMPRODUCT).",
    "Rebuild: python3 02_Excel_Model/scripts/build_excel_model.py, then run scripts/recalc_with_excel.ps1 (or open and save in Excel).",
]
for i, t in enumerate(CONV, start=g_end + 3):
    put(cover, f"A{i}", "• " + t)
put(cover, f"A{g_end + 10}", "Model status", font=F_BOLD)
put(cover, f"B{g_end + 10}", "=TestStatus", font=F_BOLD)
status_cf(cover, f"B{g_end + 10}")
widths(cover, {"A": 34, "B": 26, "C": 100})
cover.sheet_properties.tabColor = "FFC000"

# ----------------------------------------------------------------------------- order & save
ORDER = ["Cover", "Summary", "Assumptions", "Data_Checks", "AP_Summary", "AR_Summary", "Bank_Reconciliation",
         "Expense_Analysis", "PnL", "Budget_vs_Actual", "Cash_Flow", "Cash_Forecast", "Test_Log",
         "Vendor_Master", "Customer_Master", "Department_Master", "Opening_Balances", "Sales_Invoices",
         "Customer_Receipts", "Vendor_Invoices", "Vendor_Payments", "Expenses", "Bank_Statement", "Cashbook",
         "Monthly_Budget"]
wb._sheets = [wb[n] for n in ORDER]
for ws in wb.worksheets:
    ws.sheet_view.showGridLines = ws.title in ORDER[13:]
wb.active = 0
wb.calculation.fullCalcOnLoad = True
wb.save(OUT)
print("Saved", OUT)
