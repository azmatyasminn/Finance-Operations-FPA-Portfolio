"""
Builds the Power BI Project (PBIP) for the Finance Operations & FP&A Reporting Prototype (Module 9).

Output (03_PowerBI/):
  FPA_Dashboard.pbip                    <- open this in Power BI Desktop
  FPA_Dashboard.SemanticModel/          <- data model: Power Query (M), relationships, DAX columns & measures
  FPA_Dashboard.Report/                 <- 6 report pages

The model reads the CSVs in 01_Source_Data directly (parameter SourceFolder), so Power BI and the Excel
model always use the same source data. Nothing in 01_Source_Data is changed.
Settings (report date, tax rate, forecast assumptions) mirror the Excel 'Assumptions' sheet.
"""

import json
import os
import shutil
import uuid

ROOT = os.path.abspath(os.path.join(os.path.dirname(__file__), "..", ".."))
OUT = os.path.join(ROOT, "03_PowerBI")
NAME = "FPA_Dashboard"
SOURCE_FOLDER_WIN = r"C:\Users\555\Finance-Project\01_Source_Data" + "\\"

AMT = "#,0"
AMT2 = "#,0.00"
PCT = "0.0%"


# ============================================================================= Power Query helpers
def m_csv(fname, types, steps=()):
    """types: list of (column, m_type). steps: extra 'Name = expr' lines applied after typing."""
    tlist = ", ".join(f'{{"{c}", {t}}}' for c, t in types)
    lines = [
        "let",
        f'    Source = Csv.Document(File.Contents(SourceFolder & "{fname}"), [Delimiter=",", Encoding=65001, QuoteStyle=QuoteStyle.Csv]),',
        "    Promoted = Table.PromoteHeaders(Source, [PromoteAllScalars=true]),",
        f'    Typed = Table.TransformColumnTypes(Promoted, {{{tlist}}}, "en-US")' + ("," if steps else ""),
    ]
    last = "Typed"
    for i, s in enumerate(steps):
        lines.append("    " + s + ("," if i < len(steps) - 1 else ""))
        last = s.split("=")[0].strip()
    lines += ["in", "    " + last]
    return lines


MT = {"string": "type text", "dateTime": "type date", "double": "type number", "int64": "Int64.Type"}


def col(name, dtype, fmt=None, hidden=False, summarize="none", sort_by=None, key=False):
    c = {"name": name, "dataType": dtype, "sourceColumn": name, "summarizeBy": summarize}
    if fmt:
        c["formatString"] = fmt
    elif dtype == "dateTime":
        c["formatString"] = "dd-mmm-yyyy"
    if hidden:
        c["isHidden"] = True
    if sort_by:
        c["sortByColumn"] = sort_by
    if key:
        c["isKey"] = True
    return c


def calc(name, dtype, expr, fmt=None, hidden=False, sort_by=None):
    c = {"name": name, "type": "calculated", "dataType": dtype, "expression": expr, "summarizeBy": "none"}
    if fmt:
        c["formatString"] = fmt
    if hidden:
        c["isHidden"] = True
    if sort_by:
        c["sortByColumn"] = sort_by
    return c


def table(name, columns, m_lines, measures=(), hidden=False, extra=None):
    t = {"name": name, "columns": columns,
         "partitions": [{"name": name, "mode": "import", "source": {"type": "m", "expression": m_lines}}]}
    if measures:
        t["measures"] = list(measures)
    if hidden:
        t["isHidden"] = True
    if extra:
        t.update(extra)
    return t


def src_table(name, fname, spec, calcs=(), steps=(), hidden=False, measures=()):
    """spec: list of (column, dataType[, fmt])"""
    types = [(c[0], MT[c[1]]) for c in spec]
    cols = [col(c[0], c[1], c[2] if len(c) > 2 else None) for c in spec]
    return table(name, cols + list(calcs), m_csv(fname, types, steps), measures, hidden)


# ============================================================================= DAX calculated columns
RD = "MAX ( Settings[ReportDate] )"


def ageing_cols(tbl, alloc_name, alloc_expr):
    return [
        calc(alloc_name, "double", alloc_expr, AMT2),
        calc("Outstanding", "double", f"ROUND ( {tbl}[Total] - {tbl}[{alloc_name}], 2 )", AMT2),
        calc("OverdueDays", "int64",
             f"VAR rd = {RD} RETURN IF ( {tbl}[Outstanding] > 0 && {tbl}[DueDate] < rd, DATEDIFF ( {tbl}[DueDate], rd, DAY ), 0 )", "0"),
        calc("AgeingBucket", "string",
             f'VAR d = {tbl}[OverdueDays] RETURN SWITCH ( TRUE (), {tbl}[Outstanding] <= 0, "Settled", d = 0, "Not due", '
             'd <= 30, "1-30", d <= 60, "31-60", d <= 90, "61-90", "90+" )', sort_by="BucketOrder"),
        calc("BucketOrder", "int64",
             f"VAR d = {tbl}[OverdueDays] RETURN SWITCH ( TRUE (), {tbl}[Outstanding] <= 0, 6, d = 0, 1, d <= 30, 2, d <= 60, 3, d <= 90, 4, 5 )", "0", hidden=True),
        calc("Status", "string",
             f'IF ( {tbl}[Outstanding] <= 0, "Paid", IF ( {tbl}[{alloc_name}] = 0, "Unpaid", "Partially paid" ) )'),
    ]


CB_MATCH = [
    calc("NetFlow", "double", "Cashbook[Debit] - Cashbook[Credit]", AMT2),
    calc("InBank", "int64",
         "VAR r = Cashbook[Reference] RETURN COUNTROWS ( FILTER ( ALL ( Bank_Statement[Reference], Bank_Statement[Date], Bank_Statement[Debit], Bank_Statement[Credit] ), Bank_Statement[Reference] = r ) ) + 0", "0"),
    calc("BankDate", "dateTime",
         "VAR r = Cashbook[Reference] RETURN MINX ( FILTER ( ALL ( Bank_Statement[Reference], Bank_Statement[Date], Bank_Statement[Debit], Bank_Statement[Credit] ), Bank_Statement[Reference] = r ), Bank_Statement[Date] )", "dd-mmm-yyyy"),
    calc("BankNetFlow", "double",
         "VAR r = Cashbook[Reference] RETURN SUMX ( FILTER ( ALL ( Bank_Statement[Reference], Bank_Statement[Date], Bank_Statement[Debit], Bank_Statement[Credit] ), Bank_Statement[Reference] = r ), Bank_Statement[Credit] - Bank_Statement[Debit] ) + 0", AMT2),
    calc("AmountDiff", "double", "IF ( Cashbook[InBank] = 0, 0, ROUND ( Cashbook[NetFlow] - Cashbook[BankNetFlow], 2 ) )", AMT2),
    calc("DayLag", "int64", "IF ( Cashbook[InBank] = 0, BLANK (), DATEDIFF ( Cashbook[Date], Cashbook[BankDate], DAY ) )", "0"),
    calc("MatchStatus", "string",
         "VAR rd = " + RD + " VAR tol = MAX ( Settings[DateTolerance] ) RETURN SWITCH ( TRUE (), "
         'Cashbook[InBank] = 0, IF ( DATEDIFF ( Cashbook[Date], rd, DAY ) > tol, "Unmatched - investigate", IF ( Cashbook[NetFlow] > 0, "Deposit in transit", "Outstanding cheque" ) ), '
         'Cashbook[AmountDiff] <> 0, "Amount mismatch", Cashbook[DayLag] > tol, "Date outside tolerance", Cashbook[DayLag] > 0, "Matched - timing difference", "Matched" )'),
    calc("IsException", "int64", 'IF ( Cashbook[MatchStatus] IN { "Matched", "Matched - timing difference" }, 0, 1 )', "0", hidden=True),
]
BK_MATCH = [
    calc("NetFlow", "double", "Bank_Statement[Credit] - Bank_Statement[Debit]", AMT2),
    calc("InBook", "int64",
         "VAR r = Bank_Statement[Reference] RETURN COUNTROWS ( FILTER ( ALL ( Cashbook[Reference], Cashbook[Debit], Cashbook[Credit] ), Cashbook[Reference] = r ) ) + 0", "0"),
    calc("BookNetFlow", "double",
         "VAR r = Bank_Statement[Reference] RETURN SUMX ( FILTER ( ALL ( Cashbook[Reference], Cashbook[Debit], Cashbook[Credit] ), Cashbook[Reference] = r ), Cashbook[Debit] - Cashbook[Credit] ) + 0", AMT2),
    calc("AmountDiff", "double", "IF ( Bank_Statement[InBook] = 0, 0, ROUND ( Bank_Statement[NetFlow] - Bank_Statement[BookNetFlow], 2 ) )", AMT2),
    calc("MatchStatus", "string",
         'SWITCH ( TRUE (), Bank_Statement[InBook] = 0, IF ( SEARCH ( "SERVICE CHARGES", Bank_Statement[Description], 1, 0 ) > 0, "Bank charges not in books", '
         'IF ( Bank_Statement[Debit] > 0, "Direct debit not in books", "Direct credit not in books" ) ), Bank_Statement[AmountDiff] <> 0, "Amount mismatch", "Matched" )'),
    calc("IsException", "int64", 'IF ( Bank_Statement[MatchStatus] IN { "Matched", "Amount mismatch" }, 0, 1 )', "0", hidden=True),
]

# ============================================================================= tables
tables = []
tables.append(src_table("Customer", "Customer_Master.csv",
                        [("CustomerID", "string"), ("CustomerName", "string"), ("Segment", "string"), ("CreditTerms", "int64", "0")]))
tables.append(src_table("Vendor", "Vendor_Master.csv",
                        [("VendorID", "string"), ("VendorName", "string"), ("Category", "string"), ("PaymentTerms", "int64", "0")]))
tables.append(src_table("Department", "Department_Master.csv", [("DepartmentID", "string"), ("DepartmentName", "string")]))
tables.append(src_table("Opening_Balances", "Opening_Balances.csv",
                        [("AsOfDate", "dateTime"), ("Account", "string"), ("OpeningAmount", "double", AMT2)], hidden=True))

# Sales: first occurrence of each InvoiceID kept (duplicate is reported in DQ_Duplicate_Invoices)
tables.append(src_table(
    "Sales", "Sales_Invoices.csv",
    [("InvoiceID", "string"), ("CustomerID", "string"), ("InvoiceDate", "dateTime"), ("DueDate", "dateTime"),
     ("NetAmount", "double", AMT2), ("Tax", "double", AMT2), ("Total", "double", AMT2)],
    ageing_cols("Sales", "Received", "SUMX ( RELATEDTABLE ( Receipts ), Receipts[Amount] ) + 0"),
    steps=['Deduplicated = Table.Distinct(Typed, {"InvoiceID"})']))
tables.append(src_table(
    "DQ_Duplicate_Invoices", "Sales_Invoices.csv",
    [("InvoiceID", "string"), ("CustomerID", "string"), ("InvoiceDate", "dateTime"), ("Total", "double", AMT2)],
    steps=['Grouped = Table.Group(Typed, {"InvoiceID"}, {{"Rows", each Table.RowCount(_), Int64.Type}, {"CustomerID", each List.First([CustomerID]), type text}, {"InvoiceDate", each List.First([InvoiceDate]), type date}, {"Total", each List.First([Total]), type number}})',
           "Dups = Table.SelectRows(Grouped, each [Rows] > 1)",
           'Result = Table.SelectColumns(Dups, {"InvoiceID", "CustomerID", "InvoiceDate", "Total", "Rows"})']))
tables[-1]["columns"].append(col("Rows", "int64", "0"))
tables.append(src_table("Receipts", "Customer_Receipts.csv",
                        [("ReceiptID", "string"), ("CustomerID", "string"), ("InvoiceID", "string"), ("ReceiptDate", "dateTime"),
                         ("Amount", "double", AMT2), ("Mode", "string")]))
tables.append(src_table(
    "Bills", "Vendor_Invoices.csv",
    [("BillID", "string"), ("VendorID", "string"), ("BillDate", "dateTime"), ("DueDate", "dateTime"), ("DepartmentID", "string"),
     ("Category", "string"), ("NetAmount", "double", AMT2), ("Tax", "double", AMT2), ("Total", "double", AMT2)],
    ageing_cols("Bills", "Paid", "SUMX ( RELATEDTABLE ( Payments ), Payments[Amount] ) + 0")))
tables.append(src_table("Payments", "Vendor_Payments.csv",
                        [("PaymentID", "string"), ("VendorID", "string"), ("BillID", "string"), ("PaymentDate", "dateTime"),
                         ("Amount", "double", AMT2), ("Mode", "string")]))
tables.append(src_table("Expenses", "Expenses.csv",
                        [("ExpenseID", "string"), ("Date", "dateTime"), ("DepartmentID", "string"), ("Category", "string"),
                         ("Description", "string"), ("Amount", "double", AMT2), ("Tax", "double", AMT2), ("Total", "double", AMT2)]))
tables.append(src_table("Bank_Statement", "Bank_Statement.csv",
                        [("BankTxnID", "string"), ("Date", "dateTime"), ("Description", "string"), ("Debit", "double", AMT2),
                         ("Credit", "double", AMT2), ("Reference", "string")], BK_MATCH))
tables.append(src_table("Cashbook", "Cashbook.csv",
                        [("BookTxnID", "string"), ("Date", "dateTime"), ("Description", "string"), ("Debit", "double", AMT2),
                         ("Credit", "double", AMT2), ("Reference", "string"), ("TxnType", "string")], CB_MATCH))
tables.append(src_table("Budget", "Monthly_Budget.csv",
                        [("Month", "dateTime"), ("DepartmentID", "string"), ("RevenueBudget", "double", AMT2), ("ExpenseBudget", "double", AMT2)]))

# Date dimension (FY April-March)
tables.append(table("DimDate", [
    col("Date", "dateTime", key=True), col("MonthStart", "dateTime", "mmm-yy"), col("MonthName", "string", sort_by="MonthKey"),
    col("MonthKey", "int64", "0", hidden=True), col("FYMonthNo", "int64", "0", hidden=True), col("FYQuarter", "string"),
    col("FinancialYear", "string")], [
    "let",
    "    StartDate = #date(2025, 4, 1),",
    "    EndDate = #date(2026, 3, 31),",
    "    Dates = List.Dates(StartDate, Duration.Days(EndDate - StartDate) + 1, #duration(1, 0, 0, 0)),",
    '    T = Table.FromList(Dates, Splitter.SplitByNothing(), {"Date"}),',
    '    Typed = Table.TransformColumnTypes(T, {{"Date", type date}}),',
    '    AddMonthStart = Table.AddColumn(Typed, "MonthStart", each Date.StartOfMonth([Date]), type date),',
    '    AddMonthName = Table.AddColumn(AddMonthStart, "MonthName", each Date.ToText([Date], "MMM-yy", "en-US"), type text),',
    '    AddMonthKey = Table.AddColumn(AddMonthName, "MonthKey", each Date.Year([Date]) * 100 + Date.Month([Date]), Int64.Type),',
    '    AddFYMonth = Table.AddColumn(AddMonthKey, "FYMonthNo", each Number.Mod(Date.Month([Date]) + 8, 12) + 1, Int64.Type),',
    '    AddQuarter = Table.AddColumn(AddFYMonth, "FYQuarter", each "Q" & Text.From(Number.RoundUp([FYMonthNo] / 3)), type text),',
    '    AddFY = Table.AddColumn(AddQuarter, "FinancialYear", each let y = if Date.Month([Date]) >= 4 then Date.Year([Date]) else Date.Year([Date]) - 1 in "FY" & Text.From(y) & "-" & Text.End(Text.From(y + 1), 2), type text)',
    "in",
    "    AddFY"], extra={"dataCategory": "Time"}))

# Settings: mirrors the Excel Assumptions sheet
SETTINGS = [("ReportDate", "dateTime", "#date(2026, 3, 31)", "dd-mmm-yyyy"), ("TaxRate", "double", "0.2517", PCT),
            ("DateTolerance", "int64", "5", "0"), ("Coll_DueInMonth", "double", "0.9", PCT), ("Coll_1_30", "double", "0.7", PCT),
            ("Coll_31_60", "double", "0.5", PCT), ("Coll_61_90", "double", "0.3", PCT), ("Coll_90Plus", "double", "0", PCT),
            ("Pay_DueInMonth", "double", "1", PCT), ("Pay_Overdue", "double", "0.8", PCT), ("RecurringMonths", "int64", "3", "0"),
            ("ProjectSpend", "double", "300000", AMT)]
tables.append(table("Settings", [col(n, t, f) for n, t, _, f in SETTINGS], [
    "let",
    "    Source = #table(type table [" + ", ".join(f"{n} = {MT[t].replace('type ', '').replace('Int64.Type', 'Int64.Type')}" for n, t, _, _ in SETTINGS) + "],",
    "        {{" + ", ".join(v for _, _, v, _ in SETTINGS) + "}})",
    "in",
    "    Source"], hidden=True))

# P&L entries (Revenue, COGS, Opex, Finance cost) combined from the three source tables
tables.append(table("PnL_Entries", [
    col("Date", "dateTime"), col("DepartmentID", "string", hidden=True), col("Line", "string", sort_by="LineOrder"),
    col("LineGroup", "string", sort_by="GroupOrder"), col("Amount", "double", AMT2, hidden=True), col("SignedAmount", "double", AMT2, hidden=True),
    col("GroupOrder", "int64", "0", hidden=True), col("LineOrder", "int64", "0", hidden=True)], [
    "let",
    '    S = Table.RenameColumns(Table.SelectColumns(Sales, {"InvoiceDate", "NetAmount"}), {{"InvoiceDate", "Date"}, {"NetAmount", "Amount"}}),',
    '    S2 = Table.AddColumn(Table.AddColumn(S, "DepartmentID", each "D01", type text), "Line", each "Revenue", type text),',
    '    B = Table.RenameColumns(Table.SelectColumns(Bills, {"BillDate", "NetAmount", "DepartmentID", "Category"}), {{"BillDate", "Date"}, {"NetAmount", "Amount"}, {"Category", "Line"}}),',
    '    E = Table.RenameColumns(Table.SelectColumns(Expenses, {"Date", "Amount", "DepartmentID", "Category"}), {{"Category", "Line"}}),',
    "    All = Table.Combine({S2, B, E}),",
    '    AddGroup = Table.AddColumn(All, "LineGroup", each if [Line] = "Revenue" then "Revenue" else if [Line] = "Inventory Purchase" then "Cost of goods sold" else if [Line] = "Finance Cost - Loan Interest" then "Finance cost" else "Operating expenses", type text),',
    '    AddGroupOrder = Table.AddColumn(AddGroup, "GroupOrder", each if [LineGroup] = "Revenue" then 1 else if [LineGroup] = "Cost of goods sold" then 2 else if [LineGroup] = "Operating expenses" then 3 else 4, Int64.Type),',
    '    LineOrderList = {"Revenue", "Inventory Purchase", "Freight & Logistics", "Packaging", "Marketing Services", "IT Services", "Salaries & Wages", "Rent", "Utilities", "Software Subscriptions", "Digital Advertising", "Travel & Conveyance", "Recruitment", "Professional Fees", "Bank Charges", "Store Expansion", "Finance Cost - Loan Interest"},',
    '    AddLineOrder = Table.AddColumn(AddGroupOrder, "LineOrder", each (List.PositionOf(LineOrderList, [Line]) + 1), Int64.Type),',
    '    AddSigned = Table.AddColumn(AddLineOrder, "SignedAmount", each if [LineGroup] = "Revenue" then [Amount] else -[Amount], type number),',
    '    Typed = Table.TransformColumnTypes(AddSigned, {{"Date", type date}, {"Amount", type number}, {"DepartmentID", type text}, {"Line", type text}})',
    "in",
    "    Typed"]))

# Reconciliation exceptions (DAX calculated table)
tables.append({"name": "Rec_Exceptions",
               "columns": [{"name": n, "type": "calculatedTableColumn", "dataType": t, "sourceColumn": f"[{n}]", "isNameInferred": True,
                            **({"formatString": f} if f else {}), "summarizeBy": "none"}
                           for n, t, f in [("Side", "string", None), ("Date", "dateTime", "dd-mmm-yyyy"), ("Reference", "string", None),
                                           ("Description", "string", None), ("Amount", "double", AMT2), ("Status", "string", None)]],
               "partitions": [{"name": "Rec_Exceptions", "mode": "import", "source": {"type": "calculated", "expression":
                   'UNION ( SELECTCOLUMNS ( FILTER ( Cashbook, Cashbook[IsException] = 1 ), "Side", "Cashbook", "Date", Cashbook[Date], "Reference", Cashbook[Reference], '
                   '"Description", Cashbook[Description], "Amount", Cashbook[NetFlow], "Status", Cashbook[MatchStatus] ), '
                   'SELECTCOLUMNS ( FILTER ( Bank_Statement, Bank_Statement[IsException] = 1 ), "Side", "Bank statement", "Date", Bank_Statement[Date], '
                   '"Reference", Bank_Statement[Reference], "Description", Bank_Statement[Description], "Amount", Bank_Statement[NetFlow], "Status", Bank_Statement[MatchStatus] ) )'}}]})

# ============================================================================= measures
M = []


def meas(name, expr, fmt=AMT, folder=None, desc=None):
    d = {"name": name, "expression": expr, "formatString": fmt}
    if folder:
        d["displayFolder"] = folder
    if desc:
        d["description"] = desc
    M.append(d)


EXCL_FIN = '"Finance Cost - Loan Interest"'
# P&L
meas("Revenue", "SUM ( Sales[NetAmount] )", folder="1 P&L", desc="Net sales excl. GST, duplicate invoice removed")
meas("COGS", 'CALCULATE ( SUM ( Bills[NetAmount] ), Bills[Category] = "Inventory Purchase" )', folder="1 P&L")
meas("Gross Profit", "[Revenue] - [COGS]", folder="1 P&L")
meas("Gross Margin %", "DIVIDE ( [Gross Profit], [Revenue] )", PCT, "1 P&L")
meas("Operating Expenses", f'CALCULATE ( SUM ( Bills[NetAmount] ), Bills[Category] <> "Inventory Purchase" ) + CALCULATE ( SUM ( Expenses[Amount] ), Expenses[Category] <> {EXCL_FIN} )', folder="1 P&L")
meas("Operating Profit", "[Gross Profit] - [Operating Expenses]", folder="1 P&L")
meas("Operating Margin %", "DIVIDE ( [Operating Profit], [Revenue] )", PCT, "1 P&L")
meas("Finance Cost", f"CALCULATE ( SUM ( Expenses[Amount] ), Expenses[Category] = {EXCL_FIN} )", folder="1 P&L")
meas("Profit Before Tax", "[Operating Profit] - [Finance Cost]", folder="1 P&L")
meas("Tax Provision", "[Profit Before Tax] * MAX ( Settings[TaxRate] )", folder="1 P&L")
meas("Net Profit", "[Profit Before Tax] - [Tax Provision]", folder="1 P&L")
meas("Net Margin %", "DIVIDE ( [Net Profit], [Revenue] )", PCT, "1 P&L")
meas("P&L Amount", "SUM ( PnL_Entries[SignedAmount] )", folder="1 P&L", desc="Revenue positive, costs negative; grand total = profit before tax")
# AR / AP
meas("AR Outstanding", "SUM ( Sales[Outstanding] )", folder="2 AR & AP")
meas("AR Overdue", "CALCULATE ( SUM ( Sales[Outstanding] ), Sales[OverdueDays] > 0 )", folder="2 AR & AP")
meas("AR Overdue %", "DIVIDE ( [AR Overdue], [AR Outstanding] )", PCT, "2 AR & AP")
meas("AR Max Days Overdue", "MAX ( Sales[OverdueDays] )", "0", "2 AR & AP")
meas("DSO (days)", "DIVIDE ( [AR Outstanding], SUM ( Sales[Total] ) ) * 365", "0.0", "2 AR & AP")
meas("AP Outstanding", "SUM ( Bills[Outstanding] )", folder="2 AR & AP")
meas("AP Overdue", "CALCULATE ( SUM ( Bills[Outstanding] ), Bills[OverdueDays] > 0 )", folder="2 AR & AP")
meas("AP Overdue %", "DIVIDE ( [AP Overdue], [AP Outstanding] )", PCT, "2 AR & AP")
meas("AP Max Days Overdue", "MAX ( Bills[OverdueDays] )", "0", "2 AR & AP")
meas("DPO (days)", "DIVIDE ( [AP Outstanding], SUM ( Bills[Total] ) ) * 365", "0.0", "2 AR & AP")
# Budget
meas("Revenue Budget", "SUM ( Budget[RevenueBudget] )", folder="3 Budget")
meas("Revenue Variance", "[Revenue] - [Revenue Budget]", folder="3 Budget")
meas("Revenue Variance %", "IF ( [Revenue Budget] = 0, BLANK (), DIVIDE ( [Revenue Variance], [Revenue Budget] ) )", PCT, "3 Budget",
     "Blank when budget is zero (defined zero-budget treatment)")
meas("Expense Budget", "SUM ( Budget[ExpenseBudget] )", folder="3 Budget")
meas("Actual Expense", "SUM ( Bills[NetAmount] ) + SUM ( Expenses[Amount] )", folder="3 Budget", desc="All costs excl. GST incl. COGS, budget basis")
meas("Expense Variance", "[Actual Expense] - [Expense Budget]", folder="3 Budget")
meas("Expense Variance %", "IF ( [Expense Budget] = 0, BLANK (), DIVIDE ( [Expense Variance], [Expense Budget] ) )", PCT, "3 Budget",
     "Blank when budget is zero (defined zero-budget treatment)")
meas("Expense Status", 'IF ( [Expense Budget] = 0, IF ( [Actual Expense] > 0, "Unbudgeted spend", BLANK () ), IF ( [Expense Variance] <= 0, "Favourable", "Unfavourable" ) )',
     "General", "3 Budget")
# Cash
OPEN_CASH = 'CALCULATE ( SUM ( Opening_Balances[OpeningAmount] ), Opening_Balances[Account] = "Cash at Bank - Cashbook" )'
OPEN_BANK = 'CALCULATE ( SUM ( Opening_Balances[OpeningAmount] ), Opening_Balances[Account] = "Cash at Bank - Bank Statement" )'
meas("Cash Inflows", "SUM ( Cashbook[Debit] )", folder="4 Cash")
meas("Cash Outflows", "SUM ( Cashbook[Credit] )", folder="4 Cash")
meas("Net Cash Flow", "[Cash Inflows] - [Cash Outflows]", folder="4 Cash")
meas("Opening Cash", f"VAR d0 = MIN ( DimDate[Date] ) RETURN {OPEN_CASH} + CALCULATE ( SUM ( Cashbook[Debit] ) - SUM ( Cashbook[Credit] ), DimDate[Date] < d0, REMOVEFILTERS ( DimDate ) )", folder="4 Cash")
meas("Closing Cash", f"VAR d1 = MAX ( DimDate[Date] ) RETURN {OPEN_CASH} + CALCULATE ( SUM ( Cashbook[Debit] ) - SUM ( Cashbook[Credit] ), DimDate[Date] <= d1, REMOVEFILTERS ( DimDate ) )", folder="4 Cash")
meas("Bank Closing Balance", f"VAR d1 = MAX ( DimDate[Date] ) RETURN {OPEN_BANK} + CALCULATE ( SUM ( Bank_Statement[Credit] ) - SUM ( Bank_Statement[Debit] ), DimDate[Date] <= d1, REMOVEFILTERS ( DimDate ) )", folder="4 Cash")
meas("Book vs Bank Difference", "[Closing Cash] - [Bank Closing Balance]", folder="4 Cash")
# Bank reconciliation (as at report date, ignores report filters)
meas("Rec: Bank Balance", f"{OPEN_BANK} + CALCULATE ( SUM ( Bank_Statement[Credit] ) - SUM ( Bank_Statement[Debit] ), REMOVEFILTERS () )", AMT2, "5 Bank Rec")
meas("Rec: Deposits in Transit", 'CALCULATE ( SUM ( Cashbook[Debit] ), Cashbook[MatchStatus] = "Deposit in transit", REMOVEFILTERS () )', AMT2, "5 Bank Rec")
meas("Rec: Outstanding Cheques", 'CALCULATE ( SUM ( Cashbook[Credit] ), Cashbook[MatchStatus] = "Outstanding cheque", REMOVEFILTERS () )', AMT2, "5 Bank Rec")
meas("Rec: Adjusted Bank Balance", "[Rec: Bank Balance] + [Rec: Deposits in Transit] - [Rec: Outstanding Cheques]", AMT2, "5 Bank Rec")
meas("Rec: Book Balance", f"{OPEN_CASH} + CALCULATE ( SUM ( Cashbook[Debit] ) - SUM ( Cashbook[Credit] ), REMOVEFILTERS () )", AMT2, "5 Bank Rec")
meas("Rec: Bank Items Not in Books", 'CALCULATE ( SUM ( Bank_Statement[Credit] ) - SUM ( Bank_Statement[Debit] ), Bank_Statement[InBook] = 0, REMOVEFILTERS () )', AMT2, "5 Bank Rec")
meas("Rec: Cashbook Error Correction", 'CALCULATE ( -SUM ( Cashbook[AmountDiff] ), Cashbook[MatchStatus] = "Amount mismatch", REMOVEFILTERS () )', AMT2, "5 Bank Rec")
meas("Rec: Adjusted Book Balance", "[Rec: Book Balance] + [Rec: Bank Items Not in Books] + [Rec: Cashbook Error Correction]", AMT2, "5 Bank Rec")
meas("Rec: Difference", "ROUND ( [Rec: Adjusted Bank Balance] - [Rec: Adjusted Book Balance], 2 )", AMT2, "5 Bank Rec")
meas("Rec: Status", 'IF ( ABS ( [Rec: Difference] ) < 0.01, "RECONCILED", "NOT RECONCILED" )', "General", "5 Bank Rec")
meas("Rec: Exceptions", "COUNTROWS ( Rec_Exceptions )", "0", "5 Bank Rec")
meas("Exception Amount", "SUM ( Rec_Exceptions[Amount] )", AMT2, "5 Bank Rec")
# Forecast (next month), same logic as Excel Cash_Forecast
meas("Forecast Inflows",
     "VAR rd = MAX ( Settings[ReportDate] ) VAR fs = rd + 1 VAR fe = EOMONTH ( rd, 1 ) "
     "VAR dueIn = CALCULATE ( SUM ( Sales[Outstanding] ), REMOVEFILTERS (), Sales[DueDate] >= fs, Sales[DueDate] <= fe ) "
     'VAR b1 = CALCULATE ( SUM ( Sales[Outstanding] ), REMOVEFILTERS (), Sales[AgeingBucket] = "1-30" ) '
     'VAR b2 = CALCULATE ( SUM ( Sales[Outstanding] ), REMOVEFILTERS (), Sales[AgeingBucket] = "31-60" ) '
     'VAR b3 = CALCULATE ( SUM ( Sales[Outstanding] ), REMOVEFILTERS (), Sales[AgeingBucket] = "61-90" ) '
     'VAR b4 = CALCULATE ( SUM ( Sales[Outstanding] ), REMOVEFILTERS (), Sales[AgeingBucket] = "90+" ) '
     "RETURN dueIn * MAX ( Settings[Coll_DueInMonth] ) + b1 * MAX ( Settings[Coll_1_30] ) + b2 * MAX ( Settings[Coll_31_60] ) "
     "+ b3 * MAX ( Settings[Coll_61_90] ) + b4 * MAX ( Settings[Coll_90Plus] )", folder="6 Forecast")
meas("Forecast GST Payable",
     "MAX ( 0, CALCULATE ( SUM ( Sales[Tax] ), REMOVEFILTERS () ) - CALCULATE ( SUM ( Bills[Tax] ), REMOVEFILTERS () ) "
     '- CALCULATE ( SUM ( Expenses[Tax] ), REMOVEFILTERS () ) - CALCULATE ( SUM ( Cashbook[Credit] ), REMOVEFILTERS (), Cashbook[TxnType] = "GST Payment" ) )',
     AMT2, "6 Forecast")
meas("Forecast Outflows",
     "VAR rd = MAX ( Settings[ReportDate] ) VAR fs = rd + 1 VAR fe = EOMONTH ( rd, 1 ) VAR n = MAX ( Settings[RecurringMonths] ) "
     "VAR apDue = CALCULATE ( SUM ( Bills[Outstanding] ), REMOVEFILTERS (), Bills[DueDate] >= fs, Bills[DueDate] <= fe ) "
     "VAR apOver = CALCULATE ( SUM ( Bills[Outstanding] ), REMOVEFILTERS (), Bills[OverdueDays] > 0 ) "
     'VAR recurring = CALCULATE ( SUM ( Expenses[Total] ), REMOVEFILTERS (), Expenses[Category] IN { "Salaries & Wages", "Rent", "Utilities", "Software Subscriptions", '
     '"Digital Advertising", "Finance Cost - Loan Interest", "Bank Charges" }, Expenses[Date] >= EDATE ( fs, -n ), Expenses[Date] <= rd ) / n '
     "VAR recAdj = - ( [Rec: Adjusted Book Balance] - [Rec: Book Balance] ) "
     "RETURN apDue * MAX ( Settings[Pay_DueInMonth] ) + apOver * MAX ( Settings[Pay_Overdue] ) + recurring + [Forecast GST Payable] + MAX ( Settings[ProjectSpend] ) + recAdj",
     folder="6 Forecast")
meas("Forecast Closing Cash", "[Rec: Book Balance] + [Forecast Inflows] - [Forecast Outflows]", folder="6 Forecast")
# Data quality
meas("Duplicate Invoices", "COUNTROWS ( DQ_Duplicate_Invoices ) + 0", "0", "7 Data Quality")
meas("Invoices Loaded", "COUNTROWS ( Sales )", "0", "7 Data Quality")
meas("Sales Total incl GST", "SUM ( Sales[Total] )", AMT2, "7 Data Quality")

tables.append(table("_Measures", [col("Blank", "string", hidden=True)],
                    ["let", '    Source = #table(type table [Blank = text], {})', "in", "    Source"], M))

# ============================================================================= relationships
REL = [
    ("Sales", "CustomerID", "Customer", "CustomerID"),
    ("Sales", "InvoiceDate", "DimDate", "Date"),
    ("Receipts", "InvoiceID", "Sales", "InvoiceID"),
    ("Bills", "VendorID", "Vendor", "VendorID"),
    ("Bills", "DepartmentID", "Department", "DepartmentID"),
    ("Bills", "BillDate", "DimDate", "Date"),
    ("Payments", "BillID", "Bills", "BillID"),
    ("Expenses", "DepartmentID", "Department", "DepartmentID"),
    ("Expenses", "Date", "DimDate", "Date"),
    ("Budget", "DepartmentID", "Department", "DepartmentID"),
    ("Budget", "Month", "DimDate", "Date"),
    ("Cashbook", "Date", "DimDate", "Date"),
    ("Bank_Statement", "Date", "DimDate", "Date"),
    ("PnL_Entries", "Date", "DimDate", "Date"),
    ("PnL_Entries", "DepartmentID", "Department", "DepartmentID"),
]
relationships = [{"name": str(uuid.uuid5(uuid.NAMESPACE_URL, f"{a}.{b}-{c}.{d}")), "fromTable": a, "fromColumn": b,
                  "toTable": c, "toColumn": d} for a, b, c, d in REL]

model = {
    "compatibilityLevel": 1567,
    "model": {
        "culture": "en-IN",
        "defaultPowerBIDataSourceVersion": "powerBI_V3",
        "discourageImplicitMeasures": True,
        "expressions": [{"name": "SourceFolder", "kind": "m", "description": "Folder containing the project CSVs (01_Source_Data). Change it if the project is moved.",
                         "expression": json.dumps(SOURCE_FOLDER_WIN) + ' meta [IsParameterQuery=true, Type="Text", IsParameterQueryRequired=true]'}],
        "tables": tables,
        "relationships": relationships,
        "annotations": [
            {"name": "__PBI_TimeIntelligenceEnabled", "value": "0"},
            {"name": "PBI_QueryOrder", "value": json.dumps(["SourceFolder"] + [t["name"] for t in tables if t["partitions"][0]["source"]["type"] == "m"])},
        ],
    },
}

# ============================================================================= report (legacy report.json layout)
def lit(v):
    if isinstance(v, bool):
        return {"expr": {"Literal": {"Value": "true" if v else "false"}}}
    if isinstance(v, (int, float)):
        return {"expr": {"Literal": {"Value": f"{v}D"}}}
    return {"expr": {"Literal": {"Value": "'" + str(v).replace("'", "''") + "'"}}}


def field(spec):
    """'M:Measure Name' -> (_Measures measure) ; 'Table.Column' -> column"""
    if spec.startswith("M:"):
        return "Measure", "_Measures", spec[2:]
    t, c = spec.split(".", 1)
    return "Column", t, c


class Page:
    def __init__(self, display, ordinal):
        self.display, self.ordinal, self.visuals, self.z = display, ordinal, [], 0

    def add(self, vtype, x, y, w, h, roles=None, title=None, order=None, objects=None, vc_extra=None):
        roles = roles or {}
        aliases, frm, select, proj = {}, [], [], {}
        for role, specs in roles.items():
            proj[role] = []
            for s in specs:
                kind, t, p = field(s)
                if t not in aliases:
                    aliases[t] = f"t{len(aliases)}"
                    frm.append({"Name": aliases[t], "Entity": t, "Type": 0})
                qn = f"{t}.{p}"
                if not any(x["Name"] == qn for x in select):
                    select.append({kind: {"Expression": {"SourceRef": {"Source": aliases[t]}}, "Property": p}, "Name": qn})
                proj[role].append({"queryRef": qn})
        sv = {"visualType": vtype, "drillFilterOtherVisuals": True}
        if roles:
            pq = {"Version": 2, "From": frm, "Select": select}
            if order:
                spec, direction = order
                kind, t, p = field(spec)
                pq["OrderBy"] = [{"Direction": direction, "Expression": {kind: {"Expression": {"SourceRef": {"Source": aliases[t]}}, "Property": p}}}]
            sv["projections"] = proj
            sv["prototypeQuery"] = pq
        if objects:
            sv["objects"] = objects
        vco = {}
        if title:
            vco["title"] = [{"properties": {"show": lit(True), "text": lit(title), "fontSize": lit(11), "bold": lit(True)}}]
        if vtype != "textbox":
            vco["border"] = [{"properties": {"show": lit(True), "color": {"solid": {"color": lit("#D9D9D9")}}, "radius": lit(6)}}]
            vco["background"] = [{"properties": {"show": lit(True), "color": {"solid": {"color": lit("#FFFFFF")}}}}]
        if vc_extra:
            vco.update(vc_extra)
        if vco:
            sv["vcObjects"] = vco
        name = uuid.uuid5(uuid.NAMESPACE_URL, f"{self.display}-{len(self.visuals)}").hex[:20]
        cfg = {"name": name, "layouts": [{"id": 0, "position": {"x": x, "y": y, "z": self.z, "width": w, "height": h}}], "singleVisual": sv}
        self.visuals.append({"x": x, "y": y, "z": self.z, "width": w, "height": h, "config": json.dumps(cfg), "filters": "[]"})
        self.z += 1000

    def text(self, x, y, w, h, runs):
        paras = [{"textRuns": [{"value": t, "textStyle": style}]} for t, style in runs]
        self.add("textbox", x, y, w, h, objects={"general": [{"properties": {"paragraphs": paras}}]})

    def header(self, title, subtitle):
        self.text(16, 8, 1248, 62, [(title, {"fontWeight": "bold", "fontSize": "20pt", "color": "#1F3864"}),
                                    (subtitle, {"fontSize": "10pt", "color": "#595959"})])

    def card(self, x, y, w, h, measure, label):
        self.add("card", x, y, w, h, {"Values": [measure]},
                 objects={"labels": [{"properties": {"labelDisplayUnits": lit(1), "fontSize": lit(18), "color": {"solid": {"color": lit("#1F3864")}}}}],
                          "categoryLabels": [{"properties": {"show": lit(True), "fontSize": lit(10)}}]},
                 vc_extra={"title": [{"properties": {"show": lit(False)}}]})
        # category label shows the measure name; rename via display name is not available in legacy cards, so measure names are business-friendly

    def section(self):
        return {"name": "ReportSection" + uuid.uuid5(uuid.NAMESPACE_URL, self.display).hex[:12], "displayName": self.display,
                "displayOption": 1, "width": 1280, "height": 720, "ordinal": self.ordinal, "config": json.dumps({}),
                "filters": "[]", "visualContainers": self.visuals}


SUB = "Nilgiri Lane Retail Pvt. Ltd. (fictional) | FY 2025-26 | INR | SIMULATED DATA"
MONTH = "DimDate.MonthName"
pages = []

# 1. Executive overview
p = Page("Executive Overview", 0)
p.header("Executive Overview", SUB)
for i, (m, lab) in enumerate([("M:Revenue", ""), ("M:Gross Profit", ""), ("M:Net Profit", ""), ("M:Closing Cash", ""),
                              ("M:AR Outstanding", ""), ("M:AP Outstanding", "")]):
    p.card(16 + i * 208, 78, 200, 92, m, lab)
p.add("lineClusteredColumnComboChart", 16, 180, 624, 260, {"Category": [MONTH], "Y": ["M:Revenue"], "Y2": ["M:Revenue Budget"]},
      "Revenue vs budget by month", order=(MONTH, 1))
p.add("lineChart", 648, 180, 616, 260, {"Category": [MONTH], "Y": ["M:Gross Profit", "M:Net Profit"]}, "Gross profit and net profit by month", order=(MONTH, 1))
p.add("lineChart", 16, 448, 624, 260, {"Category": [MONTH], "Y": ["M:Closing Cash", "M:Bank Closing Balance"]}, "Closing cash: book vs bank", order=(MONTH, 1))
p.add("multiRowCard", 648, 448, 300, 260, {"Values": ["M:Gross Margin %", "M:Operating Margin %", "M:Net Margin %", "M:DSO (days)", "M:DPO (days)"]}, "Ratios")
p.add("multiRowCard", 956, 448, 308, 260, {"Values": ["M:Rec: Status", "M:Revenue Variance %", "M:Expense Variance %", "M:Forecast Closing Cash"]}, "Control & outlook")
pages.append(p)

# 2. AP & AR
p = Page("AP & AR", 1)
p.header("Accounts Receivable & Accounts Payable", "Outstanding balances and ageing as at 31-Mar-2026 (amounts incl. GST)")
for i, m in enumerate(["M:AR Outstanding", "M:AR Overdue", "M:AR Overdue %", "M:AP Outstanding", "M:AP Overdue", "M:AP Overdue %"]):
    p.card(16 + i * 208, 78, 200, 86, m, "")
p.add("clusteredColumnChart", 16, 172, 410, 250, {"Category": ["Sales.AgeingBucket"], "Y": ["M:AR Outstanding"]}, "AR ageing", order=("Sales.AgeingBucket", 1))
p.add("clusteredColumnChart", 434, 172, 410, 250, {"Category": ["Bills.AgeingBucket"], "Y": ["M:AP Outstanding"]}, "AP ageing", order=("Bills.AgeingBucket", 1))
p.add("multiRowCard", 852, 172, 412, 250, {"Values": ["M:DSO (days)", "M:DPO (days)", "M:AR Max Days Overdue", "M:AP Max Days Overdue"]}, "Working capital days")
p.add("tableEx", 16, 430, 624, 278, {"Values": ["Customer.CustomerName", "Customer.Segment", "M:AR Outstanding", "M:AR Overdue", "M:AR Max Days Overdue"]},
      "Customers — outstanding and overdue (sorted by overdue)", order=("M:AR Overdue", 2))
p.add("tableEx", 648, 430, 616, 278, {"Values": ["Vendor.VendorName", "Vendor.Category", "M:AP Outstanding", "M:AP Overdue", "M:AP Max Days Overdue"]},
      "Vendors — outstanding and overdue (sorted by overdue)", order=("M:AP Overdue", 2))
pages.append(p)

# 3. Budget vs Actual
p = Page("Budget vs Actual", 2)
p.header("Budget vs Actual", "Revenue above budget is favourable; expense above budget is unfavourable. Zero budget shows blank %.")
for i, m in enumerate(["M:Revenue", "M:Revenue Budget", "M:Revenue Variance %", "M:Actual Expense", "M:Expense Budget", "M:Expense Variance %"]):
    p.card(16 + i * 208, 78, 200, 86, m, "")
p.add("lineClusteredColumnComboChart", 16, 172, 624, 260, {"Category": [MONTH], "Y": ["M:Revenue"], "Y2": ["M:Revenue Budget"]}, "Monthly revenue vs budget", order=(MONTH, 1))
p.add("clusteredBarChart", 648, 172, 616, 260, {"Category": ["Department.DepartmentName"], "Y": ["M:Expense Budget", "M:Actual Expense"]}, "Expense budget vs actual by department")
p.add("tableEx", 16, 440, 1248, 268, {"Values": ["Department.DepartmentName", "M:Expense Budget", "M:Actual Expense", "M:Expense Variance", "M:Expense Variance %", "M:Expense Status"]},
      "Department variance analysis", order=("M:Expense Variance", 2))
pages.append(p)

# 4. Cash flow
p = Page("Cash Flow", 3)
p.header("Cash Flow & Forecast", "Direct method from the cashbook. Forecast = next month, assumption-based estimate (not a guarantee).")
for i, m in enumerate(["M:Opening Cash", "M:Cash Inflows", "M:Cash Outflows", "M:Closing Cash", "M:Bank Closing Balance", "M:Forecast Closing Cash"]):
    p.card(16 + i * 208, 78, 200, 86, m, "")
p.add("clusteredColumnChart", 16, 172, 624, 260, {"Category": [MONTH], "Y": ["M:Cash Inflows", "M:Cash Outflows"]}, "Monthly inflows vs outflows", order=(MONTH, 1))
p.add("lineChart", 648, 172, 616, 260, {"Category": [MONTH], "Y": ["M:Closing Cash"]}, "Closing cash balance (book)", order=(MONTH, 1))
p.add("pivotTable", 16, 440, 760, 268, {"Rows": ["Cashbook.TxnType"], "Columns": [MONTH], "Values": ["M:Net Cash Flow"]}, "Net cash flow by type and month")
p.add("multiRowCard", 784, 440, 480, 268, {"Values": ["M:Forecast Inflows", "M:Forecast Outflows", "M:Forecast GST Payable", "M:Forecast Closing Cash"]}, "Next-month forecast (April 2026)")
pages.append(p)

# 5. Expense analysis
p = Page("Expense Analysis", 4)
p.header("Expense Analysis", "Amounts excl. GST. Use the department slicer to filter.")
p.add("slicer", 16, 78, 300, 86, {"Values": ["Department.DepartmentName"]}, "Department",
      objects={"data": [{"properties": {"mode": lit("Dropdown")}}]})
for i, m in enumerate(["M:Operating Expenses", "M:Finance Cost", "M:Actual Expense"]):
    p.card(324 + i * 208, 78, 200, 86, m, "")
p.add("columnChart", 16, 172, 760, 280, {"Category": [MONTH], "Y": ["M:P&L Amount"], "Series": ["PnL_Entries.LineGroup"]},
      "Monthly P&L lines (revenue +, costs −)", order=(MONTH, 1))
p.add("clusteredBarChart", 784, 172, 480, 280, {"Category": ["Expenses.Category"], "Y": ["M:Actual Expense"]}, "Expenses by category (Expenses table)",
      order=("M:Actual Expense", 2))
p.add("pivotTable", 16, 460, 1248, 248, {"Rows": ["Department.DepartmentName"], "Columns": [MONTH], "Values": ["M:Actual Expense"]},
      "Total cost by department and month (expenses + vendor bills)")
pages.append(p)

# 6. P&L, reconciliation and data quality
p = Page("P&L & Reconciliation", 5)
p.header("P&L Statement, Bank Reconciliation & Data Quality", "Bank reconciliation as at 31-Mar-2026. Source data is never changed to force a match.")
p.add("pivotTable", 16, 78, 620, 400, {"Rows": ["PnL_Entries.LineGroup", "PnL_Entries.Line"], "Values": ["M:P&L Amount"]},
      "P&L by line (grand total = profit before tax)")
p.add("multiRowCard", 644, 78, 620, 220, {"Values": ["M:Rec: Bank Balance", "M:Rec: Deposits in Transit", "M:Rec: Outstanding Cheques", "M:Rec: Adjusted Bank Balance",
                                                      "M:Rec: Book Balance", "M:Rec: Bank Items Not in Books", "M:Rec: Cashbook Error Correction",
                                                      "M:Rec: Adjusted Book Balance", "M:Rec: Difference", "M:Rec: Status"]}, "Bank reconciliation statement")
p.add("tableEx", 644, 306, 620, 172, {"Values": ["Rec_Exceptions.Side", "Rec_Exceptions.Date", "Rec_Exceptions.Reference", "Rec_Exceptions.Status", "M:Exception Amount"]},
      "Reconciling items", order=("Rec_Exceptions.Date", 1))
p.add("tableEx", 16, 486, 620, 222, {"Values": ["DQ_Duplicate_Invoices.InvoiceID", "DQ_Duplicate_Invoices.CustomerID", "DQ_Duplicate_Invoices.Total", "DQ_Duplicate_Invoices.Rows"]},
      "Data quality: duplicate invoice IDs (kept once in the model)")
p.add("multiRowCard", 644, 486, 620, 222, {"Values": ["M:Invoices Loaded", "M:Duplicate Invoices", "M:Sales Total incl GST", "M:Rec: Exceptions"]}, "Data quality counts")
pages.append(p)

report = {
    "config": json.dumps({"version": "5.59", "themeCollection": {}, "activeSectionIndex": 0,
                          "settings": {"useStylableVisualContainerHeader": True, "exportDataMode": 1}}),
    "layoutOptimization": 0,
    "filters": "[]",
    "sections": [pg.section() for pg in pages],
}


# ============================================================================= write PBIP
def wjson(path, obj):
    os.makedirs(os.path.dirname(path), exist_ok=True)
    with open(path, "w", encoding="utf-8") as f:
        json.dump(obj, f, indent=2, ensure_ascii=False)


def platform(kind):
    return {"$schema": "https://developer.microsoft.com/json-schemas/fabric/gitIntegration/platformProperties/2.0.0/schema.json",
            "metadata": {"type": kind, "displayName": NAME},
            "config": {"version": "2.0", "logicalId": str(uuid.uuid5(uuid.NAMESPACE_URL, NAME + kind))}}


sm = os.path.join(OUT, f"{NAME}.SemanticModel")
rp = os.path.join(OUT, f"{NAME}.Report")
for d in (sm, rp):
    # Replace the definition files. Power BI's local data cache (.pbi/cache.abf) is kept; it is refreshed on the next refresh.
    for f in ("model.bim", "definition.pbism", ".platform", "report.json", "definition.pbir", "diagramLayout.json"):
        if os.path.exists(os.path.join(d, f)):
            os.remove(os.path.join(d, f))
# When Power BI Desktop saves the project it converts the report to the PBIR folder format (Report/definition/).
# A rebuild writes the legacy report.json again, so the saved PBIR copy is removed to avoid two report definitions.
if os.path.isdir(os.path.join(rp, "definition")):
    shutil.rmtree(os.path.join(rp, "definition"))
wjson(os.path.join(sm, "model.bim"), model)
wjson(os.path.join(sm, "definition.pbism"), {"version": "1.0", "settings": {}})
wjson(os.path.join(sm, ".platform"), platform("SemanticModel"))
wjson(os.path.join(rp, "report.json"), report)
wjson(os.path.join(rp, "definition.pbir"), {"version": "4.0", "datasetReference": {"byPath": {"path": f"../{NAME}.SemanticModel"}}})
wjson(os.path.join(rp, ".platform"), platform("Report"))
wjson(os.path.join(OUT, f"{NAME}.pbip"), {"version": "1.0", "artifacts": [{"report": {"path": f"{NAME}.Report"}}],
                                          "settings": {"enableAutoRecovery": True}})
with open(os.path.join(OUT, ".gitignore"), "w") as f:
    f.write("**/.pbi/localSettings.json\n**/.pbi/cache.abf\n")
print(f"Wrote {NAME}.pbip: {len(tables)} tables, {len(relationships)} relationships, {len(M)} measures, {len(pages)} pages, "
      f"{sum(len(pg.visuals) for pg in pages)} visuals")
