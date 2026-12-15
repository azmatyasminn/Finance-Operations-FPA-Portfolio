# DAX Measures — FPA_Dashboard

Generated from `FPA_Dashboard.SemanticModel/model.bim` by `scripts/export_model_docs.py`. All measures live in the `_Measures` table, grouped by display folder. Business rules match the Excel model (`02_Excel_Model`); `08_Testing/PowerBI_Test_Report.md` shows that both give the same results.

## 1 P&L

### Revenue
_Net sales excl. GST, duplicate invoice removed_  
Format: `#,0`

```dax
Revenue =
SUM ( Sales[NetAmount] )
```

### COGS
Format: `#,0`

```dax
COGS =
CALCULATE ( SUM ( Bills[NetAmount] ), Bills[Category] = "Inventory Purchase" )
```

### Gross Profit
Format: `#,0`

```dax
Gross Profit =
[Revenue] - [COGS]
```

### Gross Margin %
Format: `0.0%`

```dax
Gross Margin % =
DIVIDE ( [Gross Profit], [Revenue] )
```

### Operating Expenses
Format: `#,0`

```dax
Operating Expenses =
CALCULATE ( SUM ( Bills[NetAmount] ), Bills[Category] <> "Inventory Purchase" ) + CALCULATE ( SUM ( Expenses[Amount] ), Expenses[Category] <> "Finance Cost - Loan Interest" )
```

### Operating Profit
Format: `#,0`

```dax
Operating Profit =
[Gross Profit] - [Operating Expenses]
```

### Operating Margin %
Format: `0.0%`

```dax
Operating Margin % =
DIVIDE ( [Operating Profit], [Revenue] )
```

### Finance Cost
Format: `#,0`

```dax
Finance Cost =
CALCULATE ( SUM ( Expenses[Amount] ), Expenses[Category] = "Finance Cost - Loan Interest" )
```

### Profit Before Tax
Format: `#,0`

```dax
Profit Before Tax =
[Operating Profit] - [Finance Cost]
```

### Tax Provision
Format: `#,0`

```dax
Tax Provision =
[Profit Before Tax] * MAX ( Settings[TaxRate] )
```

### Net Profit
Format: `#,0`

```dax
Net Profit =
[Profit Before Tax] - [Tax Provision]
```

### Net Margin %
Format: `0.0%`

```dax
Net Margin % =
DIVIDE ( [Net Profit], [Revenue] )
```

### P&L Amount
_Revenue positive, costs negative; grand total = profit before tax_  
Format: `#,0`

```dax
P&L Amount =
SUM ( PnL_Entries[SignedAmount] )
```

## 2 AR & AP

### AR Outstanding
Format: `#,0`

```dax
AR Outstanding =
SUM ( Sales[Outstanding] )
```

### AR Overdue
Format: `#,0`

```dax
AR Overdue =
CALCULATE ( SUM ( Sales[Outstanding] ), Sales[OverdueDays] > 0 )
```

### AR Overdue %
Format: `0.0%`

```dax
AR Overdue % =
DIVIDE ( [AR Overdue], [AR Outstanding] )
```

### AR Max Days Overdue
Format: `0`

```dax
AR Max Days Overdue =
MAX ( Sales[OverdueDays] )
```

### DSO (days)
Format: `0.0`

```dax
DSO (days) =
DIVIDE ( [AR Outstanding], SUM ( Sales[Total] ) ) * 365
```

### AP Outstanding
Format: `#,0`

```dax
AP Outstanding =
SUM ( Bills[Outstanding] )
```

### AP Overdue
Format: `#,0`

```dax
AP Overdue =
CALCULATE ( SUM ( Bills[Outstanding] ), Bills[OverdueDays] > 0 )
```

### AP Overdue %
Format: `0.0%`

```dax
AP Overdue % =
DIVIDE ( [AP Overdue], [AP Outstanding] )
```

### AP Max Days Overdue
Format: `0`

```dax
AP Max Days Overdue =
MAX ( Bills[OverdueDays] )
```

### DPO (days)
Format: `0.0`

```dax
DPO (days) =
DIVIDE ( [AP Outstanding], SUM ( Bills[Total] ) ) * 365
```

## 3 Budget

### Revenue Budget
Format: `#,0`

```dax
Revenue Budget =
SUM ( Budget[RevenueBudget] )
```

### Revenue Variance
Format: `#,0`

```dax
Revenue Variance =
[Revenue] - [Revenue Budget]
```

### Revenue Variance %
_Blank when budget is zero (defined zero-budget treatment)_  
Format: `0.0%`

```dax
Revenue Variance % =
IF ( [Revenue Budget] = 0, BLANK (), DIVIDE ( [Revenue Variance], [Revenue Budget] ) )
```

### Expense Budget
Format: `#,0`

```dax
Expense Budget =
SUM ( Budget[ExpenseBudget] )
```

### Actual Expense
_All costs excl. GST incl. COGS, budget basis_  
Format: `#,0`

```dax
Actual Expense =
SUM ( Bills[NetAmount] ) + SUM ( Expenses[Amount] )
```

### Expense Variance
Format: `#,0`

```dax
Expense Variance =
[Actual Expense] - [Expense Budget]
```

### Expense Variance %
_Blank when budget is zero (defined zero-budget treatment)_  
Format: `0.0%`

```dax
Expense Variance % =
IF ( [Expense Budget] = 0, BLANK (), DIVIDE ( [Expense Variance], [Expense Budget] ) )
```

### Expense Status
Format: `General`

```dax
Expense Status =
IF ( [Expense Budget] = 0, IF ( [Actual Expense] > 0, "Unbudgeted spend", BLANK () ), IF ( [Expense Variance] <= 0, "Favourable", "Unfavourable" ) )
```

## 4 Cash

### Cash Inflows
Format: `#,0`

```dax
Cash Inflows =
SUM ( Cashbook[Debit] )
```

### Cash Outflows
Format: `#,0`

```dax
Cash Outflows =
SUM ( Cashbook[Credit] )
```

### Net Cash Flow
Format: `#,0`

```dax
Net Cash Flow =
[Cash Inflows] - [Cash Outflows]
```

### Opening Cash
Format: `#,0`

```dax
Opening Cash =
VAR d0 = MIN ( DimDate[Date] ) RETURN CALCULATE ( SUM ( Opening_Balances[OpeningAmount] ), Opening_Balances[Account] = "Cash at Bank - Cashbook" ) + CALCULATE ( SUM ( Cashbook[Debit] ) - SUM ( Cashbook[Credit] ), DimDate[Date] < d0, REMOVEFILTERS ( DimDate ) )
```

### Closing Cash
Format: `#,0`

```dax
Closing Cash =
VAR d1 = MAX ( DimDate[Date] ) RETURN CALCULATE ( SUM ( Opening_Balances[OpeningAmount] ), Opening_Balances[Account] = "Cash at Bank - Cashbook" ) + CALCULATE ( SUM ( Cashbook[Debit] ) - SUM ( Cashbook[Credit] ), DimDate[Date] <= d1, REMOVEFILTERS ( DimDate ) )
```

### Bank Closing Balance
Format: `#,0`

```dax
Bank Closing Balance =
VAR d1 = MAX ( DimDate[Date] ) RETURN CALCULATE ( SUM ( Opening_Balances[OpeningAmount] ), Opening_Balances[Account] = "Cash at Bank - Bank Statement" ) + CALCULATE ( SUM ( Bank_Statement[Credit] ) - SUM ( Bank_Statement[Debit] ), DimDate[Date] <= d1, REMOVEFILTERS ( DimDate ) )
```

### Book vs Bank Difference
Format: `#,0`

```dax
Book vs Bank Difference =
[Closing Cash] - [Bank Closing Balance]
```

## 5 Bank Rec

### Rec: Bank Balance
Format: `#,0.00`

```dax
Rec: Bank Balance =
CALCULATE ( SUM ( Opening_Balances[OpeningAmount] ), Opening_Balances[Account] = "Cash at Bank - Bank Statement" ) + CALCULATE ( SUM ( Bank_Statement[Credit] ) - SUM ( Bank_Statement[Debit] ), REMOVEFILTERS () )
```

### Rec: Deposits in Transit
Format: `#,0.00`

```dax
Rec: Deposits in Transit =
CALCULATE ( SUM ( Cashbook[Debit] ), Cashbook[MatchStatus] = "Deposit in transit", REMOVEFILTERS () )
```

### Rec: Outstanding Cheques
Format: `#,0.00`

```dax
Rec: Outstanding Cheques =
CALCULATE ( SUM ( Cashbook[Credit] ), Cashbook[MatchStatus] = "Outstanding cheque", REMOVEFILTERS () )
```

### Rec: Adjusted Bank Balance
Format: `#,0.00`

```dax
Rec: Adjusted Bank Balance =
[Rec: Bank Balance] + [Rec: Deposits in Transit] - [Rec: Outstanding Cheques]
```

### Rec: Book Balance
Format: `#,0.00`

```dax
Rec: Book Balance =
CALCULATE ( SUM ( Opening_Balances[OpeningAmount] ), Opening_Balances[Account] = "Cash at Bank - Cashbook" ) + CALCULATE ( SUM ( Cashbook[Debit] ) - SUM ( Cashbook[Credit] ), REMOVEFILTERS () )
```

### Rec: Bank Items Not in Books
Format: `#,0.00`

```dax
Rec: Bank Items Not in Books =
CALCULATE ( SUM ( Bank_Statement[Credit] ) - SUM ( Bank_Statement[Debit] ), Bank_Statement[InBook] = 0, REMOVEFILTERS () )
```

### Rec: Cashbook Error Correction
Format: `#,0.00`

```dax
Rec: Cashbook Error Correction =
CALCULATE ( -SUM ( Cashbook[AmountDiff] ), Cashbook[MatchStatus] = "Amount mismatch", REMOVEFILTERS () )
```

### Rec: Adjusted Book Balance
Format: `#,0.00`

```dax
Rec: Adjusted Book Balance =
[Rec: Book Balance] + [Rec: Bank Items Not in Books] + [Rec: Cashbook Error Correction]
```

### Rec: Difference
Format: `#,0.00`

```dax
Rec: Difference =
ROUND ( [Rec: Adjusted Bank Balance] - [Rec: Adjusted Book Balance], 2 )
```

### Rec: Status
Format: `General`

```dax
Rec: Status =
IF ( ABS ( [Rec: Difference] ) < 0.01, "RECONCILED", "NOT RECONCILED" )
```

### Rec: Exceptions
Format: `0`

```dax
Rec: Exceptions =
COUNTROWS ( Rec_Exceptions )
```

### Exception Amount
Format: `#,0.00`

```dax
Exception Amount =
SUM ( Rec_Exceptions[Amount] )
```

## 6 Forecast

### Forecast Inflows
Format: `#,0`

```dax
Forecast Inflows =
VAR rd = MAX ( Settings[ReportDate] ) VAR fs = rd + 1 VAR fe = EOMONTH ( rd, 1 ) VAR dueIn = CALCULATE ( SUM ( Sales[Outstanding] ), REMOVEFILTERS (), Sales[DueDate] >= fs, Sales[DueDate] <= fe ) VAR b1 = CALCULATE ( SUM ( Sales[Outstanding] ), REMOVEFILTERS (), Sales[AgeingBucket] = "1-30" ) VAR b2 = CALCULATE ( SUM ( Sales[Outstanding] ), REMOVEFILTERS (), Sales[AgeingBucket] = "31-60" ) VAR b3 = CALCULATE ( SUM ( Sales[Outstanding] ), REMOVEFILTERS (), Sales[AgeingBucket] = "61-90" ) VAR b4 = CALCULATE ( SUM ( Sales[Outstanding] ), REMOVEFILTERS (), Sales[AgeingBucket] = "90+" ) RETURN dueIn * MAX ( Settings[Coll_DueInMonth] ) + b1 * MAX ( Settings[Coll_1_30] ) + b2 * MAX ( Settings[Coll_31_60] ) + b3 * MAX ( Settings[Coll_61_90] ) + b4 * MAX ( Settings[Coll_90Plus] )
```

### Forecast GST Payable
Format: `#,0.00`

```dax
Forecast GST Payable =
MAX ( 0, CALCULATE ( SUM ( Sales[Tax] ), REMOVEFILTERS () ) - CALCULATE ( SUM ( Bills[Tax] ), REMOVEFILTERS () ) - CALCULATE ( SUM ( Expenses[Tax] ), REMOVEFILTERS () ) - CALCULATE ( SUM ( Cashbook[Credit] ), REMOVEFILTERS (), Cashbook[TxnType] = "GST Payment" ) )
```

### Forecast Outflows
Format: `#,0`

```dax
Forecast Outflows =
VAR rd = MAX ( Settings[ReportDate] ) VAR fs = rd + 1 VAR fe = EOMONTH ( rd, 1 ) VAR n = MAX ( Settings[RecurringMonths] ) VAR apDue = CALCULATE ( SUM ( Bills[Outstanding] ), REMOVEFILTERS (), Bills[DueDate] >= fs, Bills[DueDate] <= fe ) VAR apOver = CALCULATE ( SUM ( Bills[Outstanding] ), REMOVEFILTERS (), Bills[OverdueDays] > 0 ) VAR recurring = CALCULATE ( SUM ( Expenses[Total] ), REMOVEFILTERS (), Expenses[Category] IN { "Salaries & Wages", "Rent", "Utilities", "Software Subscriptions", "Digital Advertising", "Finance Cost - Loan Interest", "Bank Charges" }, Expenses[Date] >= EDATE ( fs, -n ), Expenses[Date] <= rd ) / n VAR recAdj = - ( [Rec: Adjusted Book Balance] - [Rec: Book Balance] ) RETURN apDue * MAX ( Settings[Pay_DueInMonth] ) + apOver * MAX ( Settings[Pay_Overdue] ) + recurring + [Forecast GST Payable] + MAX ( Settings[ProjectSpend] ) + recAdj
```

### Forecast Closing Cash
Format: `#,0`

```dax
Forecast Closing Cash =
[Rec: Book Balance] + [Forecast Inflows] - [Forecast Outflows]
```

## 7 Data Quality

### Duplicate Invoices
Format: `0`

```dax
Duplicate Invoices =
COUNTROWS ( DQ_Duplicate_Invoices ) + 0
```

### Invoices Loaded
Format: `0`

```dax
Invoices Loaded =
COUNTROWS ( Sales )
```

### Sales Total incl GST
Format: `#,0.00`

```dax
Sales Total incl GST =
SUM ( Sales[Total] )
```

## Calculated columns

### Sales[Received]

```dax
SUMX ( RELATEDTABLE ( Receipts ), Receipts[Amount] ) + 0
```

### Sales[Outstanding]

```dax
ROUND ( Sales[Total] - Sales[Received], 2 )
```

### Sales[OverdueDays]

```dax
VAR rd = MAX ( Settings[ReportDate] ) RETURN IF ( Sales[Outstanding] > 0 && Sales[DueDate] < rd, DATEDIFF ( Sales[DueDate], rd, DAY ), 0 )
```

### Sales[AgeingBucket]

```dax
VAR d = Sales[OverdueDays] RETURN SWITCH ( TRUE (), Sales[Outstanding] <= 0, "Settled", d = 0, "Not due", d <= 30, "1-30", d <= 60, "31-60", d <= 90, "61-90", "90+" )
```

### Sales[BucketOrder]

```dax
VAR d = Sales[OverdueDays] RETURN SWITCH ( TRUE (), Sales[Outstanding] <= 0, 6, d = 0, 1, d <= 30, 2, d <= 60, 3, d <= 90, 4, 5 )
```

### Sales[Status]

```dax
IF ( Sales[Outstanding] <= 0, "Paid", IF ( Sales[Received] = 0, "Unpaid", "Partially paid" ) )
```

### Bills[Paid]

```dax
SUMX ( RELATEDTABLE ( Payments ), Payments[Amount] ) + 0
```

### Bills[Outstanding]

```dax
ROUND ( Bills[Total] - Bills[Paid], 2 )
```

### Bills[OverdueDays]

```dax
VAR rd = MAX ( Settings[ReportDate] ) RETURN IF ( Bills[Outstanding] > 0 && Bills[DueDate] < rd, DATEDIFF ( Bills[DueDate], rd, DAY ), 0 )
```

### Bills[AgeingBucket]

```dax
VAR d = Bills[OverdueDays] RETURN SWITCH ( TRUE (), Bills[Outstanding] <= 0, "Settled", d = 0, "Not due", d <= 30, "1-30", d <= 60, "31-60", d <= 90, "61-90", "90+" )
```

### Bills[BucketOrder]

```dax
VAR d = Bills[OverdueDays] RETURN SWITCH ( TRUE (), Bills[Outstanding] <= 0, 6, d = 0, 1, d <= 30, 2, d <= 60, 3, d <= 90, 4, 5 )
```

### Bills[Status]

```dax
IF ( Bills[Outstanding] <= 0, "Paid", IF ( Bills[Paid] = 0, "Unpaid", "Partially paid" ) )
```

### Bank_Statement[NetFlow]

```dax
Bank_Statement[Credit] - Bank_Statement[Debit]
```

### Bank_Statement[InBook]

```dax
VAR r = Bank_Statement[Reference] RETURN COUNTROWS ( FILTER ( ALL ( Cashbook[Reference], Cashbook[Debit], Cashbook[Credit] ), Cashbook[Reference] = r ) ) + 0
```

### Bank_Statement[BookNetFlow]

```dax
VAR r = Bank_Statement[Reference] RETURN SUMX ( FILTER ( ALL ( Cashbook[Reference], Cashbook[Debit], Cashbook[Credit] ), Cashbook[Reference] = r ), Cashbook[Debit] - Cashbook[Credit] ) + 0
```

### Bank_Statement[AmountDiff]

```dax
IF ( Bank_Statement[InBook] = 0, 0, ROUND ( Bank_Statement[NetFlow] - Bank_Statement[BookNetFlow], 2 ) )
```

### Bank_Statement[MatchStatus]

```dax
SWITCH ( TRUE (), Bank_Statement[InBook] = 0, IF ( SEARCH ( "SERVICE CHARGES", Bank_Statement[Description], 1, 0 ) > 0, "Bank charges not in books", IF ( Bank_Statement[Debit] > 0, "Direct debit not in books", "Direct credit not in books" ) ), Bank_Statement[AmountDiff] <> 0, "Amount mismatch", "Matched" )
```

### Bank_Statement[IsException]

```dax
IF ( Bank_Statement[MatchStatus] IN { "Matched", "Amount mismatch" }, 0, 1 )
```

### Cashbook[NetFlow]

```dax
Cashbook[Debit] - Cashbook[Credit]
```

### Cashbook[InBank]

```dax
VAR r = Cashbook[Reference] RETURN COUNTROWS ( FILTER ( ALL ( Bank_Statement[Reference], Bank_Statement[Date], Bank_Statement[Debit], Bank_Statement[Credit] ), Bank_Statement[Reference] = r ) ) + 0
```

### Cashbook[BankDate]

```dax
VAR r = Cashbook[Reference] RETURN MINX ( FILTER ( ALL ( Bank_Statement[Reference], Bank_Statement[Date], Bank_Statement[Debit], Bank_Statement[Credit] ), Bank_Statement[Reference] = r ), Bank_Statement[Date] )
```

### Cashbook[BankNetFlow]

```dax
VAR r = Cashbook[Reference] RETURN SUMX ( FILTER ( ALL ( Bank_Statement[Reference], Bank_Statement[Date], Bank_Statement[Debit], Bank_Statement[Credit] ), Bank_Statement[Reference] = r ), Bank_Statement[Credit] - Bank_Statement[Debit] ) + 0
```

### Cashbook[AmountDiff]

```dax
IF ( Cashbook[InBank] = 0, 0, ROUND ( Cashbook[NetFlow] - Cashbook[BankNetFlow], 2 ) )
```

### Cashbook[DayLag]

```dax
IF ( Cashbook[InBank] = 0, BLANK (), DATEDIFF ( Cashbook[Date], Cashbook[BankDate], DAY ) )
```

### Cashbook[MatchStatus]

```dax
VAR rd = MAX ( Settings[ReportDate] ) VAR tol = MAX ( Settings[DateTolerance] ) RETURN SWITCH ( TRUE (), Cashbook[InBank] = 0, IF ( DATEDIFF ( Cashbook[Date], rd, DAY ) > tol, "Unmatched - investigate", IF ( Cashbook[NetFlow] > 0, "Deposit in transit", "Outstanding cheque" ) ), Cashbook[AmountDiff] <> 0, "Amount mismatch", Cashbook[DayLag] > tol, "Date outside tolerance", Cashbook[DayLag] > 0, "Matched - timing difference", "Matched" )
```

### Cashbook[IsException]

```dax
IF ( Cashbook[MatchStatus] IN { "Matched", "Matched - timing difference" }, 0, 1 )
```

## Calculated table: Rec_Exceptions

```dax
UNION ( SELECTCOLUMNS ( FILTER ( Cashbook, Cashbook[IsException] = 1 ), "Side", "Cashbook", "Date", Cashbook[Date], "Reference", Cashbook[Reference], "Description", Cashbook[Description], "Amount", Cashbook[NetFlow], "Status", Cashbook[MatchStatus] ), SELECTCOLUMNS ( FILTER ( Bank_Statement, Bank_Statement[IsException] = 1 ), "Side", "Bank statement", "Date", Bank_Statement[Date], "Reference", Bank_Statement[Reference], "Description", Bank_Statement[Description], "Amount", Bank_Statement[NetFlow], "Status", Bank_Statement[MatchStatus] ) )
```

