# Data Model & Relationship Map — FPA_Dashboard

Generated from `model.bim` by `scripts/export_model_docs.py`.

## Relationship map

All relationships are many-to-one (many side → one side), with single-direction filtering from the one side.

```
Customer   1 ──< Sales[CustomerID]       Sales 1 ──< Receipts[InvoiceID]
Vendor     1 ──< Bills[VendorID]         Bills 1 ──< Payments[BillID]
Department 1 ──< Bills | Expenses | Budget | PnL_Entries   (DepartmentID)
DimDate    1 ──< Sales[InvoiceDate] | Bills[BillDate] | Expenses[Date] | Cashbook[Date]
                 | Bank_Statement[Date] | Budget[Month] | PnL_Entries[Date]
Stand-alone: Settings (assumptions), Opening_Balances, Rec_Exceptions, DQ_Duplicate_Invoices, _Measures
```

| From (many) | To (one) |
|---|---|
| Sales[CustomerID] | Customer[CustomerID] |
| Sales[InvoiceDate] | DimDate[Date] |
| Receipts[InvoiceID] | Sales[InvoiceID] |
| Bills[VendorID] | Vendor[VendorID] |
| Bills[DepartmentID] | Department[DepartmentID] |
| Bills[BillDate] | DimDate[Date] |
| Payments[BillID] | Bills[BillID] |
| Expenses[DepartmentID] | Department[DepartmentID] |
| Expenses[Date] | DimDate[Date] |
| Budget[DepartmentID] | Department[DepartmentID] |
| Budget[Month] | DimDate[Date] |
| Cashbook[Date] | DimDate[Date] |
| Bank_Statement[Date] | DimDate[Date] |
| PnL_Entries[Date] | DimDate[Date] |
| PnL_Entries[DepartmentID] | Department[DepartmentID] |

**Design notes**

- Receipts link to Sales through `InvoiceID` only (and Payments to Bills through `BillID`). They have no direct date relationship, so there are no ambiguous filter paths. Invoice ageing uses the invoice due date against `Settings[ReportDate]`.
- `Sales` is de-duplicated in Power Query (`Table.Distinct` on InvoiceID), so the one-side key is unique. The removed duplicate is listed in `DQ_Duplicate_Invoices`.
- `Settings` is a one-row table with the same assumptions as the Excel `Assumptions` sheet (report date, tax rate, bank date tolerance, forecast percentages).
- `PnL_Entries` combines revenue (Sales), vendor bills and expenses into one table with a P&L line and group, which drives the P&L matrix and the monthly P&L chart.
- `Rec_Exceptions` is a DAX calculated table of all cashbook and bank items that are not plain matches (the reconciling items).

## Tables

| Table | Source | Rows of note | Columns (calculated in *italics*) |
|---|---|---|---|
| Customer | CSV: `Customer_Master.csv` |  | CustomerID, CustomerName, Segment, CreditTerms |
| Vendor | CSV: `Vendor_Master.csv` |  | VendorID, VendorName, Category, PaymentTerms |
| Department | CSV: `Department_Master.csv` |  | DepartmentID, DepartmentName |
| Opening_Balances (hidden) | CSV: `Opening_Balances.csv` |  | AsOfDate, Account, OpeningAmount |
| Sales | CSV: `Sales_Invoices.csv` | duplicate InvoiceID removed | InvoiceID, CustomerID, InvoiceDate, DueDate, NetAmount, Tax, Total, *Received*, *Outstanding*, *OverdueDays*, *AgeingBucket*, *BucketOrder*, *Status* |
| DQ_Duplicate_Invoices | CSV: `Sales_Invoices.csv` | IDs that occur more than once | InvoiceID, CustomerID, InvoiceDate, Total, Rows |
| Receipts | CSV: `Customer_Receipts.csv` |  | ReceiptID, CustomerID, InvoiceID, ReceiptDate, Amount, Mode |
| Bills | CSV: `Vendor_Invoices.csv` |  | BillID, VendorID, BillDate, DueDate, DepartmentID, Category, NetAmount, Tax, Total, *Paid*, *Outstanding*, *OverdueDays*, *AgeingBucket*, *BucketOrder*, *Status* |
| Payments | CSV: `Vendor_Payments.csv` |  | PaymentID, VendorID, BillID, PaymentDate, Amount, Mode |
| Expenses | CSV: `Expenses.csv` |  | ExpenseID, Date, DepartmentID, Category, Description, Amount, Tax, Total |
| Bank_Statement | CSV: `Bank_Statement.csv` |  | BankTxnID, Date, Description, Debit, Credit, Reference, *NetFlow*, *InBook*, *BookNetFlow*, *AmountDiff*, *MatchStatus*, *IsException* |
| Cashbook | CSV: `Cashbook.csv` |  | BookTxnID, Date, Description, Debit, Credit, Reference, TxnType, *NetFlow*, *InBank*, *BankDate*, *BankNetFlow*, *AmountDiff*, *DayLag*, *MatchStatus*, *IsException* |
| Budget | CSV: `Monthly_Budget.csv` |  | Month, DepartmentID, RevenueBudget, ExpenseBudget |
| DimDate | Power Query (generated) | 1-Apr-2025 to 31-Mar-2026 | Date, MonthStart, MonthName, MonthKey, FYMonthNo, FYQuarter, FinancialYear |
| Settings (hidden) | Power Query (generated) | 1 row | ReportDate, TaxRate, DateTolerance, Coll_DueInMonth, Coll_1_30, Coll_31_60, Coll_61_90, Coll_90Plus, Pay_DueInMonth, Pay_Overdue, RecurringMonths, ProjectSpend |
| PnL_Entries | Power Query: Sales + Bills + Expenses |  | Date, DepartmentID, Line, LineGroup, Amount, SignedAmount, GroupOrder, LineOrder |
| Rec_Exceptions | DAX calculated table |  | Side, Date, Reference, Description, Amount, Status |
| _Measures | Power Query (generated) | measure container | Blank |

## Parameter

`SourceFolder` (Power Query parameter) is the folder with the project CSVs. Its default is `"C:\\Users\\555\\Finance-Project\\01_Source_Data\\"`. If the project folder is moved, change it in *Transform data → Manage parameters*, then click *Refresh*.
