# Interview Preparation — Finance Operations & FP&A Project

Answers use this project's real model numbers (synthetic company, FY 2025-26). Speak in the order **concept → how I built it → the number → the business meaning**.

---

## A. The 60-second project pitch

> "I built a finance reporting prototype for a fictional Indian retailer using synthetic data, so I could practise the whole month-end cycle end to end. From 12 linked tables I built AP and AR ageing, a bank reconciliation, a monthly P&L, budget vs actual and a cash forecast in Excel. Then I built a Power BI dashboard on the same data. The key results: the company made a 42% gross margin but only 6.4% at the operating level. The bank reconciled to zero with seven reconciling items. And 60% of receivables were overdue, which is why ₹28 lakh of profit didn't turn into cash. I tested everything twice: a Python script recalculates the Excel results, and 299 checks prove Power BI matches Excel."

---

## B. Accounts Payable

**Q1. What is AP ageing and how did you calculate it?**
AP ageing groups unpaid supplier bills by how many days they are past their due date. For each bill: outstanding = bill total − payments allocated to that bill, and days overdue = report date (31-Mar-2026) − due date, only if something is still outstanding. The buckets are Not due, 1-30, 31-60, 61-90 and 90+. In the model AP was ₹63.95 lakh, of which 42.7% was overdue. I added a check that the bucket total equals the AP ledger total.

**Q2. How do you handle a partial payment?**
At document level, not supplier level. BILL-2526-0062 was ₹50,000 and ₹20,000 was paid, so ₹30,000 stays open and keeps ageing (10 days overdue). If payments were matched only by supplier, an old unpaid bill could hide behind a recent payment.

**Q3. Some overdue bills were not paid on purpose. How did you treat them?**
Disputed or withheld bills (for example BILL-2526-0044) stay in AP; they are not written off. In the forecast I assumed only 80% of overdue AP gets paid next month, because disputed items won't all clear. That is an explicit assumption on the Assumptions sheet.

**Q4. What is DPO and what did you get?**
DPO = AP outstanding ÷ total purchases billed (incl. GST) × 365, which gave 47.0 days. A higher DPO keeps cash in the business longer, but stretching suppliers too far damages relationships and early-payment terms.

## C. Accounts Receivable

**Q5. What did the AR analysis show?**
AR was ₹1.06 crore, and 60% of it was overdue. ₹23.3 lakh, about 22%, was more than 90 days overdue, almost all from one wholesale customer at 113 days. DSO was 48.6 days. I recommended a credit hold, an escalation and considering an expected-credit-loss provision for that customer.

**Q6. Why does high AR matter if revenue is already booked?**
Revenue is recognised when you invoice, but cash arrives only when the customer pays. Net profit was ₹28.45 lakh, yet book cash fell from ₹75 lakh to ₹72.3 lakh, because the money was sitting in receivables.

**Q7. How did you find the duplicate invoice?**
A COUNTIFS check on InvoiceID flagged INV-2526-0043, which appears twice. It is counted once in every total (the unique total is ₹7.99 crore vs ₹8.07 crore raw) and listed for follow-up. In Power BI I removed it in Power Query with Remove Duplicates, so the relationship key stays unique.

## D. Bank reconciliation

**Q8. Walk me through your bank reconciliation.**
Start from the bank balance, ₹65,02,495.11. Add deposits in transit, ₹20,31,016 (two receipts recorded in the books but not yet credited by the bank). Subtract outstanding cheques, ₹13,42,958. That gives an adjusted bank balance of ₹71,90,553.11.
On the book side, start from the cashbook balance, ₹72,27,745.17. Subtract bank charges (₹1,852.06) and an insurance NACH debit (₹38,940), both of which the books hadn't recorded. Add back ₹3,600 for a transposition error in the cashbook. That gives the same ₹71,90,553.11, so the difference is ₹0.00.

**Q9. How did you match transactions?**
On the reference number plus the net amount, with a 5-day date tolerance. A cheque that clears 2 days later is a matched timing difference, not an exception. Anything unmatched is classified automatically (deposit in transit, outstanding cheque, bank charge, direct debit, amount mismatch) and listed in an exception register.

**Q10. What is a transposition error and how did you spot it?**
Two digits swapped while typing, for example 2,06,242.58 recorded instead of 2,02,642.58. The reference matched but the amount differed by ₹3,600. A transposition difference is always divisible by 9, which is a quick test.

**Q11. Did you ever change the bank data to make it reconcile?**
Never. The source files are read-only, and a byte-for-byte backup proves they are unchanged. Reconciling items become journal entries in the books (record the charges and the insurance, correct EXP-0138). Editing the bank statement would hide exactly the errors a reconciliation exists to find.

## E. P&L

**Q12. Explain your P&L.**
Revenue ₹6.77 crore (excl. GST) − COGS ₹3.93 crore = gross profit ₹2.85 crore (42.0%). Less operating expenses of ₹2.41 crore gives EBIT of ₹43.3 lakh (6.4%). Less loan interest of ₹5.25 lakh gives PBT of ₹38.0 lakh. Tax at 25.17% leaves net profit of ₹28.45 lakh (4.2%).

**Q13. Why are revenue and costs shown excluding GST?**
GST is collected on behalf of the government. Output GST minus input GST is a liability, not income or cost. The model computes year-end GST payable separately (₹1.67 lakh) and includes it in the cash forecast.

**Q14. Monthly gross margin ranges from 10% to 62%. Is the model wrong?**
No, it is a known simplification. COGS is recorded when inventory bills arrive, with no closing-stock adjustment, so months with heavy buying show low margins. With inventory data, I would calculate COGS as opening stock + purchases − closing stock. The annual 42% is the reliable figure. I disclose this in the documentation.

## F. Budget vs Actual

**Q15. How do you define favourable and unfavourable?**
Variance = actual − budget. For revenue, positive is favourable. For costs, positive is unfavourable (overspend). Revenue came in at −1.6% vs budget (unfavourable), and costs at +3.2% (unfavourable).

**Q16. How did you handle a zero budget?**
The Store Expansion Project had a ₹0 budget and ₹13.75 lakh of spend. Variance % would be a divide-by-zero error, so the formula shows "n.a." (blank in Power BI), and a status flag says "Unbudgeted spend". The rupee variance is still shown. Without this project, costs were only 0.9% over budget, so the real story is one unapproved project, not general overspending.

**Q17. Which variances would you escalate?**
Material ones, beyond the ±10% threshold or large in rupees, and anything unbudgeted. Here that is the ₹13.75 lakh project. Revenue stayed within ±10% every month, though August was close at −10.0%.

## G. Cash flow and forecast

**Q18. Direct or indirect cash flow?**
Direct: opening cash + customer receipts − supplier payments − expense payments − GST paid = closing cash, from the cashbook. Each month has a roll-forward check that must equal zero.

**Q19. How does your forecast work?**
It forecasts next month (April 2026). Inflows apply collection rates by ageing bucket: 90% of AR falling due, then 70% / 50% / 30% / 0% for the 1-30 / 31-60 / 61-90 / 90+ overdue buckets. Outflows = AP due + 80% of overdue AP + the 3-month average of recurring costs + GST payable + ₹3 lakh committed project spend + the reconciliation items still to book. The result is ₹80.99 lakh closing cash. All the percentages are inputs, so I can show a sensitivity: for example, what happens if the 31-60 bucket collects only 30%.

**Q20. Why did cash bottom out in July?**
The year started with no receivables, so April had no collections but full costs. Book cash fell to ₹27.4 lakh at the end of July and stayed below the opening ₹75 lakh until February. For a real business, that is a signal to arrange a working-capital limit before the festive season.

## H. Excel and Power BI technical

**Q21. Why Excel 2013-compatible formulas?**
Many finance teams still run older Excel. I used SUMIFS, COUNTIFS, INDEX-MATCH, SUMPRODUCT, EOMONTH and IFERROR, and avoided XLOOKUP, FILTER and dynamic arrays. One lesson: AGGREGATE with an array argument returned 0 in Excel 2013, so I replaced it with SUMPRODUCT(MAX(...)) and added a test.

**Q22. Describe your Power BI data model.**
A star schema: fact tables (Sales, Bills, Expenses, Cashbook, Bank, Budget) linked to dimensions (Customer, Vendor, Department, a Date table), all many-to-one with single-direction filtering. Receipts link to Sales by InvoiceID only, to avoid ambiguous paths. A one-row Settings table holds the same assumptions as the Excel sheet. There are 57 measures in a dedicated measures table.

**Q23. Give an example DAX measure.**
Closing cash for any period: `Opening balance + CALCULATE(SUM(Cashbook[Debit]) − SUM(Cashbook[Credit]), DimDate[Date] <= MAX(DimDate[Date]), REMOVEFILTERS(DimDate))`. It removes the month filter and sums everything up to the last date in context, so it works per month and for the year.

**Q24. How do you know Power BI and Excel agree?**
I wrote 11 DAX queries covering KPIs, all 12 months, ageing buckets, every customer and vendor, department budgets, P&L lines, bank-rec items, the forecast and row counts. A script compares each result with Excel's calculated value: 299 checks, 0 differences above ₹0.01.

**Q25. What was the hardest part?**
Two things. Getting the bank reconciliation logic right, so timing differences match but real exceptions are not hidden. And a circular dependency in Power BI, where an ageing sort column referred to the bucket column that was sorted by it. I fixed it by calculating both from the overdue days independently.

## I. Integrity and judgement questions

**Q26. Why synthetic data? Isn't that less impressive?**
Real company ledgers are confidential. Synthetic data let me plant the exact situations a finance team faces (partial payments, duplicates, timing differences, bank charges, a transposition error, a zero budget) and prove the model catches each one. I label it clearly as simulated. For real numbers, I have a separate Infosys analysis that uses public annual reports.

**Q27. Tell me about the Infosys part.**
It is kept completely separate from the fictional company. I took Infosys's consolidated Ind AS statements from its 2025-26 and 2024-25 Integrated Annual Reports, downloaded from NSE filings. Every one of the 142 figures is in a source register with the report, PDF page, printed page, statement and note, and a test confirms that each value appears on the cited page. I checked that the FY2025 comparatives in the newer report equal the original FY2025 figures (34 items, no restatement), and that the statements add up.

Headline findings:
- Revenue grew 9.6% in FY2026, to ₹1,78,650 crore.
- The EBIT margin held at about 21%.
- ROE was 31.2%.
- Operating cash flow covered profit 1.15 times.
- In FY2026 Infosys returned 124.7% of profit to shareholders through dividends plus an ₹18,058 crore buyback, so equity fell even though profit rose.
- DSO edged up from 69.8 to 72.0 days, and receivables grew faster than revenue. That links directly to the AR work in my own model.

**Q28. What would you improve?**
- Inventory and true COGS.
- Accrual-based expenses instead of bill dates.
- Expected-credit-loss provisioning.
- A 13-week rolling cash forecast.
- Scheduled refresh in the Power BI Service.
- Row-level security by department.

---

## Quick formula sheet

| Term | Formula |
|---|---|
| Outstanding | Document total − allocated payments |
| Days overdue | Report date − due date (if outstanding > 0) |
| DSO / DPO | Outstanding ÷ total billed × 365 |
| Gross margin | (Revenue − COGS) ÷ Revenue |
| EBIT | Gross profit − operating expenses |
| Variance % | (Actual − Budget) ÷ Budget; n.a. if budget = 0 |
| Adjusted bank | Bank + deposits in transit − outstanding cheques |
| Adjusted book | Book ± bank-only items ± error corrections |
| GST payable | Output GST − input GST − GST paid |
| Closing cash | Opening + receipts − payments |
