# Resume — project section (copy-ready)

Replace the `[placeholders]`. Keep the word *synthetic* or *simulated*: stating it honestly is a strength, not a weakness.

---

## Option A — Finance Operations / Accounts roles (AP, AR, R2R, treasury)

**Finance Operations & FP&A Reporting Prototype** | Excel, Power BI | [Month Year]  ·  [GitHub / portfolio link]
*Built on synthetic transaction data for a fictional Indian retailer, with a separate Infosys annual-report analysis*

- Built an end-to-end finance operations model from 12 linked source tables (1,097 transactions, FY 2025-26). It covers AP and AR ageing, bank reconciliation, expense analysis, P&L, budget vs actual and a cash-flow forecast.
- Automated AP/AR ageing (Not due / 1-30 / 31-60 / 61-90 / 90+) with document-level handling of partial payments. It flagged 60% of ₹1.06 crore receivables as overdue and identified the top collection risks.
- Prepared a bank reconciliation statement that matches on reference and amount with a 5-day date tolerance. It reconciled 281 bank and 283 book entries to a ₹0.00 difference and classified 7 reconciling items: deposits in transit, outstanding cheques, bank charges, a NACH debit and a transposition error. The source data was never altered.
- Built data-quality controls (35 live checks) that caught a duplicate invoice ID and kept it from double-counting ₹7.6 lakh of sales (incl. GST).

## Option B — FP&A / MIS / Financial analyst roles

**Finance Operations & FP&A Reporting Prototype** | Excel, Power BI, DAX | [Month Year]  ·  [link]
*Synthetic data for a fictional Indian retailer, with a separate analysis of publicly reported Infosys financials*

- Designed a connected Excel model (25 sheets, ~11,000 Excel 2013-compatible formulas: SUMIFS, INDEX-MATCH, SUMPRODUCT, named ranges) producing a monthly P&L, department budget-vs-actual variances and a next-month cash forecast driven by a single assumptions sheet.
- Analysed performance: a 42.0% gross margin narrowing to a 6.4% operating margin, revenue 1.6% below budget, and a cost overspend of 3.2%, of which ₹13.75 lakh came from an unbudgeted project. Zero budgets were handled without #DIV/0! errors.
- Built a 6-page Power BI MIS dashboard (Power Query, star schema, 57 DAX measures) on the same source data. Validated it against Excel with 299 automated checks, all matching to ₹0.01.
- Explained why ₹28.45 lakh of net profit did not become cash (receivables build-up). Forecast April closing cash of ₹80.99 lakh using collection rates by ageing bucket, AP due dates, recurring costs and GST.

## One-line version (for a skills summary or LinkedIn headline)

> Built and tested an Excel + Power BI finance reporting system (AP/AR, bank reconciliation, P&L, budget variance, cash forecast) — 358 automated checks, all passing.

## LinkedIn "Projects" description (≈ 600 characters)

> End-to-end Finance Operations & FP&A reporting prototype for a fictional Indian retailer (synthetic data, FY 2025-26). The Excel model covers AP/AR ageing with partial payments, a bank reconciliation reconciled to ₹0.00, P&L, budget vs actual with zero-budget handling, and a cash-flow forecast. A 6-page Power BI dashboard (57 DAX measures) was built on the same data and validated against Excel with 299 automated checks. Includes an MIS report with management commentary and full documentation. Separately, analysed 3 years of Infosys consolidated financials from its annual reports, with a page-level source register and 66 cross-checks.

---

### Wording rules (so nothing is overstated)

- Say "built a prototype" or "built a model", not "implemented for a company" or "saved the company ₹X". The company is fictional.
- Every number above comes from the model: see `05_Reports/MIS_Report_FY2025-26.md` and `08_Testing/`.
- Infosys figures: quote only what is in `04_Infosys_Analysis/Infosys_Analysis_Report.md` (consolidated, Ind AS, ₹ crore).
