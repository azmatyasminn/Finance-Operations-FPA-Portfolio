# Resume — project section, version 2 (copy-ready)

> **What changed from `Resume_Project_Section.md` (original kept unchanged):**
> 1. Corrected the row count. The original said "1,097 transactions", but that figure includes 46 master-data rows. The verified split is **979 transaction rows + 72 monthly budget rows + 46 master/opening rows = 1,097 source rows**.
> 2. Added: a contact header, an Infosys-focused option (Option C), a skills block, ATS keywords, a 30-second spoken summary, and a pre-send checklist.
> 3. Every number below was re-checked on 05-Dec-2026 against the Excel model's calculated values and the test reports (see `05_Reports/Final_Project_Audit_Report.md`).
>
> Personal details filled in on 05-Dec-2026 (name, email, LinkedIn, GitHub, project date).

---

## Contact header

**Azmat Yasmin**
https://www.linkedin.com/in/azmat-yasmin-6b0318253/  ·  https://github.com/azmatyasminn

---

## Option A — Finance Operations / Accounts roles (AP, AR, R2R, treasury)

**Finance Operations & FP&A Reporting Prototype** | Excel, Power BI | September 2026 – November 2026  ·  https://github.com/azmatyasminn
*Built on synthetic transaction data for a fictional Indian retailer, with a separate Infosys annual-report analysis*

- Built an end-to-end finance operations model from 12 linked source tables (979 transaction rows plus 72 monthly budget rows, FY 2025-26). It covers AP and AR ageing, bank reconciliation, expense analysis, P&L, budget vs actual and a cash-flow forecast.
- Automated AP/AR ageing (Not due / 1-30 / 31-60 / 61-90 / 90+) with document-level handling of partial payments. It flagged 60% of ₹1.06 crore receivables as overdue and identified the top collection risks.
- Prepared a bank reconciliation statement that matches on reference and amount with a 5-day date tolerance. It reconciled 281 bank and 283 book entries to a ₹0.00 difference and classified 7 reconciling items: deposits in transit, outstanding cheques, bank charges, a NACH debit and a transposition error. The source data was never altered.
- Built data-quality controls (35 live checks) that caught a duplicate invoice ID and kept it from double-counting ₹7.6 lakh of sales (incl. GST).

## Option B — FP&A / MIS / Financial analyst roles

**Finance Operations & FP&A Reporting Prototype** | Excel, Power BI, DAX | September 2026 – November 2026  ·  https://github.com/azmatyasminn
*Synthetic data for a fictional Indian retailer, with a separate analysis of publicly reported Infosys financials*

- Designed a connected Excel model (25 sheets, 10,999 Excel 2013-compatible formulas: SUMIFS, INDEX-MATCH, SUMPRODUCT, named ranges) producing a monthly P&L, department budget-vs-actual variances and a next-month cash forecast driven by a single assumptions sheet.
- Analysed performance: a 42.0% gross margin narrowing to a 6.4% operating margin, revenue 1.6% below budget, and a cost overspend of 3.2%, of which ₹13.75 lakh came from an unbudgeted project. Zero budgets were handled without #DIV/0! errors.
- Built a 6-page Power BI MIS dashboard (Power Query, star schema with 15 relationships, 57 DAX measures) on the same source data. Validated it against Excel with 299 automated checks, all matching to ₹0.01.
- Explained why ₹28.45 lakh of net profit did not become cash (receivables build-up). Forecast April closing cash of ₹80.99 lakh using collection rates by ageing bucket, AP due dates, recurring costs and GST.

## Option C — Financial analysis / equity research / corporate finance roles (NEW)

**Infosys Ltd — 3-year financial statement analysis (FY2024–FY2026)** | Excel, Python | September 2026 – November 2026  ·  https://github.com/azmatyasminn
*Real public data: consolidated Ind AS statements from Infosys' Integrated Annual Reports 2024-25 and 2025-26 (NSE filings)*

- Extracted 142 figures from the consolidated balance sheet, P&L and cash-flow statements into a source register that records the report, PDF page, printed page, note and the label as printed for every value.
- Calculated 14 ratios: growth, EBIT and net margin, effective tax rate, cost mix, ROE, current ratio, DSO, cash conversion, free cash flow, capex intensity and shareholder payouts. For example, revenue growth was 6.1% in FY2025 and 9.6% in FY2026, and the EBIT margin held at about 21%.
- Verified the analysis with 297 automated tests: every figure was found on its cited page, and comparatives were checked against the prior-year report, statement totals tied out and Excel ratios matched an independent Python calculation. 66 cross-checks are included.

*Use Option C as a fourth bullet under Option B, or as its own entry if the role is analysis-heavy.*

## Skills block (pick what matches the job description)

- **Finance operations:** AP/AR ageing, partial payment allocation, bank reconciliation (BRS), GST payable, cash roll-forward
- **FP&A:** P&L build, budget vs actual and variance commentary, zero-budget handling, assumption-based cash forecast, MIS reporting
- **Excel:** Excel Tables and structured references, SUMIFS / COUNTIFS / INDEX-MATCH / SUMPRODUCT, named ranges, data-validation checks, Excel 2013 compatibility
- **Power BI:** Power Query (M), star schema, date table, DAX measures, report design, Excel-to-Power BI reconciliation
- **Financial analysis:** Ind AS consolidated statements, ratio analysis, source-referencing of reported figures
- **Controls and testing:** independent recalculation, planted test cases, reconciliation to ₹0.01, read-only source data with backups

## ATS keywords (use only those you can explain in an interview)

Accounts Payable · Accounts Receivable · Ageing Analysis · Bank Reconciliation Statement · Cash Flow Forecast · Budget vs Actual · Variance Analysis · P&L · MIS Reporting · FP&A · Working Capital · DSO / DPO · GST · Excel (SUMIFS, INDEX-MATCH) · Power BI · DAX · Power Query · Data Validation · Financial Statement Analysis · Ind AS · Ratio Analysis

## One-line version (for a skills summary or LinkedIn headline)

> Built and tested an Excel + Power BI finance reporting system (AP/AR, bank reconciliation, P&L, budget variance, cash forecast) — 358 automated checks, all passing.

*(358 = 59 Excel model tests + 299 Excel-vs-Power BI checks. The 297 Infosys tests are separate.)*

## LinkedIn "Projects" description (≈ 600 characters)

> End-to-end Finance Operations & FP&A reporting prototype for a fictional Indian retailer (synthetic data, FY 2025-26). The Excel model covers AP/AR ageing with partial payments, a bank reconciliation reconciled to ₹0.00, P&L, budget vs actual with zero-budget handling, and a cash-flow forecast. A 6-page Power BI dashboard (57 DAX measures) was built on the same data and validated against Excel with 299 automated checks. Includes an MIS report with management commentary and full documentation. Separately, analysed 3 years of Infosys consolidated financials from its annual reports, with a page-level source register and 66 cross-checks.

## 30-second spoken summary (for "tell me about a project")

> "I built a finance reporting prototype for a fictional Indian retailer using synthetic data. It takes raw invoices, payments, expenses and bank data. It produces AP and AR ageing, a bank reconciliation that ties to zero without changing source data, a P&L, a budget-versus-actual analysis and a cash forecast, in Excel and in a Power BI dashboard. I didn't eyeball the numbers. A script recalculates everything independently, and 299 checks prove Power BI matches Excel. Separately, I analysed three years of Infosys' real annual-report figures, with every number traced to its page."

## Before you send (checklist)

- [x] Replace `[Your Name]`, `[email]`, `[LinkedIn]`, `[GitHub]` and `[Month Year]`.
- [ ] Keep the words *synthetic* / *fictional* for Nilgiri Lane Retail; never present it as a real employer or client.
- [ ] Use at most 3–4 bullets per entry; choose the option that matches the role.
- [ ] Be ready to explain every number (see `09_Resume_Interview/Interview_QA.md`).
- [ ] Optional: link a repository or portfolio page only after checking it contains no personal data you do not want public.

---

### Wording rules (so nothing is overstated)

- Say "built a prototype" or "built a model", not "implemented for a company" or "saved the company ₹X". The company is fictional.
- Every Nilgiri Lane number above comes from the model: see `05_Reports/MIS_Report_FY2025-26.md` and `08_Testing/`.
- Infosys figures: quote only what is in `04_Infosys_Analysis/Infosys_Analysis_Report.md` and `Infosys_Ratios.csv` (consolidated, Ind AS, ₹ crore).
