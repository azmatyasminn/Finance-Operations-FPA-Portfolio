# Power BI Dashboard — Validation Report

Run: 15-Dec-2026 09:39 | Model: `03_PowerBI/FPA_Dashboard.pbip` | Engine: Power BI Desktop (local Analysis Services)

**How it was tested:** the Power BI project was opened in Power BI Desktop and refreshed from the CSVs in `01_Source_Data`. Then the DAX queries in `03_PowerBI/scripts/validation_queries.dax` were run against the model. Each result was compared with the value the Excel model calculated (the workbook was opened read-only), with the source CSVs, or with the expected result of a planted test case. Tolerance is ₹0.01 for amounts and 1e-9 for percentages.

## Result: PASS — 299 passed, 0 failed, 299 checks

| Area | Checks | Passed | Failed |
|---|---:|---:|---:|
| 1 KPIs | 24 | 24 | 0 |
| 2 Bank rec | 18 | 18 | 0 |
| 3 Forecast | 4 | 4 | 0 |
| 4 Monthly | 144 | 144 | 0 |
| 5 AR ageing | 10 | 10 | 0 |
| 5 AP ageing | 10 | 10 | 0 |
| 6 Party-wise | 33 | 33 | 0 |
| 7 Budget | 19 | 19 | 0 |
| 8 P&L lines | 17 | 17 | 0 |
| 9 Source data | 13 | 13 | 0 |
| 10 Test cases | 7 | 7 | 0 |

This report clears the Excel `Test_Log` item **"Excel vs Power BI totals"**. The workbook itself was not edited; its Test_Log row still says PENDING because Excel on this PC cannot save (Office not activated).

## Known, intended differences

- **Zero budget (D06 Store Expansion):** Excel shows `n.a.`, while Power BI returns BLANK for variance %. Both mean the same thing and both flag "Unbudgeted spend".
- **Duplicate invoice INV-2526-0043:** both models count it once. Power BI removes it in Power Query (`Table.Distinct`) and lists it on the Data Quality table.

## All checks

| # | Area | Check | Excel / expected | Power BI | Result |
|---:|---|---|---:|---:|---|
| 1 | 1 KPIs | Revenue | 67,740,096.61 | 67,740,096.61 | PASS |
| 2 | 1 KPIs | COGS | 39,289,200.00 | 39,289,200.00 | PASS |
| 3 | 1 KPIs | Gross profit | 28,450,896.61 | 28,450,896.61 | PASS |
| 4 | 1 KPIs | Operating expenses | 24,123,426.88 | 24,123,426.88 | PASS |
| 5 | 1 KPIs | Operating profit | 4,327,469.73 | 4,327,469.73 | PASS |
| 6 | 1 KPIs | Finance cost | 525,000.00 | 525,000.00 | PASS |
| 7 | 1 KPIs | Profit before tax | 3,802,469.73 | 3,802,469.73 | PASS |
| 8 | 1 KPIs | Tax provision | 957,081.63 | 957,081.63 | PASS |
| 9 | 1 KPIs | Net profit | 2,845,388.10 | 2,845,388.10 | PASS |
| 10 | 1 KPIs | AR total billed | 79,933,314.00 | 79,933,314.00 | PASS |
| 11 | 1 KPIs | AR total received | 69,300,266.00 | 69,300,266.00 | PASS |
| 12 | 1 KPIs | AR outstanding | 10,633,048.00 | 10,633,048.00 | PASS |
| 13 | 1 KPIs | AR overdue | 6,380,918.00 | 6,380,918.00 | PASS |
| 14 | 1 KPIs | AP total billed | 49,717,026.00 | 49,717,026.00 | PASS |
| 15 | 1 KPIs | AP total paid | 43,321,910.00 | 43,321,910.00 | PASS |
| 16 | 1 KPIs | AP outstanding | 6,395,116.00 | 6,395,116.00 | PASS |
| 17 | 1 KPIs | AP overdue | 2,728,030.00 | 2,728,030.00 | PASS |
| 18 | 1 KPIs | Cash inflows (FY) | 69,300,266.00 | 69,300,266.00 | PASS |
| 19 | 1 KPIs | Cash outflows (FY) | 69,572,520.83 | 69,572,520.83 | PASS |
| 20 | 1 KPIs | Closing cash (book) | 7,227,745.17 | 7,227,745.17 | PASS |
| 21 | 1 KPIs | Bank closing balance | 6,502,495.11 | 6,502,495.11 | PASS |
| 22 | 1 KPIs | Revenue budget (FY) | 68,834,000.00 | 68,834,000.00 | PASS |
| 23 | 1 KPIs | Revenue variance % | -0.015892 | -0.015892 | PASS |
| 24 | 1 KPIs | Expense variance % | 0.031535 | 0.031535 | PASS |
| 25 | 2 Bank rec | Balance as per bank | 6,502,495.11 | 6,502,495.11 | PASS |
| 26 | 2 Bank rec | Deposits in transit | 2,031,016.00 | 2,031,016.00 | PASS |
| 27 | 2 Bank rec | Outstanding cheques | 1,342,958.00 | 1,342,958.00 | PASS |
| 28 | 2 Bank rec | Adjusted bank balance | 7,190,553.11 | 7,190,553.11 | PASS |
| 29 | 2 Bank rec | Balance as per cashbook | 7,227,745.17 | 7,227,745.17 | PASS |
| 30 | 2 Bank rec | Adjusted cashbook balance | 7,190,553.11 | 7,190,553.11 | PASS |
| 31 | 2 Bank rec | Difference | 0 | 0 | PASS |
| 32 | 2 Bank rec | Bank items not in books (charges + direct debits + credits) | -40,792.06 | -40,792.06 | PASS |
| 33 | 2 Bank rec | Cashbook error correction | 3,600.00 | 3,600.00 | PASS |
| 34 | 2 Bank rec | Status | RECONCILED | RECONCILED | PASS |
| 35 | 2 Bank rec | Number of reconciling items | 7.00 | 7.00 | PASS |
| 36 | 2 Bank rec | Item EXP-0138 (amount / status) | -206242.58 / Amount mismatch | -206242.58 / Amount mismatch | PASS |
| 37 | 2 Bank rec | Item NACH-INS-0326 (amount / status) | -38940.00 / Direct debit not in books | -38940.00 / Direct debit not in books | PASS |
| 38 | 2 Bank rec | Item PAY-0062 (amount / status) | -121894.00 / Outstanding cheque | -121894.00 / Outstanding cheque | PASS |
| 39 | 2 Bank rec | Item PAY-0063 (amount / status) | -1221064.00 / Outstanding cheque | -1221064.00 / Outstanding cheque | PASS |
| 40 | 2 Bank rec | Item REC-0065 (amount / status) | 1235224.00 / Deposit in transit | 1235224.00 / Deposit in transit | PASS |
| 41 | 2 Bank rec | Item REC-0066 (amount / status) | 795792.00 / Deposit in transit | 795792.00 / Deposit in transit | PASS |
| 42 | 2 Bank rec | Item SVC-CHG-MAR2026 (amount / status) | -1852.06 / Bank charges not in books | -1852.06 / Bank charges not in books | PASS |
| 43 | 3 Forecast | Expected inflows | 5,472,043.20 | 5,472,043.20 | PASS |
| 44 | 3 Forecast | Expected outflows | 4,600,725.65 | 4,600,725.65 | PASS |
| 45 | 3 Forecast | GST payable | 166,807.44 | 166,807.44 | PASS |
| 46 | 3 Forecast | Forecast closing cash (Apr-2026) | 8,099,062.72 | 8,099,062.72 | PASS |
| 47 | 4 Monthly | Apr-25 Revenue | 3,679,000.00 | 3,679,000.00 | PASS |
| 48 | 4 Monthly | Apr-25 COGS | 2,910,600.00 | 2,910,600.00 | PASS |
| 49 | 4 Monthly | Apr-25 Opex | 1,873,731.00 | 1,873,731.00 | PASS |
| 50 | 4 Monthly | Apr-25 Finance cost | 43,750.00 | 43,750.00 | PASS |
| 51 | 4 Monthly | Apr-25 PBT | -1,149,081.00 | -1,149,081.00 | PASS |
| 52 | 4 Monthly | Apr-25 Net profit | -859,857.31 | -859,857.31 | PASS |
| 53 | 4 Monthly | Apr-25 Inflows | 0 | 0 | PASS |
| 54 | 4 Monthly | Apr-25 Outflows | 1,763,471.18 | 1,763,471.18 | PASS |
| 55 | 4 Monthly | Apr-25 Opening cash | 7,500,000.00 | 7,500,000.00 | PASS |
| 56 | 4 Monthly | Apr-25 Closing cash | 5,736,528.82 | 5,736,528.82 | PASS |
| 57 | 4 Monthly | Apr-25 Bank closing | 5,736,528.82 | 5,736,528.82 | PASS |
| 58 | 4 Monthly | Apr-25 Revenue budget | 3,608,000.00 | 3,608,000.00 | PASS |
| 59 | 4 Monthly | May-25 Revenue | 3,803,300.00 | 3,803,300.00 | PASS |
| 60 | 4 Monthly | May-25 COGS | 2,535,300.00 | 2,535,300.00 | PASS |
| 61 | 4 Monthly | May-25 Opex | 1,930,894.00 | 1,930,894.00 | PASS |
| 62 | 4 Monthly | May-25 Finance cost | 43,750.00 | 43,750.00 | PASS |
| 63 | 4 Monthly | May-25 PBT | -706,644.00 | -706,644.00 | PASS |
| 64 | 4 Monthly | May-25 Net profit | -528,781.71 | -528,781.71 | PASS |
| 65 | 4 Monthly | May-25 Inflows | 1,505,916.00 | 1,505,916.00 | PASS |
| 66 | 4 Monthly | May-25 Outflows | 3,474,223.08 | 3,474,223.08 | PASS |
| 67 | 4 Monthly | May-25 Opening cash | 5,736,528.82 | 5,736,528.82 | PASS |
| 68 | 4 Monthly | May-25 Closing cash | 3,768,221.74 | 3,768,221.74 | PASS |
| 69 | 4 Monthly | May-25 Bank closing | 3,768,221.74 | 3,768,221.74 | PASS |
| 70 | 4 Monthly | May-25 Revenue budget | 4,014,000.00 | 4,014,000.00 | PASS |
| 71 | 4 Monthly | Jun-25 Revenue | 5,162,800.00 | 5,162,800.00 | PASS |
| 72 | 4 Monthly | Jun-25 COGS | 2,466,200.00 | 2,466,200.00 | PASS |
| 73 | 4 Monthly | Jun-25 Opex | 1,694,899.00 | 1,694,899.00 | PASS |
| 74 | 4 Monthly | Jun-25 Finance cost | 43,750.00 | 43,750.00 | PASS |
| 75 | 4 Monthly | Jun-25 PBT | 957,951.00 | 957,951.00 | PASS |
| 76 | 4 Monthly | Jun-25 Net profit | 716,834.73 | 716,834.73 | PASS |
| 77 | 4 Monthly | Jun-25 Inflows | 3,536,814.00 | 3,536,814.00 | PASS |
| 78 | 4 Monthly | Jun-25 Outflows | 3,997,525.10 | 3,997,525.10 | PASS |
| 79 | 4 Monthly | Jun-25 Opening cash | 3,768,221.74 | 3,768,221.74 | PASS |
| 80 | 4 Monthly | Jun-25 Closing cash | 3,307,510.64 | 3,307,510.64 | PASS |
| 81 | 4 Monthly | Jun-25 Bank closing | 3,307,510.64 | 3,307,510.64 | PASS |
| 82 | 4 Monthly | Jun-25 Revenue budget | 5,453,000.00 | 5,453,000.00 | PASS |
| 83 | 4 Monthly | Jul-25 Revenue | 5,766,300.00 | 5,766,300.00 | PASS |
| 84 | 4 Monthly | Jul-25 COGS | 2,844,600.00 | 2,844,600.00 | PASS |
| 85 | 4 Monthly | Jul-25 Opex | 1,779,515.00 | 1,779,515.00 | PASS |
| 86 | 4 Monthly | Jul-25 Finance cost | 43,750.00 | 43,750.00 | PASS |
| 87 | 4 Monthly | Jul-25 PBT | 1,098,435.00 | 1,098,435.00 | PASS |
| 88 | 4 Monthly | Jul-25 Net profit | 821,958.91 | 821,958.91 | PASS |
| 89 | 4 Monthly | Jul-25 Inflows | 6,032,934.00 | 6,032,934.00 | PASS |
| 90 | 4 Monthly | Jul-25 Outflows | 6,603,799.06 | 6,603,799.06 | PASS |
| 91 | 4 Monthly | Jul-25 Opening cash | 3,307,510.64 | 3,307,510.64 | PASS |
| 92 | 4 Monthly | Jul-25 Closing cash | 2,736,645.58 | 2,736,645.58 | PASS |
| 93 | 4 Monthly | Jul-25 Bank closing | 2,736,645.58 | 2,736,645.58 | PASS |
| 94 | 4 Monthly | Jul-25 Revenue budget | 6,233,000.00 | 6,233,000.00 | PASS |
| 95 | 4 Monthly | Aug-25 Revenue | 5,761,200.00 | 5,761,200.00 | PASS |
| 96 | 4 Monthly | Aug-25 COGS | 3,886,200.00 | 3,886,200.00 | PASS |
| 97 | 4 Monthly | Aug-25 Opex | 1,779,483.00 | 1,779,483.00 | PASS |
| 98 | 4 Monthly | Aug-25 Finance cost | 43,750.00 | 43,750.00 | PASS |
| 99 | 4 Monthly | Aug-25 PBT | 51,767.00 | 51,767.00 | PASS |
| 100 | 4 Monthly | Aug-25 Net profit | 38,737.25 | 38,737.25 | PASS |
| 101 | 4 Monthly | Aug-25 Inflows | 5,402,800.00 | 5,402,800.00 | PASS |
| 102 | 4 Monthly | Aug-25 Outflows | 3,944,375.00 | 3,944,375.00 | PASS |
| 103 | 4 Monthly | Aug-25 Opening cash | 2,736,645.58 | 2,736,645.58 | PASS |
| 104 | 4 Monthly | Aug-25 Closing cash | 4,195,070.58 | 4,195,070.58 | PASS |
| 105 | 4 Monthly | Aug-25 Bank closing | 4,195,070.58 | 4,195,070.58 | PASS |
| 106 | 4 Monthly | Aug-25 Revenue budget | 6,400,000.00 | 6,400,000.00 | PASS |
| 107 | 4 Monthly | Sep-25 Revenue | 5,193,400.00 | 5,193,400.00 | PASS |
| 108 | 4 Monthly | Sep-25 COGS | 4,664,500.00 | 4,664,500.00 | PASS |
| 109 | 4 Monthly | Sep-25 Opex | 1,925,912.00 | 1,925,912.00 | PASS |
| 110 | 4 Monthly | Sep-25 Finance cost | 43,750.00 | 43,750.00 | PASS |
| 111 | 4 Monthly | Sep-25 PBT | -1,440,762.00 | -1,440,762.00 | PASS |
| 112 | 4 Monthly | Sep-25 Net profit | -1,078,122.20 | -1,078,122.20 | PASS |
| 113 | 4 Monthly | Sep-25 Inflows | 9,844,032.00 | 9,844,032.00 | PASS |
| 114 | 4 Monthly | Sep-25 Outflows | 8,072,015.48 | 8,072,015.48 | PASS |
| 115 | 4 Monthly | Sep-25 Opening cash | 4,195,070.58 | 4,195,070.58 | PASS |
| 116 | 4 Monthly | Sep-25 Closing cash | 5,967,087.10 | 5,967,087.10 | PASS |
| 117 | 4 Monthly | Sep-25 Bank closing | 5,967,087.10 | 5,967,087.10 | PASS |
| 118 | 4 Monthly | Sep-25 Revenue budget | 5,099,000.00 | 5,099,000.00 | PASS |
| 119 | 4 Monthly | Oct-25 Revenue | 7,477,300.00 | 7,477,300.00 | PASS |
| 120 | 4 Monthly | Oct-25 COGS | 4,484,000.00 | 4,484,000.00 | PASS |
| 121 | 4 Monthly | Oct-25 Opex | 2,431,745.00 | 2,431,745.00 | PASS |
| 122 | 4 Monthly | Oct-25 Finance cost | 43,750.00 | 43,750.00 | PASS |
| 123 | 4 Monthly | Oct-25 PBT | 517,805.00 | 517,805.00 | PASS |
| 124 | 4 Monthly | Oct-25 Net profit | 387,473.48 | 387,473.48 | PASS |
| 125 | 4 Monthly | Oct-25 Inflows | 7,086,490.00 | 7,086,490.00 | PASS |
| 126 | 4 Monthly | Oct-25 Outflows | 5,703,277.56 | 5,703,277.56 | PASS |
| 127 | 4 Monthly | Oct-25 Opening cash | 5,967,087.10 | 5,967,087.10 | PASS |
| 128 | 4 Monthly | Oct-25 Closing cash | 7,350,299.54 | 7,350,299.54 | PASS |
| 129 | 4 Monthly | Oct-25 Bank closing | 6,281,337.54 | 6,281,337.54 | PASS |
| 130 | 4 Monthly | Oct-25 Revenue budget | 7,913,000.00 | 7,913,000.00 | PASS |
| 131 | 4 Monthly | Nov-25 Revenue | 7,493,700.00 | 7,493,700.00 | PASS |
| 132 | 4 Monthly | Nov-25 COGS | 2,852,300.00 | 2,852,300.00 | PASS |
| 133 | 4 Monthly | Nov-25 Opex | 1,847,376.00 | 1,847,376.00 | PASS |
| 134 | 4 Monthly | Nov-25 Finance cost | 43,750.00 | 43,750.00 | PASS |
| 135 | 4 Monthly | Nov-25 PBT | 2,750,274.00 | 2,750,274.00 | PASS |
| 136 | 4 Monthly | Nov-25 Net profit | 2,058,030.03 | 2,058,030.03 | PASS |
| 137 | 4 Monthly | Nov-25 Inflows | 6,273,206.00 | 6,273,206.00 | PASS |
| 138 | 4 Monthly | Nov-25 Outflows | 9,679,532.70 | 9,679,532.70 | PASS |
| 139 | 4 Monthly | Nov-25 Opening cash | 7,350,299.54 | 7,350,299.54 | PASS |
| 140 | 4 Monthly | Nov-25 Closing cash | 3,943,972.84 | 3,943,972.84 | PASS |
| 141 | 4 Monthly | Nov-25 Bank closing | 3,943,972.84 | 3,943,972.84 | PASS |
| 142 | 4 Monthly | Nov-25 Revenue budget | 6,963,000.00 | 6,963,000.00 | PASS |
| 143 | 4 Monthly | Dec-25 Revenue | 8,250,400.00 | 8,250,400.00 | PASS |
| 144 | 4 Monthly | Dec-25 COGS | 3,112,000.00 | 3,112,000.00 | PASS |
| 145 | 4 Monthly | Dec-25 Opex | 1,703,728.00 | 1,703,728.00 | PASS |
| 146 | 4 Monthly | Dec-25 Finance cost | 43,750.00 | 43,750.00 | PASS |
| 147 | 4 Monthly | Dec-25 PBT | 3,390,922.00 | 3,390,922.00 | PASS |
| 148 | 4 Monthly | Dec-25 Net profit | 2,537,426.93 | 2,537,426.93 | PASS |
| 149 | 4 Monthly | Dec-25 Inflows | 7,095,930.00 | 7,095,930.00 | PASS |
| 150 | 4 Monthly | Dec-25 Outflows | 6,397,670.00 | 6,397,670.00 | PASS |
| 151 | 4 Monthly | Dec-25 Opening cash | 3,943,972.84 | 3,943,972.84 | PASS |
| 152 | 4 Monthly | Dec-25 Closing cash | 4,642,232.84 | 4,642,232.84 | PASS |
| 153 | 4 Monthly | Dec-25 Bank closing | 4,642,232.84 | 4,642,232.84 | PASS |
| 154 | 4 Monthly | Dec-25 Revenue budget | 7,758,000.00 | 7,758,000.00 | PASS |
| 155 | 4 Monthly | Jan-26 Revenue | 4,198,900.00 | 4,198,900.00 | PASS |
| 156 | 4 Monthly | Jan-26 COGS | 3,504,700.00 | 3,504,700.00 | PASS |
| 157 | 4 Monthly | Jan-26 Opex | 2,288,628.00 | 2,288,628.00 | PASS |
| 158 | 4 Monthly | Jan-26 Finance cost | 43,750.00 | 43,750.00 | PASS |
| 159 | 4 Monthly | Jan-26 PBT | -1,638,178.00 | -1,638,178.00 | PASS |
| 160 | 4 Monthly | Jan-26 Net profit | -1,225,848.60 | -1,225,848.60 | PASS |
| 161 | 4 Monthly | Jan-26 Inflows | 7,812,526.00 | 7,812,526.00 | PASS |
| 162 | 4 Monthly | Jan-26 Outflows | 6,090,700.05 | 6,090,700.05 | PASS |
| 163 | 4 Monthly | Jan-26 Opening cash | 4,642,232.84 | 4,642,232.84 | PASS |
| 164 | 4 Monthly | Jan-26 Closing cash | 6,364,058.79 | 6,364,058.79 | PASS |
| 165 | 4 Monthly | Jan-26 Bank closing | 6,364,058.79 | 6,364,058.79 | PASS |
| 166 | 4 Monthly | Jan-26 Revenue budget | 4,446,000.00 | 4,446,000.00 | PASS |
| 167 | 4 Monthly | Feb-26 Revenue | 5,629,096.61 | 5,629,096.61 | PASS |
| 168 | 4 Monthly | Feb-26 COGS | 3,064,500.00 | 3,064,500.00 | PASS |
| 169 | 4 Monthly | Feb-26 Opex | 2,394,268.88 | 2,394,268.88 | PASS |
| 170 | 4 Monthly | Feb-26 Finance cost | 43,750.00 | 43,750.00 | PASS |
| 171 | 4 Monthly | Feb-26 PBT | 126,577.73 | 126,577.73 | PASS |
| 172 | 4 Monthly | Feb-26 Net profit | 94,718.12 | 94,718.12 | PASS |
| 173 | 4 Monthly | Feb-26 Inflows | 8,238,288.00 | 8,238,288.00 | PASS |
| 174 | 4 Monthly | Feb-26 Outflows | 6,291,052.04 | 6,291,052.04 | PASS |
| 175 | 4 Monthly | Feb-26 Opening cash | 6,364,058.79 | 6,364,058.79 | PASS |
| 176 | 4 Monthly | Feb-26 Closing cash | 8,311,294.75 | 8,311,294.75 | PASS |
| 177 | 4 Monthly | Feb-26 Bank closing | 7,391,248.75 | 7,391,248.75 | PASS |
| 178 | 4 Monthly | Feb-26 Revenue budget | 5,403,000.00 | 5,403,000.00 | PASS |
| 179 | 4 Monthly | Mar-26 Revenue | 5,324,700.00 | 5,324,700.00 | PASS |
| 180 | 4 Monthly | Mar-26 COGS | 2,964,300.00 | 2,964,300.00 | PASS |
| 181 | 4 Monthly | Mar-26 Opex | 2,473,247.00 | 2,473,247.00 | PASS |
| 182 | 4 Monthly | Mar-26 Finance cost | 43,750.00 | 43,750.00 | PASS |
| 183 | 4 Monthly | Mar-26 PBT | -156,597.00 | -156,597.00 | PASS |
| 184 | 4 Monthly | Mar-26 Net profit | -117,181.54 | -117,181.54 | PASS |
| 185 | 4 Monthly | Mar-26 Inflows | 6,471,330.00 | 6,471,330.00 | PASS |
| 186 | 4 Monthly | Mar-26 Outflows | 7,554,879.58 | 7,554,879.58 | PASS |
| 187 | 4 Monthly | Mar-26 Opening cash | 8,311,294.75 | 8,311,294.75 | PASS |
| 188 | 4 Monthly | Mar-26 Closing cash | 7,227,745.17 | 7,227,745.17 | PASS |
| 189 | 4 Monthly | Mar-26 Bank closing | 6,502,495.11 | 6,502,495.11 | PASS |
| 190 | 4 Monthly | Mar-26 Revenue budget | 5,544,000.00 | 5,544,000.00 | PASS |
| 191 | 5 AR ageing | Not due amount | 4,252,130.00 | 4,252,130.00 | PASS |
| 192 | 5 AR ageing | Not due no. of documents | 4.00 | 4.00 | PASS |
| 193 | 5 AR ageing | 1-30 amount | 1,407,290.00 | 1,407,290.00 | PASS |
| 194 | 5 AR ageing | 1-30 no. of documents | 3.00 | 3.00 | PASS |
| 195 | 5 AR ageing | 31-60 amount | 1,872,542.00 | 1,872,542.00 | PASS |
| 196 | 5 AR ageing | 31-60 no. of documents | 1.00 | 1.00 | PASS |
| 197 | 5 AR ageing | 61-90 amount | 770,586.00 | 770,586.00 | PASS |
| 198 | 5 AR ageing | 61-90 no. of documents | 1.00 | 1.00 | PASS |
| 199 | 5 AR ageing | 90+ amount | 2,330,500.00 | 2,330,500.00 | PASS |
| 200 | 5 AR ageing | 90+ no. of documents | 2.00 | 2.00 | PASS |
| 201 | 5 AP ageing | Not due amount | 3,667,086.00 | 3,667,086.00 | PASS |
| 202 | 5 AP ageing | Not due no. of documents | 4.00 | 4.00 | PASS |
| 203 | 5 AP ageing | 1-30 amount | 169,122.00 | 169,122.00 | PASS |
| 204 | 5 AP ageing | 1-30 no. of documents | 2.00 | 2.00 | PASS |
| 205 | 5 AP ageing | 31-60 amount | 1,904,542.00 | 1,904,542.00 | PASS |
| 206 | 5 AP ageing | 31-60 no. of documents | 2.00 | 2.00 | PASS |
| 207 | 5 AP ageing | 61-90 amount | 530,230.00 | 530,230.00 | PASS |
| 208 | 5 AP ageing | 61-90 no. of documents | 1.00 | 1.00 | PASS |
| 209 | 5 AP ageing | 90+ amount | 124,136.00 | 124,136.00 | PASS |
| 210 | 5 AP ageing | 90+ no. of documents | 1.00 | 1.00 | PASS |
| 211 | 6 Party-wise | Customer CUST-001 outstanding | 0 | 0 | PASS |
| 212 | 6 Party-wise | Customer CUST-002 outstanding | 1,595,832.00 | 1,595,832.00 | PASS |
| 213 | 6 Party-wise | Customer CUST-003 outstanding | 1,293,634.00 | 1,293,634.00 | PASS |
| 214 | 6 Party-wise | Customer CUST-004 outstanding | 2,330,500.00 | 2,330,500.00 | PASS |
| 215 | 6 Party-wise | Customer CUST-005 outstanding | 1,872,542.00 | 1,872,542.00 | PASS |
| 216 | 6 Party-wise | Customer CUST-006 outstanding | 0 | 0 | PASS |
| 217 | 6 Party-wise | Customer CUST-007 outstanding | 0 | 0 | PASS |
| 218 | 6 Party-wise | Customer CUST-008 outstanding | 0 | 0 | PASS |
| 219 | 6 Party-wise | Customer CUST-009 outstanding | 0 | 0 | PASS |
| 220 | 6 Party-wise | Customer CUST-010 outstanding | 798,860.00 | 798,860.00 | PASS |
| 221 | 6 Party-wise | Customer CUST-011 outstanding | 827,180.00 | 827,180.00 | PASS |
| 222 | 6 Party-wise | Customer CUST-012 outstanding | 0 | 0 | PASS |
| 223 | 6 Party-wise | Customer CUST-013 outstanding | 30,000.00 | 30,000.00 | PASS |
| 224 | 6 Party-wise | Customer CUST-014 outstanding | 563,804.00 | 563,804.00 | PASS |
| 225 | 6 Party-wise | Customer CUST-015 outstanding | 0 | 0 | PASS |
| 226 | 6 Party-wise | Customer CUST-016 outstanding | 0 | 0 | PASS |
| 227 | 6 Party-wise | Customer CUST-017 outstanding | 0 | 0 | PASS |
| 228 | 6 Party-wise | Customer CUST-018 outstanding | 1,320,696.00 | 1,320,696.00 | PASS |
| 229 | 6 Party-wise | Vendor VEND-001 outstanding | 530,230.00 | 530,230.00 | PASS |
| 230 | 6 Party-wise | Vendor VEND-002 outstanding | 0 | 0 | PASS |
| 231 | 6 Party-wise | Vendor VEND-003 outstanding | 0 | 0 | PASS |
| 232 | 6 Party-wise | Vendor VEND-004 outstanding | 1,807,546.00 | 1,807,546.00 | PASS |
| 233 | 6 Party-wise | Vendor VEND-005 outstanding | 1,442,432.00 | 1,442,432.00 | PASS |
| 234 | 6 Party-wise | Vendor VEND-006 outstanding | 1,288,324.00 | 1,288,324.00 | PASS |
| 235 | 6 Party-wise | Vendor VEND-007 outstanding | 864,114.00 | 864,114.00 | PASS |
| 236 | 6 Party-wise | Vendor VEND-008 outstanding | 293,348.00 | 293,348.00 | PASS |
| 237 | 6 Party-wise | Vendor VEND-009 outstanding | 0 | 0 | PASS |
| 238 | 6 Party-wise | Vendor VEND-010 outstanding | 0 | 0 | PASS |
| 239 | 6 Party-wise | Vendor VEND-011 outstanding | 0 | 0 | PASS |
| 240 | 6 Party-wise | Vendor VEND-012 outstanding | 30,000.00 | 30,000.00 | PASS |
| 241 | 6 Party-wise | Vendor VEND-013 outstanding | 0 | 0 | PASS |
| 242 | 6 Party-wise | Vendor VEND-014 outstanding | 139,122.00 | 139,122.00 | PASS |
| 243 | 6 Party-wise | Vendor VEND-015 outstanding | 0 | 0 | PASS |
| 244 | 7 Budget | D01 expense budget | 6,478,000.00 | 6,478,000.00 | PASS |
| 245 | 7 Budget | D01 actual expense | 6,563,600.00 | 6,563,600.00 | PASS |
| 246 | 7 Budget | D01 variance % | 0.013214 | 0.013214 | PASS |
| 247 | 7 Budget | D02 expense budget | 48,058,000.00 | 48,058,000.00 | PASS |
| 248 | 7 Budget | D02 actual expense | 48,493,161.88 | 48,493,161.88 | PASS |
| 249 | 7 Budget | D02 variance % | 0.009055 | 0.009055 | PASS |
| 250 | 7 Budget | D03 expense budget | 3,837,000.00 | 3,837,000.00 | PASS |
| 251 | 7 Budget | D03 actual expense | 3,911,678.00 | 3,911,678.00 | PASS |
| 252 | 7 Budget | D03 variance % | 0.019463 | 0.019463 | PASS |
| 253 | 7 Budget | D04 expense budget | 2,446,000.00 | 2,446,000.00 | PASS |
| 254 | 7 Budget | D04 actual expense | 2,436,769.00 | 2,436,769.00 | PASS |
| 255 | 7 Budget | D04 variance % | -0.003774 | -0.003774 | PASS |
| 256 | 7 Budget | D05 expense budget | 1,164,000.00 | 1,164,000.00 | PASS |
| 257 | 7 Budget | D05 actual expense | 1,157,418.00 | 1,157,418.00 | PASS |
| 258 | 7 Budget | D05 variance % | -0.005655 | -0.005655 | PASS |
| 259 | 7 Budget | D06 expense budget | 0 | 0 | PASS |
| 260 | 7 Budget | D06 actual expense | 1,375,000.00 | 1,375,000.00 | PASS |
| 261 | 7 Budget | D06 variance % (zero budget: Excel 'n.a.', Power BI blank) | blank | blank | PASS |
| 262 | 7 Budget | D06 zero-budget status | Unbudgeted spend | Unbudgeted spend | PASS |
| 263 | 8 P&L lines | Revenue | 67,740,096.61 | 67,740,096.61 | PASS |
| 264 | 8 P&L lines | Cost of goods sold (COGS) | 39,289,200.00 | 39,289,200.00 | PASS |
| 265 | 8 P&L lines | Freight & Logistics | 1,430,200.00 | 1,430,200.00 | PASS |
| 266 | 8 P&L lines | Packaging | 547,372.88 | 547,372.88 | PASS |
| 267 | 8 P&L lines | Marketing Services | 597,000.00 | 597,000.00 | PASS |
| 268 | 8 P&L lines | IT Services | 269,300.00 | 269,300.00 | PASS |
| 269 | 8 P&L lines | Salaries & Wages | 12,046,523.00 | 12,046,523.00 | PASS |
| 270 | 8 P&L lines | Rent | 2,640,000.00 | 2,640,000.00 | PASS |
| 271 | 8 P&L lines | Utilities | 864,580.00 | 864,580.00 | PASS |
| 272 | 8 P&L lines | Software Subscriptions | 1,130,539.00 | 1,130,539.00 | PASS |
| 273 | 8 P&L lines | Digital Advertising | 2,377,017.00 | 2,377,017.00 | PASS |
| 274 | 8 P&L lines | Travel & Conveyance | 345,181.00 | 345,181.00 | PASS |
| 275 | 8 P&L lines | Recruitment | 219,707.00 | 219,707.00 | PASS |
| 276 | 8 P&L lines | Professional Fees | 262,321.00 | 262,321.00 | PASS |
| 277 | 8 P&L lines | Bank Charges | 18,686.00 | 18,686.00 | PASS |
| 278 | 8 P&L lines | Store Expansion | 1,375,000.00 | 1,375,000.00 | PASS |
| 279 | 8 P&L lines | Finance costs | 525,000.00 | 525,000.00 | PASS |
| 280 | 9 Source data | Vendor_Master rows loaded | 15.00 | 15.00 | PASS |
| 281 | 9 Source data | Customer_Master rows loaded | 18.00 | 18.00 | PASS |
| 282 | 9 Source data | Department_Master rows loaded | 6.00 | 6.00 | PASS |
| 283 | 9 Source data | Sales_Invoices rows loaded (unique InvoiceIDs; 1 duplicate removed) | 71.00 | 71.00 | PASS |
| 284 | 9 Source data | Customer_Receipts rows loaded | 66.00 | 66.00 | PASS |
| 285 | 9 Source data | Vendor_Invoices rows loaded | 68.00 | 68.00 | PASS |
| 286 | 9 Source data | Vendor_Payments rows loaded | 63.00 | 63.00 | PASS |
| 287 | 9 Source data | Expenses rows loaded | 146.00 | 146.00 | PASS |
| 288 | 9 Source data | Bank_Statement rows loaded | 281.00 | 281.00 | PASS |
| 289 | 9 Source data | Cashbook rows loaded | 283.00 | 283.00 | PASS |
| 290 | 9 Source data | Monthly_Budget rows loaded | 72.00 | 72.00 | PASS |
| 291 | 9 Source data | Opening_Balances rows loaded | 7.00 | 7.00 | PASS |
| 292 | 9 Source data | Duplicate invoice IDs detected | 1.00 | 1.00 | PASS |
| 293 | 10 Test cases | INV-2526-0063 Outstanding (AR partial receipt: 80,000 billed, 50,000 received) | 30,000.00 | 30,000.00 | PASS |
| 294 | 10 Test cases | INV-2526-0063 Status (AR partial receipt status) | Partially paid | Partially paid | PASS |
| 295 | 10 Test cases | BILL-2526-0062 Outstanding (AP partial payment: 50,000 billed, 20,000 paid) | 30,000.00 | 30,000.00 | PASS |
| 296 | 10 Test cases | BILL-2526-0062 OverdueDays (AP partial payment: days overdue at 31-Mar-2026) | 10.00 | 10.00 | PASS |
| 297 | 10 Test cases | BILL-2526-0062 Status (AP partial payment status) | Partially paid | Partially paid | PASS |
| 298 | 10 Test cases | INV-2526-0055 (disputed) still outstanding > 0 | yes | yes | PASS |
| 299 | 10 Test cases | BILL-2526-0044 (disputed) still outstanding > 0 | yes | yes | PASS |
