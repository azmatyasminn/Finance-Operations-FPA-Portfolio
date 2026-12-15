# Source documents (not redistributed)

The two Infosys annual reports used in this analysis are **Infosys Limited's copyrighted publications**. They are publicly filed with the National Stock Exchange of India (NSE), but they are **not included in this public repository**. Every figure taken from them is cited in [`../Source_Register.csv`](../Source_Register.csv) with its report, PDF page, printed page, statement, note and label as printed.

| Report | NSE filing | File name as filed | SHA-256 |
|---|---|---|---|
| Infosys Integrated Annual Report 2025-26 | Revised submission, 30-May-2026, 384 pages | `AR_29313_INFY_2025_2026_U_8985411_30052026200413.pdf` | `4fc4a071157f446bfc96f71763159122059c9881870e245cb9383069906bf3e8` |
| Infosys Integrated Annual Report 2024-25 | 02-Jun-2025, 370 pages | `AR_26481_INFY_2024_2025_A_02062025153945.pdf` | `6224d11244d3f44f7e95901428a8ff23164f383cd1960e02a47483c48612a3c5` |

**Where they came from:** NSE's corporate-filings archive (`nsearchives.nseindia.in`), via the annual-report listing for symbol **INFY** (NSE → Corporate Filings → Annual Reports). Both reports are also published by Infosys on its investor-relations pages.

**To re-run the Infosys tests** (`../scripts/test_infosys.py`):
1. Download the two reports from NSE.
2. Place them in this folder under the file names above.
3. Check them with `sha256sum -c SHA256SUMS.txt`. The checksums above are the ones the analysis was built and tested with. A different revision of a filing would give a different checksum.
