# Omanwa John Reconciliation - Bluewave Multisupplies Statements

Account: BLUEWAVE MULTISUPPLIES, National Bank (A Subsidiary of Access Bank PLC), account 01020227022000, KES

## Statements
| Year | Period | Pages | Original PDF |
|---|---|---|---|
| 2024 | 2024-01-10 to 2024-12-31 | 433 | `statements/original/20240110-206251-7700109826-BMSUSER2.pdf` |
| 2025 | 2025-01-01 to 2025-12-31 | 676 | `statements/original/20250101-647306-7700109826-BMSUSER2.pdf` |

## Excel files (per year)
- `excel/Bluewave Statement <year> - Print Replica.xlsx` - print replica of the PDF. One sheet per page (Page 001, Page 002, ...), each set to print on one A4 page. Export with File > Export / Save as PDF, Options: Entire workbook, A4, no scaling changes.
- `excel/Bluewave Statement <year> - Transactions Data.xlsx` - working data: Transactions sheet (running-balance check on every row) and Monthly Summary sheet (credits, debits, net movement and month-end balance per month, formula-linked).

## Conversion scripts (Python, in `scripts/`)
- `extract.py` - reads every PDF page (text positions, cell borders, fills) with pdfplumber into JSON. Usage: `python3 extract.py <start_page> <end_page> <pdf_path> <json_prefix>`.
- `build_replica_2025.py` / `build_replica_2024.py` - builds the Print Replica workbook (one sheet per PDF page) with xlsxwriter.
- `build_data_2025.py` / `build_data_2024.py` - builds the Transactions Data workbook with the Transactions and Monthly Summary sheets.
- Requirements: Python 3, pdfplumber, xlsxwriter, Pillow. Paths in the scripts point to the original working folder and should be adjusted before re-running.

## Key reconciliation figures

### 2024 (10 Jan - 31 Dec 2024)
- Opening balance: KES 0.00 (account opened with a Balance Takeon of KES 1,706,078.49 on 11 Jan 2024)
- Transactions: 4,577
- Total credits: KES 296,274,771.05
- Total debits: KES -292,414,428.50
- Running balance at 31 Dec 2024: KES 3,860,342.55
- Closing balance printed on statement: KES 1,355,195.95
- Difference: KES 2,505,146.60 = 17 entries booked in December 2024 with January 2025 value dates (statement closing balance is by value date).
- Every running balance agrees with the previous balance plus that row's credit or debit (0 breaks).

### 2025 (1 Jan - 31 Dec 2025)
- Opening balance (1 Jan 2025): KES 3,860,342.55 - agrees exactly with the 2024 running balance at 31 Dec 2024
- Transactions: 6,919
- Total credits: KES 504,260,469.72
- Total debits: KES -501,308,646.15
- Running balance at 31 Dec 2025: KES 6,812,166.12
- Closing balance printed on statement: KES 6,214,240.17
- Difference: KES 597,925.95 = entries booked in December 2025 with January 2026 value dates (statement closing balance is by value date).
- Every running balance agrees with the previous balance plus that row's credit or debit (0 breaks).

## Log
- 2026-12-02: Initial upload of 2025 original PDF, print replica workbook and transactions data workbook.
- 2026-12-02: Added 2024 original PDF, print replica workbook and transactions data workbook; README updated with 2024 figures and the 2024-to-2025 balance link.
- 2026-12-02: Added the conversion scripts in `scripts/` so the Excel files can be regenerated from the PDFs.
