# Omanwa John Reconciliation - Bluewave Multisupplies Statements

Account: BLUEWAVE MULTISUPPLIES, National Bank (A Subsidiary of Access Bank PLC), account 01020227022000, KES

## Statements
| Year | Period | Pages | Original PDF |
|---|---|---|---|
| 2024 | 2024-01-10 to 2024-12-31 | 433 | `statements/original/20240110-206251-7700109826-BMSUSER2.pdf` |
| 2025 | 2025-01-01 to 2025-12-31 | 676 | `statements/original/20250101-647306-7700109826-BMSUSER2.pdf` |

## M-PESA statements (Merchant Account, Shortcode 6377016, BLUEWAVE MULTISUPPLIES LTD 1)
| Year | Period | Pages | Original PDF |
|---|---|---|---|
| 2024 | 1 Jan 2024 - 31 Dec 2024 | 263 | `statements/original/mpesa/MPESA_Statement_from_1st_January_2024_to_31st_December_2024_6377016_Merchant_Account_1795623081.pdf` |
| 2025 | 1 Jan 2025 - 31 Dec 2025 | 383 | `statements/original/mpesa/MPESA_Statement_from_1st_January_2025_to_31st_December_2025_6377016_Merchant_Account_1795684369.pdf` |

M-PESA Excel files are in `excel/mpesa/`: `M-PESA Statement <year> - Print Replica.xlsx` (one sheet per page, with the Safaricom banner, QR code, approval stamp and watermark images) and `M-PESA Statement <year> - Transactions Data.xlsx` (Transactions and Monthly Summary sheets).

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

### M-PESA 2024
- Transactions: 8,361 (matches "Total Transactions" on page 1)
- Total Paid In: KES 85,844,581.00 (matches statement summary exactly)
- Total Withdrawn: KES 85,257,296.34 (statement summary shows 85,257,296.33 - 1 cent rounding in Safaricom's summary)
- Balance before first transaction (derived): KES 879,172.00; closing balance 31 Dec 2024: KES 1,760,393.79
- Running balance does not fully tie: 17 rows where the balance jumps by an amount not explained by the listed transaction, totalling KES 293,937.13 (flagged CHECK in the Transactions sheet) - to be raised with Safaricom / the client.

### M-PESA 2025
- Transactions: 11,713 (matches page 1)
- Total Paid In: KES 116,683,759.00 (matches summary exactly)
- Total Withdrawn: KES 114,442,424.69 (summary shows 114,442,424.68 - 1 cent rounding)
- Opening balance: KES 1,760,393.79 - agrees exactly with the 2024 closing balance; closing balance 31 Dec 2025: KES 4,001,728.10
- Overall the balance ties exactly (opening + paid in - withdrawn = closing). 470 rows are flagged CHECK because transactions completed close together are listed slightly out of balance order; these net to zero.

## Log
- 2026-12-02: Initial upload of 2025 original PDF, print replica workbook and transactions data workbook.
- 2026-12-02: Added 2024 original PDF, print replica workbook and transactions data workbook; README updated with 2024 figures and the 2024-to-2025 balance link.
- 2026-12-02: Added the conversion scripts in `scripts/` so the Excel files can be regenerated from the PDFs.
- 2026-12-02: Added M-PESA merchant statements for 2024 and 2025 (original PDFs, print replica and transactions data workbooks) and the M-PESA conversion scripts in `scripts/mpesa/`.

## Update 2 Dec 2026 - replica fixes (v3)

**National Bank replicas (2024 and 2025)**
- Fixed rows that were missing from the files, which squashed the National Bank logo and shortened page 1.
- "Account Name" and the "Important Information" / "Account Information" headings now sit in their correct columns.
- Turned off the "number stored as text" warnings (the green triangles).
- Every sheet is set to A4, portrait, fit to 1 page.

**M-PESA replicas (2024 and 2025)**
- Each table row is now a single Excel row. Multi-line cells hold their lines in one wrapped cell, so text is no longer clipped.
- Table text shrinks to 6.5pt only where 7pt lines cannot fit inside the original row height.
- The rows stay in Safaricom's order (newest first), the same as the original statement.

**M-PESA Transactions Data**
- Rows are now sorted oldest first.
- The balance check compares each row with the row above it.
- The month-end balance formula uses LOOKUP to find the last transaction of the month.
