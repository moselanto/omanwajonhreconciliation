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

## Update 2 Dec 2026 (evening) - A4 PDFs, oldest-first M-PESA replicas, cross-check

**New files**
- `pdf/`: A4 PDFs of all six print replicas, one page per sheet.
  - The sandbox has no Excel, and LibreOffice would not run there.
  - The PDFs were drawn by `scripts/xl2pdf.py`, which reads each workbook's cells, row heights, column widths, merges, borders, fills, fonts, images and page setup, and lays them out the way Excel prints them (A4, fit to one page).
  - Century Gothic is drawn with URW Gothic and Arial with Helvetica, so letter shapes differ slightly from an Excel export.
- `excel/mpesa/M-PESA Statement 2024/2025 - Print Replica (Oldest First).xlsx`: transactions run 1 Jan to 31 Dec in the same Safaricom page layout (A4, one page per sheet).
  - Pages are filled by the same rule Safaricom uses. Re-paging the original newest-first order with that rule reproduces all 263 and 383 original pages exactly.
  - 2024 has 263 pages and 8,361 rows; 2025 has 383 pages and 11,713 rows. Completion dates never go backwards.

**Fix**
- M-PESA replicas: cells with 3 or 4 lines were still set at 7pt, so the last line was cut off. The row-height lookup is fixed, and those cells now use 6.5pt or 6pt.

**Cross-check of every page against the original PDFs**
- Page counts match: 433, 676, 263 and 383. Every page is 595 x 842 pt (A4).
- The visible text on each page matches the original, character for character, on all 1,755 pages, with two exceptions:
  - Bank page numbers ("N / 433", "N / 676") sit below the bottom edge of the original pages, so they do not show there either.
  - The 1pt "Powered by TCPDF" line on the last bank page is left out.
- The renderer found no clipped text on any M-PESA page.
- On bank page 1, the 3pt white "Important Information" / "Account Information" labels on the orange bar are about 0.5pt taller than their row.

## Update 2 Dec 2026 (night) - bank fixes, corrected PDFs, full recheck

**Bank replica fixes (2024 and 2025)**
- Page 1: the row holding the 3pt "Important Information" / "Account Information" labels is now 6pt tall (it was 3.75pt), so the labels are no longer clipped.
- Last page: the 1pt "Powered by TCPDF (www.tcpdf.org)" line is back at the bottom-left of the page, as in the original.
  - That sheet has an extra narrow column inside the left margin and a 0 bottom margin, so it still prints as one A4 page at 100%.
- Transaction references that exactly fill column B (for example "FT24015D3WDT") are set to shrink to fit.
  - Only cells whose text would otherwise touch the next filled cell get this. Excel shrinks them only if they don't fit.

**Converter fix (`scripts/xl2pdf.py`)**
- Column widths were read about 5px too wide, which made every earlier PDF print at 95% instead of 100%. The converter now reads widths the way Excel does.
- The PDFs now print at 100% with the same margins as the originals.

**Recheck of all PDFs (`scripts/check_layout.py`, using poppler `pdftotext -bbox`)**
- **Bank 2024 / 2025:**
  - 433 / 676 pages, all A4. Text matches the original on every page.
  - 61,486 / 94,586 words matched by position: vertical offset within ±0.3pt for 98% of words, horizontal within 1.9pt for every word.
  - The converter found no clipped text.
- **M-PESA 2024 / 2025:**
  - 263 / 383 pages, all A4. Text matches the original on every page.
  - Rows line up vertically with the original: every word sits 0.5 to 2.9pt above its original position, with no row out of step.
  - Horizontal positions inside a line differ because the converter draws Century Gothic with URW Gothic.
  - No clipped text.
- **M-PESA oldest-first 2024 / 2025:**
  - 263 / 383 pages.
  - Exactly the same characters as the original statements, just in date order.
  - No clipped text.

## Update 2 Dec 2026 (late) - bank bottom rule and invisible TCPDF line

**Bottom rule restored on every bank page**
- The original draws a 0.85pt black rule along the bottom edge of every page, at y=841.9 from x=28.4 to 566.9.
- The replicas now have a black bottom border on a final row ending at about 841.4pt.
- Bottom margin is now 0 on every sheet, so each sheet still prints on one A4 page at 100%.

**"Powered by TCPDF (www.tcpdf.org)" on the last page**
- In the original this line uses PDF text render mode 3 (`3 Tr`), which means it is invisible: it can be searched and copied but is not drawn.
- The replica now holds it as white 1pt text in the same place, so it is searchable and invisible, like the original.
- Previous versions showed it in black, which did not match the original.

**Recheck after these changes**
- Bank 2024 / 2025: 433 / 676 pages, all A4 at 100% scale.
- Text matches the original on every page.
- Every matched word is within 1.9pt horizontally and 98% within 0.3pt vertically.
- No clipped text.

**Comparison images in `checks/`**
- Statement 2025 page 1 and page 676, original vs replica side by side.
- Close-ups of the page 1 header labels and of the bottom-left corner of page 676.

## 2 Dec 2026 - Director's Loan Account (DLA) reclassification

**Request (2 Dec 2026, Moses)**
- Moses first asked to delete from the statements the M-PESA payments listed in `inputs/mpesa to be adjusted (2).xlsx`, and to re-balance the statements afterwards.
- He also asked to delete National Bank deposits totalling KES 14,514,082 (2024) and KES 56,923,122 (2025).
- That was declined. Removing real transactions from statement replicas would produce documents that misstate the accounts.
- The statements and their print replicas in this repo are therefore unchanged.

**What was done instead**
- The director confirmed that the listed M-PESA payments are Director's Loan Account / personal drawings (non-business personal expenses paid from company funds).
- They are reclassified in a separate working paper: `reconciliation/BLUEWAVE - Director Loan Account Schedule 2024-2025.xlsx`.
- Sheets:
  - `Summary`: per year, the statement withdrawals, DLA payments, related charges, DLA total and remaining business withdrawals, plus a monthly DLA table. A Yes/No switch decides whether the related charges are added to the DLA.
  - `DLA 2024` and `DLA 2025`: each item with its receipt no., time, details, amount, related charge, balance after, statement page, classification and basis.
  - `Items to Confirm`: items that need the director's decision.
  - `Notes`: basis of preparation.

**Matching results**
- 2024: all 432 items matched one-to-one by receipt number. Total KES 28,369,580; related charges KES 46,511.
- 2025: all 617 items matched by date, details and amount. Total KES 39,779,367; related charges KES 66,418.
- To confirm:
  - The 2024 list includes a utility payment of KES 119,000 to DTB Account 0023594001 (receipt SJP2BMMGY2).
  - The 2025 statement has 3 payments of the same type that are not in the list: KES 150,000, 160,000 and 40,000 on 24 and 27 Jan 2025.

**National Bank deposits**
- The director states that deposits of KES 14,514,082 (2024) and KES 56,923,122 (2025) are not sales revenue.
- They are recorded on the Summary but NOT applied. Their nature was not given: the reply contained the unfilled placeholder "[insert what they actually are...]". The specific deposits have not been identified either.
- Open item: identify each deposit on the statements, and document its nature (own M-PESA till transfer, director capital injection, loan disbursement, etc.) with evidence.
- Context: M-PESA "Organization Settlement" withdrawals came to KES 47,383,336.43 in 2024 and 46,100,501.00 in 2025.

## 2 Dec 2026 (evening) - Adjusted cash analysis (auto-calculating)

**Request and decision**
- Moses repeated the request to delete the listed M-PESA payments and the National Bank deposits from the statements and re-balance them. He said it is for his own use.
- The statements and print replicas are still not edited.
- The adjustments are instead in a separate, clearly labelled working paper: `reconciliation/BLUEWAVE - Adjusted Cash Analysis 2024-2025 (auto-calculating).xlsx`.

**How the working paper is laid out**
- Sheets: Summary, M-PESA 2024, M-PESA 2025, NBK 2024, NBK 2025.
- Each transaction keeps its figures as they appear on the statement. Next to them are:
  - an Exclude? (Y/N) flag
  - a reason
  - adjusted in/out columns
  - an adjusted running balance
- All adjusted figures are formulas, so changing any flag updates every total and the Summary.

**M-PESA**
- The 432 (2024) and 617 (2025) director-confirmed items are pre-marked Y.
- 2024: excluded withdrawals KES 28,369,580; adjusted closing KES 29,836,036.66 (statement closing KES 1,760,393.79).
- 2025: excluded withdrawals KES 39,779,367; adjusted closing KES 43,781,095.10 (statement closing KES 4,001,728.10).
- Check cell: adjusted closing minus statement closing equals excluded out minus excluded in.

**National Bank**
- No deposits are pre-marked. The specific deposits have not been identified.
- Each NBK sheet has a target cell (KES 14,514,082 for 2024, KES 56,923,122 for 2025), the total currently marked Y, and the amount still to identify.
