# Prompt: build the DCR PDF-to-Excel extraction tool

## Objective
I upload a folder of 10 to 200 PDF Distributor Collection Reports (one per cinema, movie and screen type) for one week.
The tool reads every PDF and writes one Excel file with one row per cinema + movie. Images in the folder are ignored.
Speed and accuracy both matter. A wrong number is worse than a flagged one.

## Output
Excel `Distributor_Collection_Summary.xlsx`, sheet `Collection Report`, blue header row, columns exactly:

| Cinema Name | Movie Name | Week Period | Net Amount | Deduction Amount | Total Amount |
|---|---|---|---|---|---|

- Week Period: `Week 1 (06-Nov-26 to 12-Nov-26)`. Dates come from the folder name `dd.mm.yy TO dd.mm.yy`. The week number comes from the report.
- Amounts: numbers (not text), format `#,##0.00`.
- Rows in PDF file-name order, case-insensitive.
- Second sheet `Audit`: per file the layout detected, how Net and Deduction were read, flags, notes. No other sheets.
- Rows with any failed check are highlighted yellow with a cell comment giving the reason.

## Field rules
- Net Amount: the weekly Total Nett (Friday to Thursday), not the day figure.
- Deduction Amount: the report's Total Deduction for the week (show tax, advertisement, other deductions).
- Total Amount: Net - Deduction. Must equal the Total printed in the report.
- Cinema Name: from the report header. If the header has only an address, a GST code or a repeated token, use the file name. Allow a `cinema_aliases.csv` override.
- Movie Name: as printed in the report, tidied (drop cut-off fragments such as `(2D HI`, repeated `(Hindi)`, trailing dates).
- Same cinema + movie + week in two files: keep both rows and tag the movie with the screen or 2D/3D, never merge or drop.
- Exact duplicate files: keep one.

## The PDFs are NOT one format
Expect about 12 layout families from different billing software. Detect the family first, then parse with a per-family routine:
1. Crystal-style `DISTRIBUTOR COLLECTION REPORT`: footer `Total Nett / Total Deduction / Total`.
2. Bigtree `Distributor Report`: header lines vary, movie name is in the show header line `Show, MOVIE (SCREEN n) @ time`.
3. `Daily Collection Report` (Roongta, Movie Magic, Om, K Movie Star, Eylex): `Weekly Nett` block with deductions.
4. Justickets: `Grand Total (current week)`.
5. V2 / Day Wise / Week Wise (Natraj, Nathganga, Gunjan).
6. Nexus (`Movie :` and `Show Date`), City Plus, Gunjan hand form, Nandan (front page + weekly page).
7. Wide Angle: no weekly total. Sum the 7 daily Grand Totals. A day showing `- - - -` counts as 0. Deduction 0.
8. Scanned or handwritten PDFs (phone photos, no text layer): OCR is unreliable. Read them once by eye, store in `manual_entries.csv` (file, cinema, movie, week, net, deduction, note), and mark those rows MANUAL.
9. One PDF can hold several reports (several screens). Produce one row per report.

## Validation (every row)
1. Net - Deduction = Total.
2. The 7 daily nets printed in the report add up to the weekly Net.
3. The Grand Total row contains the Net.
4. A report date inside the period (flag if it is not the last day: the film may have stopped running).
5. Movie, week and cinema are present.
Any failure: yellow row, reason in the comment and in `Audit`. Never guess a number.

## Tech stack
Python 3.10+, `pdfplumber` for text with positions (no poppler, no OCR dependency), `openpyxl` for Excel. Regex per family on whitespace-flattened text. One command: `python dcr_extract.py "<folder>"`. Target under 1 second per PDF.

## Edge cases to handle
- Numbers split by spaces (`1 ,765.00`) or printed `Rs.`.
- Footer Total Nett that disagrees with Total + Deduction: trust Total + Deduction and note it.
- Deduction page missing from a scan: leave Deduction blank, flag the row.
- Zero-sales reports (film not running): keep the row with 0.00.

## Acceptance tests
- Row count equals the number of reports in the PDFs (a PDF with 3 reports gives 3 rows).
- Spot check 10 rows against the PDFs by eye: all amounts match to the paisa.
- Zero rows with NET NOT FOUND. Every flag is explained in `Audit`.
- A new folder for a later week runs with no code change.
