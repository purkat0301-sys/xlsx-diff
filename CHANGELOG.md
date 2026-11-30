# Changelog

Dates are Asia/Shanghai.

## [0.2.0] - 2026-11-30
- CSV and TSV input on either side: CSV vs CSV, or CSV vs one workbook sheet (the first, or `--sheet NAME`; a note says which). Numbers, ISO dates/datetimes and TRUE/FALSE are read as typed values; values with leading zeros stay text. Workbook formulas are compared by their cached results against the CSV.
- Options `--csv-delimiter` (default: detected), `--csv-decimal ,`, `--csv-encoding` (used only for files that are not valid UTF-8) and `--csv-text`.
- `examples/invoices_new_libreoffice.csv` (LibreOffice's CSV export of `invoices_new.xlsx`); CI checks that xlsx-diff reports it identical to the workbook.
- 26 tests (62 total), including a fresh LibreOffice export when LibreOffice is installed.

## [0.1.0] - 2026-11-29
- Cell-level diff of two `.xlsx` workbooks with row alignment and optional key column.
- Formula text vs recalculated result; relative formula comparison.
- Text, Markdown, JSON and HTML reports; exit codes for CI.
- Options: sheets, tolerance, case, whitespace, values-only, formulas-only.
