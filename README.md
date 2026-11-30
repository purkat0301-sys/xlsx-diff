> **Need to know what actually changed between two versions of an Excel file? Start here.**
> xlsx-diff compares two workbooks cell by cell, lines up inserted and deleted rows, understands formulas, and prints a report you can paste into a pull request.

<div align="center">

# xlsx-diff

**A cell-level diff for `.xlsx` files that does not panic when you insert a row.**

[![CI](https://github.com/purkat0301-sys/xlsx-diff/actions/workflows/ci.yml/badge.svg)](https://github.com/purkat0301-sys/xlsx-diff/actions/workflows/ci.yml)
[![License: MIT](https://img.shields.io/badge/license-MIT-blue.svg)](LICENSE)
[![Python 3.10+](https://img.shields.io/badge/python-3.10%2B-3776AB.svg)](pyproject.toml)

<img src="docs/report.png" alt="HTML report: changed cells highlighted yellow, an added row green, a removed row red" width="760">

<sub>The HTML report for the two example workbooks in <a href="examples">examples/</a> (<code>xlsx-diff old.xlsx new.xlsx --key Invoice -o report.html</code>).</sub>

</div>

---

## Why

Spreadsheets get emailed back and forth as `report_v3_final2.xlsx`. "What did they change?" is then answered by eye. Naive comparisons make it worse: insert one row near the top and every row below it looks different.

- **Rows are aligned**, so an inserted or deleted row is one change. Rows that were edited and moved by an insert are still paired up.
- **Or match by a key column** (`--key Invoice`): reordering is not a change.
- **Formula aware.** A changed formula is reported as such. If only the *result* moved because an input changed, it is labelled `recalculated`, so you can tell cause from effect.
- **Fill-down friendly.** `=C3*0.1` in row 3 and `=C4*0.1` in row 4 are the same formula; inserting a row does not make them "different".
- **CSV too.** Compare a `.csv` with another CSV or with a sheet of a workbook, e.g. to check that an export matches its source. Numbers, ISO dates and `TRUE`/`FALSE` are read as values, so `1200` in a CSV equals `1200.0` in Excel, while IDs like `007` stay text.
- **Reports for people and for CI:** text, Markdown (for PR comments), JSON, and self-contained HTML. Exit code `1` when there are differences.
- Runs locally. The only dependency is `openpyxl`.

## Quick start

```bash
pip install git+https://github.com/purkat0301-sys/xlsx-diff

xlsx-diff old.xlsx new.xlsx                  # text report
xlsx-diff old.xlsx new.xlsx --key Invoice    # match rows by the "Invoice" column
xlsx-diff old.xlsx new.xlsx -o report.html   # also .md, .json, .txt
xlsx-diff report.xlsx export.csv             # does the CSV export match the workbook?
```

Real output on the bundled example files (fictional invoices):

<img src="docs/terminal.svg" alt="Terminal output of xlsx-diff with a key column" width="860">

## What gets compared

| Situation | Reported as |
|---|---|
| A cell value differs | `value` |
| A formula's text differs | `formula` |
| Same formula, different result | `recalculated` |
| Row only in the new file / only in the old file | `row added` / `row removed` |
| Sheet only in one file | `added` / `removed` |

## Options

| Option | Meaning |
|---|---|
| `--key COL` | Match rows by a column: header text (`Invoice`) or letter (`A`). `--header-row N` if headers are not in row 1 |
| `--sheet NAME`, `--ignore-sheet NAME` | Limit the comparison (repeatable) |
| `--tolerance 0.01` | Numbers closer than this count as equal |
| `--ignore-case`, `--strip` | Ignore letter case; collapse extra whitespace |
| `--values-only` / `--formulas-only` | Compare results only, or formula text only |
| `--format text\|markdown\|json\|html`, `-o FILE` | Report format; `-o` picks it from the extension |
| `--limit N` | Max row changes per sheet in text and Markdown |
| `--csv-delimiter`, `--csv-decimal ,`, `--csv-encoding cp1252`, `--csv-text` | CSV input: delimiter (detected by default), decimal comma, encoding for non-UTF-8 files, compare raw text |

Exit codes: `0` identical, `1` differences found, `2` error (missing file, unreadable workbook, unknown key column).

## Use it in CI

```yaml
- run: pip install git+https://github.com/purkat0301-sys/xlsx-diff
- run: xlsx-diff baseline.xlsx build/output.xlsx --key Id --tolerance 0.005 -o diff.md
```

## Limitations (please read)

- **Cached results.** Formula results are read from the values the saving program stored. Files written by scripts (for example openpyxl) have none; xlsx-diff says so and compares formula text only. It never recalculates.
- Only cell content is compared: no formatting, colours, column widths, comments, charts, images, data validation, conditional formats or defined names. Hidden sheets and rows are compared like any other.
- `.xlsx`, `.xlsm`, `.csv` and `.tsv`; no `.xls` or `.ods`.
- A CSV is compared with one workbook sheet (the first, or the one given with `--sheet`) and holds results only, so formula text is not compared on that side. Dates are recognised only in ISO form (`2026-11-30`); other date text is compared as text.
- Row alignment in position mode is a heuristic (matching rows, then pairing rows that share at least half their cells). Use `--key` when your data has a unique id.
- Duplicate keys: only the first row with a key is compared, and a note says so.
- Both workbooks are loaded into memory; very large files will be slow. It was only tested on small files.
- Formula references are made relative per cell to ignore row shifts; references to other sheets or absolute references (`$A$1`) that move because of an insert are reported as changes.

## Compared with other options

- **Microsoft Spreadsheet Compare** ships with some Windows editions of Office; xlsx-diff runs anywhere Python does and prints text or JSON for scripts.
- **[python-excel-automation/excel-diff](https://github.com/python-excel-automation/excel-diff)** produces a highlighted diff workbook; I found it by searching GitHub on 2026-11-29 and did not run it. xlsx-diff differs in key-column matching, formula/recalculated labelling and Markdown/JSON/HTML reports.
- **Eyeballing** costs the most.

## Develop

```bash
python -m pip install -r requirements-dev.txt -e .
python -m pytest
python scripts/make_examples.py   # rebuild examples/ (needs LibreOffice)
```

Dependencies are pinned in `requirements-dev.txt`, and the workflow actions are pinned to commit SHAs. Plan: [ROADMAP.md](ROADMAP.md). Changes: [CHANGELOG.md](CHANGELOG.md).

## License

MIT, see [LICENSE](LICENSE).
