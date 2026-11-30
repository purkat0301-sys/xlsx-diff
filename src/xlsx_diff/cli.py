from __future__ import annotations

import argparse
import sys
from pathlib import Path

from . import __version__, reports
from .core import DiffError, Options, diff_files


def build_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(prog="xlsx-diff", description="Compare two Excel workbooks (or CSV files) cell by cell.",
                                epilog="Exit codes: 0 identical, 1 differences found, 2 error.")
    p.add_argument("old")
    p.add_argument("new")
    p.add_argument("--key", help="match rows by this column (header text or letter) instead of by position")
    p.add_argument("--header-row", type=int, default=1, help="row holding the headers when using --key (default 1)")
    p.add_argument("--sheet", action="append", help="compare only this sheet (repeatable)")
    p.add_argument("--ignore-sheet", action="append", default=[], help="skip this sheet (repeatable)")
    p.add_argument("--tolerance", type=float, default=0.0, help="treat numbers closer than this as equal")
    p.add_argument("--ignore-case", action="store_true")
    p.add_argument("--strip", action="store_true", help="collapse whitespace in text before comparing")
    g = p.add_mutually_exclusive_group()
    g.add_argument("--values-only", action="store_true", help="compare results only, not formula text")
    g.add_argument("--formulas-only", action="store_true", help="compare formula text, not recalculated results")
    c = p.add_argument_group("CSV input (.csv / .tsv, either side)")
    c.add_argument("--csv-encoding", help="encoding for CSV files that are not valid UTF-8, e.g. cp1252, cp1251, gb18030")
    c.add_argument("--csv-delimiter", help="CSV delimiter (default: detected from , ; tab |); 'tab' for tab")
    c.add_argument("--csv-decimal", choices=[".", ","], default=".", help="decimal separator in CSV numbers (default .)")
    c.add_argument("--csv-text", action="store_true", help="compare CSV fields as text; do not read numbers, dates or TRUE/FALSE")
    p.add_argument("--format", choices=["text", "markdown", "json", "html"], help="report format (default text, or from -o extension)")
    p.add_argument("-o", "--output", help="write the report to this file")
    p.add_argument("--limit", type=int, default=200, help="max row changes shown per sheet in text/markdown (default 200)")
    p.add_argument("--version", action="version", version=f"xlsx-diff {__version__}")
    return p


EXT = {".md": "markdown", ".json": "json", ".html": "html", ".htm": "html", ".txt": "text"}


def main(argv: list[str] | None = None) -> int:
    args = build_parser().parse_args(argv)
    fmt = args.format or (EXT.get(Path(args.output).suffix.lower()) if args.output else None) or "text"
    o = Options(key=args.key, header_row=args.header_row, tolerance=args.tolerance, ignore_case=args.ignore_case,
                strip=args.strip, sheets=args.sheet, ignore_sheets=args.ignore_sheet,
                compare="values" if args.values_only else "formulas" if args.formulas_only else "both",
                csv_encoding=args.csv_encoding,
                csv_delimiter={"tab": "\t", "\\t": "\t"}.get(args.csv_delimiter, args.csv_delimiter),
                csv_decimal=args.csv_decimal, csv_typed=not args.csv_text)
    try:
        d = diff_files(args.old, args.new, o)
    except DiffError as exc:
        print(f"error: {exc}", file=sys.stderr)
        return 2
    text = {"text": lambda: reports.to_text(d, args.limit), "markdown": lambda: reports.to_markdown(d, args.limit),
            "json": lambda: reports.to_json(d), "html": lambda: reports.to_html(d)}[fmt]()
    if args.output:
        Path(args.output).write_text(text, encoding="utf-8")
        print(f"wrote {args.output} ({'identical' if d.identical else 'differences found'})")
    else:
        sys.stdout.write(text)
    return 0 if d.identical else 1


if __name__ == "__main__":
    raise SystemExit(main())
