"""Read a .csv file as a one-sheet workbook of typed cells.

CSV has no types, so numbers, ISO dates and TRUE/FALSE are turned back into
the values a spreadsheet would hold. That way an exported CSV can be compared
with the workbook it came from. Text that only looks numeric because of a
leading zero (`007`) stays text.
"""
from __future__ import annotations

import csv
import datetime as dt
import io
import re

from .core import Cell, DiffError

DELIMITERS = ",;\t|"
INT_RE = re.compile(r"^[-+]?(?:0|[1-9]\d*)$")
FLOAT_RE = re.compile(r"^[-+]?(?:0|[1-9]\d*)?\.\d+(?:[eE][-+]?\d+)?$|^[-+]?(?:0|[1-9]\d*)(?:\.\d*)?[eE][-+]?\d+$|^[-+]?(?:0|[1-9]\d*)\.\d*$")
DATE_RE = re.compile(r"^\d{4}-\d{2}-\d{2}$")
DATETIME_RE = re.compile(r"^\d{4}-\d{2}-\d{2}[ T]\d{2}:\d{2}(?::\d{2}(?:\.\d+)?)?$")


def is_csv(path: str) -> bool:
    return str(path).lower().endswith((".csv", ".tsv"))


def parse_value(text: str, decimal: str = "."):
    """Typed value for one CSV field (str in, str/int/float/bool/datetime/None out)."""
    s = text.strip()
    if s == "":
        return None
    if s.upper() in ("TRUE", "FALSE"):
        return s.upper() == "TRUE"
    num = s
    if decimal == ",":
        if "." in num:  # with a decimal comma a point is not a valid number character here
            num = "\x00"
        num = num.replace(",", ".")
    if INT_RE.match(num):
        return int(num)
    if FLOAT_RE.match(num):
        return float(num)
    if DATE_RE.match(s):
        try:
            return dt.datetime.strptime(s, "%Y-%m-%d")
        except ValueError:
            return text
    if DATETIME_RE.match(s):
        try:
            return dt.datetime.fromisoformat(s.replace(" ", "T")).replace(microsecond=0)
        except ValueError:
            return text
    return text


def sniff_delimiter(sample: str, path: str) -> str:
    if str(path).lower().endswith(".tsv"):
        return "\t"
    try:
        return csv.Sniffer().sniff(sample, delimiters=DELIMITERS).delimiter
    except csv.Error:
        # fall back to the delimiter that appears most often in the first line
        first = sample.splitlines()[0] if sample else ""
        return max(DELIMITERS, key=first.count) if any(d in first for d in DELIMITERS) else ","


def read_csv(path: str, encoding: str | None = None, delimiter: str | None = None,
             decimal: str = ".", typed: bool = True) -> list[list[Cell]]:
    try:
        raw = open(path, "rb").read()
    except FileNotFoundError as exc:
        raise DiffError(f"{path}: file not found") from exc
    except OSError as exc:
        raise DiffError(f"{path}: cannot read ({exc})") from exc
    # Valid UTF-8 (with or without BOM) is read as UTF-8; `encoding` is the
    # fallback for files that are not, so one option works for both sides.
    try:
        text = raw.decode("utf-8-sig")
    except UnicodeDecodeError as exc:
        if not encoding:
            raise DiffError(f"{path}: not valid UTF-8; pass --csv-encoding "
                            "(for example cp1252, cp1251 or gb18030)") from exc
        try:
            text = raw.decode(encoding)
        except (UnicodeDecodeError, LookupError) as exc2:
            raise DiffError(f"{path}: cannot decode as UTF-8 or {encoding}") from exc2
    delim = delimiter or sniff_delimiter(text[:65536], path)
    rows: list[list[Cell]] = []
    for rec in csv.reader(io.StringIO(text, newline=""), delimiter=delim):
        row = [Cell(parse_value(v, decimal) if typed else (v if v != "" else None)) for v in rec]
        while row and row[-1] == Cell():
            row.pop()
        rows.append(row)
    while rows and not rows[-1]:
        rows.pop()
    return rows
