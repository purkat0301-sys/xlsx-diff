"""Read two workbooks and compute a structured diff.

Rows are aligned with a sequence matcher (or by a key column), so inserting a
row in the middle is one change, not "every row below it changed".
"""

from __future__ import annotations

import datetime as dt
import difflib
import math
import re
from dataclasses import dataclass, field
from decimal import Decimal

from openpyxl import load_workbook
from openpyxl.formula.tokenizer import Tokenizer, Token
from openpyxl.utils import column_index_from_string, get_column_letter


class DiffError(Exception):
    pass


_REF = re.compile(r"(?<![\w.])(\$?)([A-Za-z]{1,3})(\$?)(\d+)(?![\w(])")


def relativize(formula: str, row: int, col: int) -> str:
    """Rewrite A1 references as offsets from the cell that holds the formula.

    `=C3*0.1` in D3 and `=C4*0.1` in D4 become the same text, as they mean the same thing.
    Absolute parts ($) stay as written.
    """
    def one(m: re.Match) -> str:
        cabs, letters, rabs, digits = m.groups()
        try:
            c = column_index_from_string(letters.upper())
        except ValueError:
            return m.group(0)
        r = int(digits)
        cpart = f"C{c}" if cabs else f"C[{c - col}]"
        rpart = f"R{r}" if rabs else f"R[{r - row}]"
        return rpart + cpart

    try:
        tok = Tokenizer(formula)
    except Exception:
        return formula
    out = ["="]
    for t in tok.items:
        if t.type == Token.OPERAND and t.subtype == Token.RANGE:
            head, bang, ref = t.value.rpartition("!")  # leave the sheet name alone
            out.append(head + bang + _REF.sub(one, ref))
        else:
            out.append(t.value)
    return "".join(out)


@dataclass(frozen=True)
class Cell:
    value: object = None
    formula: str | None = None
    rel: str | None = None  # formula with references made relative to the cell, so a row insert is not a change


@dataclass
class Options:
    key: str | None = None  # header text or column letter
    header_row: int = 1
    tolerance: float = 0.0
    ignore_case: bool = False
    strip: bool = False
    sheets: list[str] | None = None
    ignore_sheets: list[str] = field(default_factory=list)
    compare: str = "both"  # both | values | formulas
    csv_encoding: str | None = None
    csv_delimiter: str | None = None
    csv_decimal: str = "."
    csv_typed: bool = True


@dataclass
class CellChange:
    column: str
    kind: str  # value | formula | recalculated | added | removed
    old: Cell
    new: Cell


@dataclass
class RowChange:
    kind: str  # added | removed | changed
    old_row: int | None
    new_row: int | None
    key: str | None
    cells: list[CellChange] = field(default_factory=list)
    values: list[Cell] = field(default_factory=list)  # for added / removed rows


@dataclass
class SheetDiff:
    name: str
    status: str  # same | changed | added | removed
    rows: list[RowChange] = field(default_factory=list)
    notes: list[str] = field(default_factory=list)

    def counts(self) -> dict[str, int]:
        c = {"added": 0, "removed": 0, "changed": 0}
        for r in self.rows:
            c[r.kind] += 1
        return c


@dataclass
class Diff:
    old: str
    new: str
    sheets: list[SheetDiff]
    warnings: list[str] = field(default_factory=list)

    @property
    def identical(self) -> bool:
        return all(s.status == "same" for s in self.sheets)


def _load(path: str):
    try:
        wf = load_workbook(path, data_only=False, read_only=False)
        wv = load_workbook(path, data_only=True, read_only=False)
    except FileNotFoundError as exc:
        raise DiffError(f"{path}: file not found") from exc
    except Exception as exc:  # corrupt, not a zip, wrong format
        raise DiffError(f"{path}: cannot read as .xlsx ({type(exc).__name__}: {exc})") from exc
    return wf, wv


def read_sheet(wf, wv, name: str) -> list[list[Cell]]:
    sf, sv = wf[name], wv[name]
    rows: list[list[Cell]] = []
    for rf, rv in zip(sf.iter_rows(), sv.iter_rows()):
        row = []
        for cf, cv in zip(rf, rv):
            f = cf.value
            if isinstance(f, str) and f.startswith("="):
                row.append(Cell(cv.value, f, relativize(f, cf.row, cf.column)))
            elif f is not None and hasattr(f, "text"):  # array formula object
                text = "=" + str(getattr(f, "text", "")).lstrip("=")
                row.append(Cell(cv.value, text, relativize(text, cf.row, cf.column)))
            else:
                row.append(Cell(f))
        while row and row[-1] == Cell():
            row.pop()
        rows.append(row)
    while rows and not rows[-1]:
        rows.pop()
    return rows


def _norm_value(v, o: Options):
    if v is None:
        return None
    if isinstance(v, bool):
        return v
    if isinstance(v, (int, float, Decimal)):
        return float(v)
    if isinstance(v, dt.datetime):
        return v.replace(microsecond=0)
    if isinstance(v, str):
        if o.strip:
            v = " ".join(v.split())
        if o.ignore_case:
            v = v.casefold()
        return None if v == "" else v
    return v


def values_equal(a, b, o: Options) -> bool:
    a, b = _norm_value(a, o), _norm_value(b, o)
    if isinstance(a, float) and isinstance(b, float) and not isinstance(a, bool):
        return math.isclose(a, b, rel_tol=0.0, abs_tol=o.tolerance) if o.tolerance else a == b
    return a == b


def cell_diff(old: Cell, new: Cell, column: str, o: Options) -> CellChange | None:
    same_value = values_equal(old.value, new.value, o)
    if o.compare == "values":
        return None if same_value else CellChange(column, "value", old, new)
    if old.rel != new.rel:
        return CellChange(column, "formula", old, new)
    if old.formula:  # same formula text on both sides
        if o.compare == "formulas" or same_value:
            return None
        return CellChange(column, "recalculated", old, new)
    return None if same_value else CellChange(column, "value", old, new)


def _signature(row: list[Cell], o: Options) -> tuple:
    sig = []
    for c in row:
        v = _norm_value(c.value, o)
        if o.compare != "values" and c.formula:
            sig.append(("f", c.rel, v if o.compare == "both" else None))
        else:
            sig.append(("v", v))
    while sig and sig[-1] == ("v", None):
        sig.pop()
    return tuple(sig)


def _cells(old: list[Cell], new: list[Cell], o: Options) -> list[CellChange]:
    out = []
    for i in range(max(len(old), len(new))):
        a = old[i] if i < len(old) else Cell()
        b = new[i] if i < len(new) else Cell()
        ch = cell_diff(a, b, get_column_letter(i + 1), o)
        if ch:
            out.append(ch)
    return out


def _similarity(x: list[Cell], y: list[Cell], o: Options) -> float:
    width = max(sum(1 for c in x if c != Cell()), sum(1 for c in y if c != Cell()), 1)
    same = 0
    for i in range(max(len(x), len(y))):
        a = x[i] if i < len(x) else Cell()
        b = y[i] if i < len(y) else Cell()
        if a == Cell() and b == Cell():
            continue
        ch = cell_diff(a, b, "", o)
        if ch is None or ch.kind == "recalculated":
            same += 1
    return same / width


def _pair_rows(a: list[list[Cell]], b: list[list[Cell]], o: Options) -> list[tuple[int | None, int | None]]:
    """Order-preserving pairing inside a block of changed rows: pair rows that share at least half their cells."""
    n, m = len(a), len(b)
    if n * m > 40000:  # very large block: fall back to position
        k = min(n, m)
        return [(i, i) for i in range(k)] + [(i, None) for i in range(k, n)] + [(None, j) for j in range(k, m)]
    score = [[_similarity(a[i], b[j], o) for j in range(m)] for i in range(n)]
    dp = [[0.0] * (m + 1) for _ in range(n + 1)]
    for i in range(n - 1, -1, -1):
        for j in range(m - 1, -1, -1):
            best = max(dp[i + 1][j], dp[i][j + 1])
            if score[i][j] >= 0.5:
                best = max(best, dp[i + 1][j + 1] + score[i][j])
            dp[i][j] = best
    out: list[tuple[int | None, int | None]] = []
    i = j = 0
    while i < n or j < m:
        if i < n and j < m and score[i][j] >= 0.5 and abs(dp[i][j] - (dp[i + 1][j + 1] + score[i][j])) < 1e-9:
            out.append((i, j)); i += 1; j += 1
        elif j >= m or (i < n and dp[i + 1][j] >= dp[i][j + 1]):
            out.append((i, None)); i += 1
        else:
            out.append((None, j)); j += 1
    return out


def _diff_positional(a: list[list[Cell]], b: list[list[Cell]], o: Options) -> list[RowChange]:
    sa, sb = [_signature(r, o) for r in a], [_signature(r, o) for r in b]
    changes: list[RowChange] = []
    for tag, i1, i2, j1, j2 in difflib.SequenceMatcher(None, sa, sb, autojunk=False).get_opcodes():
        if tag == "equal":
            continue
        for x, y in _pair_rows(a[i1:i2], b[j1:j2], o):
            if x is not None and y is not None:
                cells = _cells(a[i1 + x], b[j1 + y], o)
                if cells:
                    changes.append(RowChange("changed", i1 + x + 1, j1 + y + 1, None, cells))
            elif x is not None:
                changes.append(RowChange("removed", i1 + x + 1, None, None, values=a[i1 + x]))
            else:
                changes.append(RowChange("added", None, j1 + y + 1, None, values=b[j1 + y]))
    return changes


def _key_index(rows: list[list[Cell]], key: str, header_row: int) -> int:
    header = rows[header_row - 1] if len(rows) >= header_row else []
    if key.isalpha() and len(key) <= 3 and not any(str(c.value) == key for c in header):
        return column_index_from_string(key.upper()) - 1
    for i, c in enumerate(header):
        if c.value is not None and str(c.value).strip() == key.strip():
            return i
    raise DiffError(f"key column '{key}' not found in header row {header_row} (headers: {[str(c.value) for c in header]})")


def _diff_keyed(a, b, o: Options, notes: list[str]) -> list[RowChange]:
    ka = _key_index(a, o.key, o.header_row)
    kb = _key_index(b, o.key, o.header_row)

    def index(rows, k, label):
        seen: dict[str, int] = {}
        for n in range(o.header_row, len(rows)):
            row = rows[n]
            v = _norm_value(row[k].value, o) if k < len(row) else None
            if v is None:
                continue
            key = str(v)
            if key in seen:
                notes.append(f"duplicate key {key!r} in {label} (rows {seen[key] + 1} and {n + 1}); only the first is compared")
                continue
            seen[key] = n
        return seen

    ia, ib = index(a, ka, "old"), index(b, kb, "new")
    changes = []
    for key, n in ia.items():
        if key not in ib:
            changes.append(RowChange("removed", n + 1, None, key, values=a[n]))
            continue
        cells = _cells(a[n], b[ib[key]], o)
        if cells:
            changes.append(RowChange("changed", n + 1, ib[key] + 1, key, cells))
    for key, n in ib.items():
        if key not in ia:
            changes.append(RowChange("added", None, n + 1, key, values=b[n]))
    hdr = _cells(a[o.header_row - 1] if len(a) >= o.header_row else [], b[o.header_row - 1] if len(b) >= o.header_row else [], o)
    if hdr:
        changes.insert(0, RowChange("changed", o.header_row, o.header_row, "(header)", hdr))
    return changes


def _diff_sheet(name: str, a, b, o: Options) -> SheetDiff:
    notes: list[str] = []
    try:
        rows = _diff_keyed(a, b, o, notes) if o.key else _diff_positional(a, b, o)
    except DiffError as exc:
        raise DiffError(f"sheet '{name}': {exc}") from exc
    return SheetDiff(name, "changed" if rows else "same", rows, notes)


def _diff_with_csv(old: str, new: str, o: Options) -> Diff:
    """At least one side is CSV: compare its single table with the other CSV,
    or with one sheet of the workbook (the --sheet given, else the first sheet)."""
    from .csvbook import is_csv, read_csv

    def csv_rows(path):
        return read_csv(path, o.csv_encoding, o.csv_delimiter, o.csv_decimal, o.csv_typed)

    warnings: list[str] = []
    if is_csv(old) and is_csv(new):
        return Diff(old, new, [_diff_sheet("csv", csv_rows(old), csv_rows(new), o)], warnings)
    book_path = new if is_csv(old) else old
    wf, wv = _load(book_path)
    names = [n for n in wf.sheetnames if n not in o.ignore_sheets]
    if o.sheets:
        if len(o.sheets) > 1:
            raise DiffError("a CSV file has one table; pass a single --sheet to choose the workbook sheet")
        if o.sheets[0] not in wf.sheetnames:
            raise DiffError(f"sheet(s) not found in {book_path}: {o.sheets}")
        name = o.sheets[0]
    elif names:
        name = names[0]
        if len(names) > 1:
            warnings.append(f"{book_path} has {len(names)} sheets; comparing the CSV with the first one, "
                            f"'{name}' (use --sheet to choose)")
    else:
        raise DiffError(f"{book_path}: no sheet to compare")
    book_rows = read_sheet(wf, wv, name)
    if o.compare != "values":
        # CSV holds results only; compare the workbook's results, not its formula text
        book_rows = [[Cell(c.value) for c in r] for r in book_rows]
        if any(c.value is None for r in read_sheet(wf, wv, name) for c in r if c.formula):
            warnings.append(f"{book_path}, sheet '{name}': some formulas have no cached result, so they read as "
                            "empty against the CSV (open and save the file in a spreadsheet program first)")
    a, b = (csv_rows(old), book_rows) if is_csv(old) else (book_rows, csv_rows(new))
    return Diff(old, new, [_diff_sheet(name, a, b, o)], warnings)


def diff_files(old: str, new: str, options: Options | None = None) -> Diff:
    o = options or Options()
    from .csvbook import is_csv
    if is_csv(old) or is_csv(new):
        return _diff_with_csv(old, new, o)
    wf_a, wv_a = _load(old)
    wf_b, wv_b = _load(new)
    names_a, names_b = wf_a.sheetnames, wf_b.sheetnames
    wanted = lambda n: (o.sheets is None or n in o.sheets) and n not in o.ignore_sheets  # noqa: E731
    if o.sheets:
        missing = [s for s in o.sheets if s not in names_a and s not in names_b]
        if missing:
            raise DiffError(f"sheet(s) not found in either file: {missing}")
    warnings = []
    for label, wv, wf in (("old", wv_a, wf_a), ("new", wv_b, wf_b)):
        for ws_name in wf.sheetnames:
            if wanted(ws_name) and o.compare != "formulas":
                formulas = [c for row in wf[ws_name].iter_rows() for c in row if isinstance(c.value, str) and c.value.startswith("=")]
                if formulas and all(wv[ws_name][c.coordinate].value is None for c in formulas[:50]):
                    warnings.append(f"{label} file, sheet '{ws_name}': formulas have no cached results (never calculated by Excel); formula text is compared, results are not")
    sheets: list[SheetDiff] = []
    ordered = [n for n in names_a if wanted(n)] + [n for n in names_b if wanted(n) and n not in names_a]
    for name in ordered:
        if name not in names_b:
            sheets.append(SheetDiff(name, "removed", [], [f"sheet only in {old}"]))
            continue
        if name not in names_a:
            sheets.append(SheetDiff(name, "added", [], [f"sheet only in {new}"]))
            continue
        sheets.append(_diff_sheet(name, read_sheet(wf_a, wv_a, name), read_sheet(wf_b, wv_b, name), o))
    return Diff(old, new, sheets, warnings)
