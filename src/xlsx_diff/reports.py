"""Text, Markdown, JSON and HTML reports."""

from __future__ import annotations

import datetime as dt
import json
from html import escape

from .core import Cell, CellChange, Diff, RowChange, SheetDiff

KIND_TEXT = {"value": "value", "formula": "formula", "recalculated": "recalculated"}


def show(c: Cell) -> str:
    if c.formula:
        v = "" if c.value is None else f" -> {fmt(c.value)}"
        return f"{c.formula}{v}"
    return "(empty)" if c.value is None else fmt(c.value)


def fmt(v) -> str:
    if isinstance(v, bool):
        return "TRUE" if v else "FALSE"
    if isinstance(v, float) and v == int(v) and abs(v) < 1e15:
        return str(int(v))
    if isinstance(v, (dt.datetime, dt.date)):
        return v.isoformat(sep=" ") if isinstance(v, dt.datetime) else v.isoformat()
    return str(v)


def _row_values(values: list[Cell]) -> str:
    return " | ".join(show(c) for c in values) or "(empty row)"


def totals(d: Diff) -> dict[str, int]:
    t = {"sheets_changed": 0, "sheets_added": 0, "sheets_removed": 0, "rows_changed": 0, "rows_added": 0, "rows_removed": 0, "cells_changed": 0}
    for s in d.sheets:
        if s.status == "changed":
            t["sheets_changed"] += 1
        elif s.status in ("added", "removed"):
            t["sheets_" + s.status] += 1
        for r in s.rows:
            t["rows_" + r.kind] += 1
            t["cells_changed"] += len(r.cells)
    return t


def _loc(r: RowChange) -> str:
    if r.key is not None:
        return f"key {r.key}"
    if r.kind == "changed":
        return f"row {r.old_row}" + (f" -> {r.new_row}" if r.new_row != r.old_row else "")
    return f"row {r.old_row or r.new_row}"


def to_text(d: Diff, limit: int = 200) -> str:
    out = [f"--- {d.old}", f"+++ {d.new}"]
    for w in d.warnings:
        out.append(f"note: {w}")
    for s in d.sheets:
        if s.status == "same":
            out.append(f'Sheet "{s.name}": no differences')
            continue
        if s.status in ("added", "removed"):
            out.append(f'Sheet "{s.name}": {s.status}')
            continue
        c = s.counts()
        out.append(f'Sheet "{s.name}": {c["changed"]} changed, {c["added"]} added, {c["removed"]} removed rows')
        for n in s.notes:
            out.append(f"  note: {n}")
        for i, r in enumerate(s.rows):
            if i >= limit:
                out.append(f"  ... {len(s.rows) - limit} more row change(s); raise --limit to see them")
                break
            if r.kind == "changed":
                out.append(f"  ~ {_loc(r)}")
                for ch in r.cells:
                    out.append(f"      {ch.column}  [{KIND_TEXT[ch.kind]}]  {show(ch.old)}  ->  {show(ch.new)}")
            else:
                out.append(f"  {'+' if r.kind == 'added' else '-'} {_loc(r)}: {_row_values(r.values)}")
    t = totals(d)
    if d.identical:
        out.append("Workbooks are identical (for the compared content).")
    else:
        out.append(f"Summary: {t['rows_changed']} rows changed ({t['cells_changed']} cells), {t['rows_added']} added, "
                   f"{t['rows_removed']} removed; sheets: {t['sheets_added']} added, {t['sheets_removed']} removed.")
    return "\n".join(out) + "\n"


def _md(text: str) -> str:
    return str(text).replace("|", "\\|").replace("\n", " ")


def to_markdown(d: Diff, limit: int = 200) -> str:
    out = [f"## xlsx-diff: `{d.old}` vs `{d.new}`", ""]
    for w in d.warnings:
        out.append(f"> Note: {w}")
    if d.warnings:
        out.append("")
    for s in d.sheets:
        out.append(f"### {_md(s.name)}")
        if s.status in ("same", "added", "removed"):
            out += [{"same": "No differences.", "added": "Sheet added.", "removed": "Sheet removed."}[s.status], ""]
            continue
        out += ["| Where | Cell | Kind | Old | New |", "|---|---|---|---|---|"]
        for i, r in enumerate(s.rows):
            if i >= limit:
                out.append(f"| ... | | | {len(s.rows) - limit} more | |")
                break
            if r.kind == "changed":
                for ch in r.cells:
                    out.append(f"| {_md(_loc(r))} | {ch.column} | {ch.kind} | {_md(show(ch.old))} | {_md(show(ch.new))} |")
            elif r.kind == "added":
                out.append(f"| {_md(_loc(r))} | | row added | | {_md(_row_values(r.values))} |")
            else:
                out.append(f"| {_md(_loc(r))} | | row removed | {_md(_row_values(r.values))} | |")
        out.append("")
    t = totals(d)
    out.append(f"**{t['rows_changed']}** rows changed, **{t['rows_added']}** added, **{t['rows_removed']}** removed.")
    return "\n".join(out) + "\n"


def _cell_json(c: Cell):
    return {"value": fmt(c.value) if c.value is not None else None, "formula": c.formula}


def to_json(d: Diff) -> str:
    def row(r: RowChange):
        return {"kind": r.kind, "old_row": r.old_row, "new_row": r.new_row, "key": r.key,
                "cells": [{"column": c.column, "kind": c.kind, "old": _cell_json(c.old), "new": _cell_json(c.new)} for c in r.cells],
                "values": [_cell_json(c) for c in r.values]}
    data = {"old": d.old, "new": d.new, "identical": d.identical, "totals": totals(d), "warnings": d.warnings,
            "sheets": [{"name": s.name, "status": s.status, "notes": s.notes, "rows": [row(r) for r in s.rows]} for s in d.sheets]}
    return json.dumps(data, indent=2, ensure_ascii=False) + "\n"


CSS = """body{font:14px/1.45 -apple-system,Segoe UI,Helvetica,Arial,sans-serif;margin:24px;color:#1f2328}
h1{font-size:20px}h2{font-size:16px;margin-top:28px}table{border-collapse:collapse;margin:8px 0;min-width:520px}
td,th{border:1px solid #d0d7de;padding:4px 10px;text-align:left;vertical-align:top}th{background:#f6f8fa}
.add{background:#dafbe1}.del{background:#ffebe9}.chg{background:#fff8c5}.muted{color:#656d76}code{font-family:ui-monospace,Menlo,monospace}
.pill{display:inline-block;padding:1px 8px;border-radius:10px;font-size:12px;background:#eaeef2;margin-right:6px}"""


def to_html(d: Diff, limit: int = 500) -> str:
    t = totals(d)
    h = [f"<!doctype html><html><head><meta charset='utf-8'><title>xlsx-diff</title><style>{CSS}</style></head><body>",
         f"<h1>xlsx-diff</h1><p><code>{escape(d.old)}</code> &rarr; <code>{escape(d.new)}</code></p>",
         f"<p><span class='pill'>rows changed: {t['rows_changed']}</span><span class='pill'>cells: {t['cells_changed']}</span>"
         f"<span class='pill'>rows added: {t['rows_added']}</span><span class='pill'>rows removed: {t['rows_removed']}</span></p>"]
    for w in d.warnings:
        h.append(f"<p class='muted'>Note: {escape(w)}</p>")
    for s in d.sheets:
        h.append(f"<h2>{escape(s.name)} <span class='muted'>({s.status})</span></h2>")
        for n in s.notes:
            h.append(f"<p class='muted'>{escape(n)}</p>")
        if not s.rows:
            continue
        h.append("<table><tr><th>Where</th><th>Cell</th><th>Kind</th><th>Old</th><th>New</th></tr>")
        for i, r in enumerate(s.rows):
            if i >= limit:
                h.append(f"<tr><td colspan='5'>... {len(s.rows) - limit} more</td></tr>")
                break
            if r.kind == "changed":
                for ch in r.cells:
                    h.append(f"<tr class='chg'><td>{escape(_loc(r))}</td><td>{ch.column}</td><td>{ch.kind}</td>"
                             f"<td>{escape(show(ch.old))}</td><td>{escape(show(ch.new))}</td></tr>")
            elif r.kind == "added":
                h.append(f"<tr class='add'><td>{escape(_loc(r))}</td><td></td><td>row added</td><td></td><td>{escape(_row_values(r.values))}</td></tr>")
            else:
                h.append(f"<tr class='del'><td>{escape(_loc(r))}</td><td></td><td>row removed</td><td>{escape(_row_values(r.values))}</td><td></td></tr>")
        h.append("</table>")
    h.append("</body></html>")
    return "\n".join(h) + "\n"
