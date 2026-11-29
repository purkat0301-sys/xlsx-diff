#!/usr/bin/env python3
"""Build the fictional example workbooks in examples/.

Needs openpyxl, and LibreOffice (`soffice`) so the formulas get cached results,
as they would in a file saved by Excel.
"""

import shutil
import subprocess
import tempfile
from pathlib import Path

from openpyxl import Workbook

OUT = Path(__file__).resolve().parents[1] / "examples"
HEAD = ["Invoice", "Customer", "Amount", "Tax", "Status"]


def build(path, rows, extra_sheet=None, tax_rate=0.1):
    wb = Workbook()
    ws = wb.active
    ws.title = "Invoices"
    ws.append(HEAD)
    for i, (inv, cust, amount, status) in enumerate(rows, start=2):
        ws.append([inv, cust, amount, f"=C{i}*{tax_rate}", status])
    n = len(rows) + 2
    ws.append(["Total", None, f"=SUM(C2:C{n - 1})", f"=SUM(D2:D{n - 1})", None])
    if extra_sheet:
        s = wb.create_sheet(extra_sheet)
        s.append(["Note"])
        s.append(["reviewed by finance" if extra_sheet == "Notes" else "scratch"])
    wb.save(path)


def recalc(path):
    with tempfile.TemporaryDirectory() as tmp:
        subprocess.run(["soffice", "--headless", "--convert-to", "xlsx", "--outdir", tmp, str(path)],
                       check=True, capture_output=True, timeout=180)
        shutil.copy(Path(tmp) / path.name, path)


old = [("INV-001", "Acme Trading", 1200, "Open"), ("INV-002", "Birch Studio", 450, "Open"),
       ("INV-003", "Cedar GmbH", 800, "Paid"), ("INV-004", "Delta Foods", 300, "Open")]
new = [("INV-001", "Acme Trading", 1200, "Paid"), ("INV-002", "Birch Studio", 475, "Open"),
       ("INV-002A", "Birch Studio", 60, "Open"), ("INV-003", "Cedar GmbH", 800, "Paid")]

OUT.mkdir(exist_ok=True)
build(OUT / "invoices_old.xlsx", old, extra_sheet="Scratch")
build(OUT / "invoices_new.xlsx", new, extra_sheet="Notes", tax_rate=0.1)
for f in ("invoices_old.xlsx", "invoices_new.xlsx"):
    recalc(OUT / f)
print("examples written to", OUT)
