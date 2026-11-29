import re
import shutil
import zipfile
from pathlib import Path

import pytest
from openpyxl import Workbook


def make_book(path, sheets, cached=None):
    """sheets: {name: [[cell, ...], ...]}; cached: {(sheet_index, 'B2'): value} cached formula results."""
    wb = Workbook()
    wb.remove(wb.active)
    for name, rows in sheets.items():
        ws = wb.create_sheet(name)
        for r in rows:
            ws.append(r)
    wb.save(path)
    if cached:
        patch_cached(path, cached)
    return str(path)


def patch_cached(path, cached):
    """Give formula cells a cached result, the way Excel stores them (openpyxl leaves them empty)."""
    tmp = Path(str(path) + ".tmp")
    with zipfile.ZipFile(path) as zin, zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            m = re.match(r"xl/worksheets/sheet(\d+)\.xml", item.filename)
            if m:
                xml = data.decode("utf-8")
                for (idx, ref), value in cached.items():
                    if int(m.group(1)) == idx:
                        xml = re.sub(rf'(<c r="{ref}"[^>]*>)(<f>[^<]*</f>)<v\s*/>', rf"\g<1>\g<2><v>{value}</v>", xml)
                data = xml.encode("utf-8")
            zout.writestr(item, data)
    shutil.move(tmp, path)


@pytest.fixture()
def book(tmp_path):
    counter = [0]

    def _book(sheets, cached=None):
        counter[0] += 1
        return make_book(tmp_path / f"b{counter[0]}.xlsx", sheets, cached)

    return _book
