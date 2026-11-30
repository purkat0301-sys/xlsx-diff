import datetime as dt
import shutil
import subprocess
from pathlib import Path

import pytest

from xlsx_diff.cli import main
from xlsx_diff.core import DiffError, Options, diff_files
from xlsx_diff.csvbook import parse_value, read_csv, sniff_delimiter

EXAMPLES = Path(__file__).resolve().parents[1] / "examples"


def write(tmp_path, name, text, encoding="utf-8"):
    p = tmp_path / name
    p.write_bytes(text.encode(encoding))
    return str(p)


@pytest.mark.parametrize("text, value", [
    ("12", 12), ("-3", -3), ("1.5", 1.5), (".5", 0.5), ("1e3", 1000.0), ("TRUE", True), ("false", False),
    ("007", "007"), ("2026-11-30", dt.datetime(2026, 11, 30)), ("2026-11-30 08:15:00", dt.datetime(2026, 11, 30, 8, 15)),
    ("2026-02-30", "2026-02-30"), ("", None), ("  ", None), ("INV-001", "INV-001"), ("1,5", "1,5"),
])
def test_parse_value(text, value):
    assert parse_value(text) == value


def test_parse_value_decimal_comma():
    assert parse_value("1,5", decimal=",") == 1.5
    assert parse_value("1.5", decimal=",") == "1.5"


def test_sniff_delimiter():
    assert sniff_delimiter("a;b;c\n1;2;3\n", "x.csv") == ";"
    assert sniff_delimiter("a\tb\n1\t2\n", "x.csv") == "\t"
    assert sniff_delimiter("anything", "x.tsv") == "\t"
    assert sniff_delimiter("single\n", "x.csv") == ","


def test_bom_and_trailing_blanks_are_ignored(tmp_path):
    p = write(tmp_path, "a.csv", "\ufeffa,b,\n1,2,\n\n")
    rows = read_csv(p)
    assert [[c.value for c in r] for r in rows] == [["a", "b"], [1, 2]]


def test_workbook_vs_its_libreoffice_csv_export_is_identical():
    """examples/invoices_new_libreoffice.csv was exported from invoices_new.xlsx by LibreOffice."""
    d = diff_files(str(EXAMPLES / "invoices_new.xlsx"), str(EXAMPLES / "invoices_new_libreoffice.csv"))
    assert d.identical, d
    assert any("2 sheets" in w for w in d.warnings)


def test_csv_against_older_workbook_with_key():
    d = diff_files(str(EXAMPLES / "invoices_old.xlsx"), str(EXAMPLES / "invoices_new_libreoffice.csv"),
                   Options(key="Invoice"))
    (s,) = d.sheets
    assert s.name == "Invoices" and s.counts() == {"added": 1, "removed": 1, "changed": 3}


def test_csv_vs_csv_with_semicolons_and_decimal_comma(tmp_path):
    a = write(tmp_path, "a.csv", "id;amount\nx;1,50\ny;2,00\n")
    b = write(tmp_path, "b.csv", "id,amount\nx,1.5\ny,2.25\n")
    d = diff_files(a, b, Options(csv_decimal=","))
    # b uses points, so with --csv-decimal , its numbers stay text: everything but the header differs
    assert not d.identical
    d2 = diff_files(a, write(tmp_path, "c.csv", "id;amount\nx;1,5\ny;2,25\n"), Options(csv_decimal=","))
    (s,) = d2.sheets
    (r,) = s.rows
    assert r.kind == "changed" and [(c.column, c.old.value, c.new.value) for c in r.cells] == [("B", 2.0, 2.25)]


def test_csv_text_mode_keeps_raw_strings(tmp_path):
    a = write(tmp_path, "a.csv", "n\n1.0\n")
    b = write(tmp_path, "b.csv", "n\n1\n")
    assert diff_files(a, b).identical
    assert not diff_files(a, b, Options(csv_typed=False)).identical


def test_choose_sheet_and_errors(tmp_path, book):
    x = book({"First": [["a"], [1]], "Second": [["a"], [2]]})
    c = write(tmp_path, "c.csv", "a\n2\n")
    assert not diff_files(x, c).identical
    assert diff_files(x, c, Options(sheets=["Second"])).identical
    with pytest.raises(DiffError, match="single --sheet"):
        diff_files(x, c, Options(sheets=["First", "Second"]))
    with pytest.raises(DiffError, match="not found"):
        diff_files(x, c, Options(sheets=["Nope"]))
    with pytest.raises(DiffError, match="file not found"):
        diff_files(x, str(tmp_path / "missing.csv"))
    bad = tmp_path / "bad.csv"
    bad.write_bytes("Kunde\nM\xfcller\n".encode("cp1252"))
    with pytest.raises(DiffError, match="--csv-encoding"):
        diff_files(x, str(bad))
    with pytest.raises(DiffError, match="cannot decode"):
        diff_files(x, str(bad), Options(csv_encoding="no-such-codec"))
    ok = write(tmp_path, "ok.csv", "Kunde\nMüller\n")  # valid UTF-8 is still read as UTF-8
    assert diff_files(ok, str(bad), Options(csv_encoding="cp1252")).identical


def test_formula_results_are_compared_against_csv(tmp_path, book):
    x = book({"S": [["a", "b"], [2, "=A2*2"]]}, cached={(1, "B2"): 4})
    assert diff_files(x, write(tmp_path, "r.csv", "a,b\n2,4\n")).identical
    assert not diff_files(x, write(tmp_path, "r2.csv", "a,b\n2,5\n")).identical
    y = book({"S": [["a", "b"], [2, "=A2*2"]]})  # no cached result
    assert any("no cached result" in w for w in diff_files(y, write(tmp_path, "r3.csv", "a,b\n2,4\n")).warnings)


def test_cli_csv_options(tmp_path, capsys):
    a = write(tmp_path, "a.tsv", "id\tv\nx\t1\n")
    b = write(tmp_path, "b.csv", "id|v\nx|2\n")
    c = write(tmp_path, "c.csv", "id\tv\nx\t1\n")
    assert main([a, c, "--csv-delimiter", "tab"]) == 0
    assert main([a, b]) == 1
    assert "B  [value]  1  ->  2" in capsys.readouterr().out
    assert main([str(EXAMPLES / "invoices_new.xlsx"), str(EXAMPLES / "invoices_new_libreoffice.csv")]) == 0


@pytest.mark.skipif(shutil.which("soffice") is None, reason="LibreOffice not installed")
def test_fresh_libreoffice_export_matches(tmp_path):
    subprocess.run(["soffice", "--headless", f"-env:UserInstallation=file://{tmp_path}/lo", "--convert-to", "csv",
                    "--outdir", str(tmp_path), str(EXAMPLES / "invoices_old.xlsx")],
                   check=True, capture_output=True, timeout=120)
    assert diff_files(str(EXAMPLES / "invoices_old.xlsx"), str(tmp_path / "invoices_old.csv")).identical
