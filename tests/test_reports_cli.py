import json
from html.parser import HTMLParser
from pathlib import Path

from xlsx_diff import reports
from xlsx_diff.cli import main
from xlsx_diff.core import Options, diff_files

EXAMPLES = Path(__file__).resolve().parents[1] / "examples"
OLD, NEW = str(EXAMPLES / "invoices_old.xlsx"), str(EXAMPLES / "invoices_new.xlsx")


def sample(book):
    a = book({"S": [["id", "note"], ["a", "x|y"], ["b", 2], ["c", 3]]})
    b = book({"S": [["id", "note"], ["a", "<script>alert(1)</script>"], ["b", 2], ["d", 4]]})
    return diff_files(a, b)


def test_text_report(book):
    text = reports.to_text(sample(book))
    assert "Sheet \"S\": 2 changed" not in text  # one changed row, one added, one removed
    assert "~ row 2" in text and "B  [value]" in text and "Summary:" in text


def test_text_report_identical(book):
    d = diff_files(book({"S": [[1]]}), book({"S": [[1]]}))
    assert "identical" in reports.to_text(d)


def test_text_limit(book):
    a = book({"S": [[i] for i in range(50)]})
    b = book({"S": [[i + 1000] for i in range(50)]})
    text = reports.to_text(diff_files(a, b), limit=5)
    assert "more row change(s); raise --limit" in text


def test_markdown_escapes_pipes(book):
    md = reports.to_markdown(sample(book))
    assert "x\\|y" in md and md.startswith("## xlsx-diff")


def test_json_report_is_valid_and_complete(book):
    data = json.loads(reports.to_json(sample(book)))
    assert data["identical"] is False
    assert data["totals"]["rows_changed"] == 1 and data["totals"]["rows_added"] == 1 and data["totals"]["rows_removed"] == 1
    assert data["sheets"][0]["rows"][0]["cells"][0]["column"] == "B"


class Tags(HTMLParser):
    def __init__(self):
        super().__init__()
        self.tags = []

    def handle_starttag(self, tag, attrs):
        self.tags.append(tag)


def test_html_escapes_cell_content(book):
    html = reports.to_html(sample(book))
    assert "<script>alert(1)</script>" not in html and "&lt;script&gt;" in html
    p = Tags()
    p.feed(html)
    assert "script" not in p.tags and "table" in p.tags


def test_examples_regression_positional():
    d = diff_files(OLD, NEW)
    s = next(x for x in d.sheets if x.name == "Invoices")
    assert s.counts() == {"added": 1, "removed": 1, "changed": 3}
    assert {x.name: x.status for x in d.sheets} == {"Invoices": "changed", "Scratch": "removed", "Notes": "added"}
    assert not d.warnings  # LibreOffice stored cached results


def test_examples_regression_keyed():
    d = diff_files(OLD, NEW, Options(key="Invoice"))
    s = next(x for x in d.sheets if x.name == "Invoices")
    assert {r.key: r.kind for r in s.rows} == {"INV-001": "changed", "INV-002": "changed", "INV-004": "removed", "Total": "changed", "INV-002A": "added"}
    recalculated = [c for r in s.rows for c in r.cells if c.kind == "recalculated"]
    assert len(recalculated) == 3


def test_cli_exit_codes(tmp_path, capsys, book):
    assert main([OLD, OLD]) == 0
    assert main([OLD, NEW]) == 1
    assert main([OLD, str(tmp_path / "missing.xlsx")]) == 2
    assert "error:" in capsys.readouterr().err


def test_cli_output_formats_by_extension(tmp_path, capsys):
    for name, marker in (("r.md", "## xlsx-diff"), ("r.json", '"identical"'), ("r.html", "<!doctype html>"), ("r.txt", "--- ")):
        assert main([OLD, NEW, "-o", str(tmp_path / name)]) == 1
        assert marker in (tmp_path / name).read_text()
    assert "differences found" in capsys.readouterr().out


def test_cli_options_flow_through(capsys):
    assert main([OLD, NEW, "--key", "Invoice", "--sheet", "Invoices"]) == 1
    out = capsys.readouterr().out
    assert "key INV-004" in out and "Scratch" not in out
    assert main([OLD, NEW, "--sheet", "Invoices", "--values-only", "--format", "json"]) == 1


def test_cli_bad_key_is_an_error(capsys):
    assert main([OLD, NEW, "--key", "Nope"]) == 2
    assert "not found" in capsys.readouterr().err
