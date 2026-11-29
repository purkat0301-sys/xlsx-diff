import datetime as dt

import pytest

from xlsx_diff.core import Cell, DiffError, Options, diff_files, relativize, values_equal


def sheet(diff, name="S"):
    return next(s for s in diff.sheets if s.name == name)


def test_identical_workbooks(book):
    rows = [["a", 1], ["b", 2]]
    d = diff_files(book({"S": rows}), book({"S": rows}))
    assert d.identical and sheet(d).status == "same"


def test_changed_cell_is_reported_with_column_and_rows(book):
    d = diff_files(book({"S": [["a", 1], ["b", 2]]}), book({"S": [["a", 1], ["b", 3]]}))
    (r,) = sheet(d).rows
    assert (r.kind, r.old_row, r.new_row) == ("changed", 2, 2)
    assert [(c.column, c.old.value, c.new.value, c.kind) for c in r.cells] == [("B", 2, 3, "value")]


def test_inserted_row_is_one_change_not_a_cascade(book):
    old = [["h1", "h2"], ["a", 1], ["b", 2], ["c", 3], ["d", 4]]
    new = [["h1", "h2"], ["a", 1], ["NEW", 9], ["b", 2], ["c", 3], ["d", 4]]
    (r,) = sheet(diff_files(book({"S": old}), book({"S": new}))).rows
    assert r.kind == "added" and r.new_row == 3 and [c.value for c in r.values] == ["NEW", 9]


def test_deleted_row(book):
    (r,) = sheet(diff_files(book({"S": [[1], [2], [3]]}), book({"S": [[1], [3]]}))).rows
    assert r.kind == "removed" and r.old_row == 2


def test_modified_row_next_to_insert_is_paired_by_similarity(book):
    old = [["INV-1", "Acme", 100], ["INV-2", "Birch", 200]]
    new = [["INV-1", "Acme", 100], ["INV-9", "Zed", 5], ["INV-2", "Birch", 250]]
    kinds = sorted(r.kind for r in sheet(diff_files(book({"S": old}), book({"S": new}))).rows)
    assert kinds == ["added", "changed"]


def test_key_mode_ignores_reordering(book):
    old = [["id", "v"], ["a", 1], ["b", 2], ["c", 3]]
    new = [["id", "v"], ["c", 3], ["a", 1], ["b", 2]]
    assert diff_files(book({"S": old}), book({"S": new}), Options(key="id")).identical
    assert not diff_files(book({"S": old}), book({"S": new})).identical


def test_key_mode_added_removed_changed(book):
    old = [["id", "v"], ["a", 1], ["b", 2]]
    new = [["id", "v"], ["b", 20], ["c", 3]]
    rows = {r.key: r for r in sheet(diff_files(book({"S": old}), book({"S": new}), Options(key="id"))).rows}
    assert rows["a"].kind == "removed" and rows["c"].kind == "added"
    assert rows["b"].kind == "changed" and rows["b"].cells[0].new.value == 20


def test_key_by_column_letter_and_header_row(book):
    old = [["report"], ["id", "v"], ["a", 1]]
    new = [["report"], ["id", "v"], ["a", 2]]
    d = diff_files(book({"S": old}), book({"S": new}), Options(key="A", header_row=2))
    assert sheet(d).rows[0].key == "a"


def test_unknown_key_is_an_error(book):
    with pytest.raises(DiffError, match="key column 'nope' not found"):
        diff_files(book({"S": [["id"], ["a"]]}), book({"S": [["id"], ["a"]]}), Options(key="nope"))


def test_duplicate_keys_are_noted(book):
    rows = [["id", "v"], ["a", 1], ["a", 2]]
    d = diff_files(book({"S": rows}), book({"S": rows}), Options(key="id"))
    assert any("duplicate key 'a'" in n for n in sheet(d).notes)


def test_sheet_added_and_removed(book):
    d = diff_files(book({"S": [[1]], "Old": [[1]]}), book({"S": [[1]], "New": [[1]]}))
    assert {s.name: s.status for s in d.sheets} == {"S": "same", "Old": "removed", "New": "added"}
    assert not d.identical


def test_sheet_filters(book):
    a = book({"S": [[1]], "T": [[1]]})
    b = book({"S": [[1]], "T": [[2]]})
    assert diff_files(a, b, Options(sheets=["S"])).identical
    assert diff_files(a, b, Options(ignore_sheets=["T"])).identical
    with pytest.raises(DiffError, match="not found in either"):
        diff_files(a, b, Options(sheets=["Nope"]))


def test_tolerance_ignore_case_strip():
    assert values_equal(1.0, 1.0000001, Options(tolerance=1e-3))
    assert not values_equal(1.0, 1.1, Options(tolerance=1e-3))
    assert values_equal("Abc", "abc", Options(ignore_case=True))
    assert values_equal("a  b ", "a b", Options(strip=True))
    assert values_equal(None, "", Options()) and values_equal(2, 2.0, Options())
    assert not values_equal("1", 1, Options())


def test_tolerance_option_end_to_end(book):
    a, b = book({"S": [[1.0000001]]}), book({"S": [[1.0]]})
    assert not diff_files(a, b).identical
    assert diff_files(a, b, Options(tolerance=1e-4)).identical


def test_dates_compare_by_value(book):
    a = book({"S": [[dt.datetime(2026, 1, 1)]]})
    b = book({"S": [[dt.datetime(2026, 1, 2)]]})
    assert not diff_files(a, b).identical
    assert diff_files(a, a).identical


def test_relativize_makes_row_shift_irrelevant():
    assert relativize("=C3*0.1", 3, 4) == relativize("=C4*0.1", 4, 4)
    assert relativize("=C3*0.1", 3, 4) != relativize("=C4*0.1", 3, 4)
    assert relativize("=$A$1+B2", 5, 5) != relativize("=$A$2+B2", 5, 5)
    assert relativize('=IF(A1="A1",LOG10(B2),0)', 1, 3) == '=IF(R[0]C[-2]="A1",LOG10(R[1]C[-1]),0)'
    assert relativize("=SUM(Sheet2!A1:B3)", 1, 1).startswith("=SUM(Sheet2!R[0]C[0]:R[2]C[1])")


def test_formula_text_change(book):
    a = book({"S": [[1, "=A1*2"]]})
    b = book({"S": [[1, "=A1*3"]]})
    (r,) = sheet(diff_files(a, b)).rows
    assert r.cells[0].kind == "formula" and r.cells[0].column == "B"


def test_recalculated_result_with_same_formula(book):
    a = book({"S": [[1, "=A1*2"]]}, cached={(1, "B1"): 2})
    b = book({"S": [[5, "=A1*2"]]}, cached={(1, "B1"): 10})
    (r,) = sheet(diff_files(a, b)).rows
    kinds = {c.column: c.kind for c in r.cells}
    assert kinds == {"A": "value", "B": "recalculated"}


def test_values_only_and_formulas_only_modes(book):
    a = book({"S": [[1, "=A1*2"]]}, cached={(1, "B1"): 2})
    b = book({"S": [[1, "=A1+A1"]]}, cached={(1, "B1"): 2})
    assert diff_files(a, b, Options(compare="values")).identical
    assert not diff_files(a, b, Options(compare="formulas")).identical
    assert not diff_files(a, b).identical
    c = book({"S": [[7, "=A1*2"]]}, cached={(1, "B1"): 14})
    assert not diff_files(a, c, Options(compare="values")).identical
    only_b = diff_files(a, c, Options(compare="formulas"))
    assert [x.column for r in sheet(only_b).rows for x in r.cells] == ["A"]


def test_insert_row_with_relative_formulas_is_not_a_cascade(book):
    old = [[1, "=A1*2"], [2, "=A2*2"], [3, "=A3*2"]]
    new = [[1, "=A1*2"], [9, "=A2*2"], [2, "=A3*2"], [3, "=A4*2"]]
    rows = sheet(diff_files(book({"S": old}), book({"S": new}))).rows
    assert [r.kind for r in rows] == ["added"]


def test_uncalculated_formulas_are_flagged(book):
    d = diff_files(book({"S": [[1, "=A1*2"]]}), book({"S": [[1, "=A1*2"]]}))
    assert any("no cached results" in w for w in d.warnings)
    d2 = diff_files(book({"S": [[1, "=A1*2"]]}, cached={(1, "B1"): 2}), book({"S": [[1, "=A1*2"]]}, cached={(1, "B1"): 2}))
    assert not d2.warnings


def test_missing_and_corrupt_files(tmp_path, book):
    good = book({"S": [[1]]})
    with pytest.raises(DiffError, match="file not found"):
        diff_files(str(tmp_path / "nope.xlsx"), good)
    bad = tmp_path / "bad.xlsx"
    bad.write_text("not a workbook")
    with pytest.raises(DiffError, match="cannot read"):
        diff_files(good, str(bad))


def test_trailing_empty_cells_and_rows_do_not_matter(book):
    a = book({"S": [[1, None, None], [None, None, None]]})
    b = book({"S": [[1]]})
    assert diff_files(a, b).identical


def test_cell_equality_helpers():
    assert Cell(1) == Cell(1) and Cell() != Cell(0)
