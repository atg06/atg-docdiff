"""OZ-047: column insert/delete alignment, Excel-style column reference shifting."""
import os

import pytest
from builders import sheet_data, xlsx

from docdiff.diff import diff_documents
from docdiff.formula import shift_cols, shift_rows
from docdiff.loader import load_bytes
from docdiff.render import to_json_obj, to_text

FIX = os.path.join(os.path.dirname(__file__), "fixtures", "cols")


def num(a, v):
    return f'<c r="{a}"><v>{v}</v></c>'


def st(a, text):
    return f'<c r="{a}" t="inlineStr"><is><t>{text}</t></is></c>'


def fml(a, f, v=None):
    return f'<c r="{a}"><f>{f}</f>' + (f"<v>{v}</v>" if v is not None else "") + "</c>"


def row(r, *cells):
    return f'<row r="{r}">' + "".join(cells) + "</row>"


def book(*sheets):
    return load_bytes(xlsx([(n, sheet_data(x)) for n, x in sheets]), "b.xlsx")


def load(name):
    with open(os.path.join(FIX, name), "rb") as fh:
        return load_bytes(fh.read(), name)


# ---------------------------------------------------------------- shift_cols
def test_shift_cols_insert_delete_and_ranges():
    """OZ-047: references move right on insert, ranges grow, deleted columns become #REF!."""
    assert shift_cols("C1+A1", [("insert", 2, 1)]) == "D1+A1"
    assert shift_cols("SUM(B2:D2)", [("insert", 3, 2)]) == "SUM(B2:F2)"          # insertion inside the range
    assert shift_cols("SUM(B2:D2)", [("insert", 2, 1)]) == "SUM(C2:E2)"          # at the first column
    assert shift_cols("$C$1", [("delete", 2, 1)]) == "$B$1"
    assert shift_cols("C1+B1", [("delete", 3, 1)]) == "#REF!+B1"
    assert shift_cols("SUM(B1:D1)", [("delete", 3, 1)]) == "SUM(B1:C1)"          # range shrinks
    assert shift_cols("SUM(C1:C9)", [("delete", 3, 1)]) == "SUM(#REF!)"
    assert shift_cols("SUM(B:D)", [("insert", 3, 1)]) == "SUM(B:E)"              # whole columns
    assert shift_cols("A5", [("insert", 2, 1), ("delete", 5, 1)]) == "A5"        # sequential ops


def test_shift_cols_leaves_rows_strings_and_other_sheets_alone():
    """OZ-047: only the targeted sheet's references move; literals and row-only refs are untouched."""
    f = 'IF(A1="C9",Other!C1,C1)+SUM(2:4)'
    assert shift_cols(f, [("insert", 2, 1)], sheet="Data", home="Data") == 'IF(A1="C9",Other!C1,D1)+SUM(2:4)'
    assert shift_cols("Data!C1", [("insert", 2, 1)], sheet="Data", home="Other") == "Data!D1"
    assert shift_rows("C1", [("insert", 1, 1)]) == "C2"                           # rows still work


def test_dead_reference_loses_its_sheet_name():
    """OZ-047: Excel writes a plain #REF! (not Data!#REF!) for a deleted column."""
    assert shift_cols("Data!C3+1", [("delete", 3, 1)], sheet="Data") == "#REF!+1"


# ---------------------------------------------------------------- diff
def sheet(extra_col=False, extra_row=False):
    """A=label, [B=new], then 1..5 and r*10, a SUM total column and a SUM total row; [new row 3]."""
    out = []
    b, c, t = ("C", "D", "E") if extra_col else ("B", "C", "D")
    labels = [1, 2, "new", 3, 4, 5] if extra_row else [1, 2, 3, 4, 5]
    for i, lab in enumerate(labels, 1):
        r = i
        k = 7 if lab == "new" else lab
        cells = [st(f"A{r}", f"r{lab}")]
        if extra_col:
            cells.append(num(f"B{r}", 100 * k))
        cells += [num(f"{b}{r}", k), num(f"{c}{r}", k * 10), fml(f"{t}{r}", f"SUM({b}{r}:{c}{r})", k * 11)]
        out.append(row(r, *cells))
    n = len(labels)
    out.append(row(n + 1, fml(f"{b}{n + 1}", f"SUM({b}1:{b}{n})", 15), fml(f"{t}{n + 1}", f"SUM({t}1:{t}{n})", 165)))
    return "".join(out)


def test_insert_column_reported_without_false_warning():
    """OZ-047: inserted column is one column op; shifted SUM ranges are not formula changes."""
    res = diff_documents(book(("S", sheet())), book(("S", sheet(True))))
    sd = res.sheets[0]
    assert [(o.op, o.at, o.count, o.at_letter) for o in sd.col_ops] == [("insert", 2, 1, "B")]
    assert ("+", "1 column(s) inserted at B") in sd.meta
    assert not res.warnings and not sd.row_ops
    assert {c.kind for c in sd.changes} == {"added"}
    assert res.stats["formula"] == 0 and res.stats["formula->value"] == 0
    assert "1 column(s) inserted at B" in to_text(res)
    assert to_json_obj(res)["sheets"][0]["col_ops"][0]["at_letter"] == "B"


def test_delete_column_reported():
    """OZ-047: deleted column is reported as 'deleted at'; references shrink silently."""
    res = diff_documents(book(("S", sheet(True))), book(("S", sheet())))
    sd = res.sheets[0]
    assert [(o.op, o.at, o.count) for o in sd.col_ops] == [("delete", 2, 1)]
    assert ("-", "1 column(s) deleted at B") in sd.meta
    assert not res.warnings
    assert {c.kind for c in sd.changes} == {"removed"}


def test_cross_sheet_reference_follows_column_insert():
    """OZ-047: another sheet's =Data!C1 / SUM(Data!B1:C1) is shifted, not reported as changed."""
    old = book(("Data", sheet()), ("Rep", row(1, fml("A1", "Data!C2", 20), fml("B1", "SUM(Data!B1:C1)", 11))))
    new = book(("Data", sheet(True)), ("Rep", row(1, fml("A1", "Data!D2", 20), fml("B1", "SUM(Data!C1:D1)", 11))))
    res = diff_documents(old, new)
    rep = [s for s in res.sheets if s.name == "Rep"][0]
    assert rep.changes == [] and not res.warnings


def test_real_change_next_to_insert_still_reported():
    """OZ-047: a genuine edit in an aligned column is still a change."""
    new = sheet(True).replace(num("D2", 20), num("D2", 21))
    res = diff_documents(book(("S", sheet())), book(("S", new)))
    sd = res.sheets[0]
    assert sd.col_ops and any(c.ref == "D2" and c.kind == "value" for c in sd.changes)


def test_deleted_column_referenced_gives_ref_warning():
    """OZ-047: a formula that pointed at the deleted column really is broken: #REF! warning stays."""
    old = book(("S", row(1, num("A1", 1), num("B1", 2), num("C1", 3), fml("D1", "B1+C1", 5))))
    new = book(("S", row(1, num("A1", 1), num("B1", 3), fml("C1", "#REF!+B1", "#REF!"))))
    res = diff_documents(old, new)
    assert any(w.code == "broken-reference" for w in res.warnings)
    assert res.sheets[0].col_ops[0].op == "delete"


def test_hidden_column_moves_with_insert():
    """OZ-047/OZ-043: a hidden column that merely shifts right is not reported as unhidden/hidden."""
    def with_cols(inner, cols):
        return inner.replace("<sheetData>", f"<cols>{cols}</cols><sheetData>")
    a = xlsx([("S", with_cols(sheet_data(sheet()), '<col min="3" max="3" hidden="1"/>'))])
    b = xlsx([("S", with_cols(sheet_data(sheet(True)), '<col min="4" max="4" hidden="1"/>'))])
    res = diff_documents(load_bytes(a, "a.xlsx"), load_bytes(b, "b.xlsx"))
    assert not any("hidden" in t or "unhidden" in t for _op, t in res.sheets[0].meta)


def test_rows_and_columns_together():
    """OZ-047: a row and a column inserted in the same comparison are both aligned (rows first, then columns)."""
    res = diff_documents(book(("S", sheet())), book(("S", sheet(True, True))))
    sd = res.sheets[0]
    assert sd.row_ops and sd.col_ops
    assert not res.warnings and res.stats["formula"] == 0 and res.stats["formula->value"] == 0


@pytest.mark.parametrize("old,new,kind", [
    ("budget.xlsx", "budget_inscol.xlsx", "insert"),
    ("budget.xlsx", "budget_delcol.xlsx", "delete"),
])
def test_acceptance_files(old, new, kind):
    """OZ-047: LibreOffice-made fixtures (fake data), SUM + cross-sheet formulas: no warnings, one column op."""
    res = diff_documents(load(old), load(new))
    assert not res.warnings
    ops = [op for _s, op in res.col_ops]
    assert [(o.op, o.count) for o in ops] == [(kind, 1)]
    assert res.stats["formula"] == 0 and res.stats["formula->value"] == 0
    summary = [s for s in res.sheets if s.name == "Summary"][0]
    assert summary.changes == []


def test_acceptance_rows_and_columns():
    """OZ-047: LibreOffice fixture with a row AND a column inserted: both reported, no warnings, no formula noise."""
    res = diff_documents(load("budget.xlsx"), load("budget_both.xlsx"))
    sd = [s for s in res.sheets if s.name == "Budget"][0]
    assert sd.row_ops and sd.col_ops
    assert not res.warnings
    assert res.stats["formula"] == 0 and res.stats["formula->value"] == 0


def test_acceptance_deleted_referenced_column():
    """OZ-047: LibreOffice fixture where a referenced column is deleted: real #REF! warnings, no spurious formula diff."""
    res = diff_documents(load("ref.xlsx"), load("ref_del.xlsx"))
    assert {w.code for w in res.warnings} == {"new-error", "broken-reference"}
    assert res.stats["formula"] == 0
