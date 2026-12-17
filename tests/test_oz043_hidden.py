"""OZ-043: hidden row / column detection."""
import io

import pytest
from builders import sheet_data, xlsx

from docdiff.diff import diff_documents
from docdiff.loader import load_bytes


def _book(rows, cols=""):
    return load_bytes(xlsx([("S", cols + sheet_data(rows))]), "b.xlsx")


def _rows(hidden=()):
    return "".join(
        f'<row r="{r}"' + (' hidden="1"' if r in hidden else "") + f'><c r="A{r}"><v>{r}</v></c></row>' for r in range(1, 8)
    )


def test_reader_collects_hidden_rows_and_cols():
    """OZ-043: xlsx.py reads row hidden="1" and <col hidden min max>."""
    wb = _book(_rows({5}), '<cols><col min="3" max="4" width="9" hidden="1"/><col min="6" max="6" width="9"/></cols>').workbook
    sh = wb.sheets[0]
    assert sh.hidden_rows == {5}
    assert sh.hidden_cols == {3, 4}


def test_newly_hidden_row_and_column_warn():
    """OZ-043: visibility change -> meta lines and a hidden-rows warning."""
    a = _book(_rows())
    b = _book(_rows({5}), '<cols><col min="3" max="3" width="9" hidden="1"/></cols>')
    res = diff_documents(a, b)
    sd = res.sheets[0]
    assert ("~", "rows hidden: 5") in sd.meta
    assert ("~", "columns hidden: C") in sd.meta
    w = [w for w in res.warnings if w.code == "hidden-rows"]
    assert w and "S!row 5" in w[0].where and "S!column C" in w[0].where
    assert sd.changed and not res.identical


def test_unhidden_is_meta_only():
    """OZ-043: showing a hidden row again is reported but is not a warning."""
    res = diff_documents(_book(_rows({2, 3})), _book(_rows()))
    assert ("~", "rows unhidden: 2-3") in res.sheets[0].meta
    assert not [w for w in res.warnings if w.code == "hidden-rows"]


def test_same_visibility_is_identical():
    """OZ-043: unchanged hidden rows do not make a diff."""
    assert diff_documents(_book(_rows({4})), _book(_rows({4}))).identical


def test_openpyxl_roundtrip():
    """OZ-043: real file written by openpyxl (row 5 hidden, column C hidden)."""
    openpyxl = pytest.importorskip("openpyxl")

    def make(hide):
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Data"
        for r in range(1, 9):
            for c in range(1, 5):
                ws.cell(r, c, r * c)
        if hide:
            ws.row_dimensions[5].hidden = True
            ws.column_dimensions["C"].hidden = True
        buf = io.BytesIO()
        wb.save(buf)
        return load_bytes(buf.getvalue(), "o.xlsx")

    res = diff_documents(make(False), make(True))
    codes = [w.code for w in res.warnings]
    assert "hidden-rows" in codes
    meta = res.sheets[0].meta
    assert ("~", "rows hidden: 5") in meta and ("~", "columns hidden: C") in meta
