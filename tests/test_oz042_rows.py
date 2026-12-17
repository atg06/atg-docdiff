"""OZ-042: row insert/delete alignment, Excel-style reference shifting."""
import os

import pytest
from builders import sheet_data, xlsx

from docdiff.diff import diff_documents
from docdiff.formula import shift_rows
from docdiff.loader import load_bytes
from docdiff.render import to_json_obj, to_markdown, to_text, to_html


def row(r, *cells):
    return f'<row r="{r}">' + "".join(cells) + "</row>"


def num(a, v):
    return f'<c r="{a}"><v>{v}</v></c>'


def st(a, text):
    return f'<c r="{a}" t="inlineStr"><is><t>{text}</t></is></c>'


def fml(a, f, v=None):
    return f'<c r="{a}"><f>{f}</f>' + (f"<v>{v}</v>" if v is not None else "") + "</c>"


def book(*sheets):
    return load_bytes(xlsx([(n, sheet_data(x)) for n, x in sheets]), "b.xlsx")


def budget(rows_before, extra=False):
    """rows 1..10 = 1..10 and B11 = SUM(B1:B10); optionally a new row inserted at 5."""
    out = []
    r = 1
    for i in range(1, 11):
        if extra and i == 5:
            out.append(row(r, num(f"B{r}", 500)))
            r += 1
        out.append(row(r, num(f"B{r}", i)))
        r += 1
    out.append(row(r, fml(f"B{r}", f"SUM(B1:B{r - 1})", 55)))
    return "".join(out)


def test_insert_is_reported_and_no_false_warning():
    """OZ-042: inserted row shows as a row op; shifted SUM range is not a formula change."""
    a = book(("S", budget(None)))
    b = book(("S", budget(None, extra=True)))
    res = diff_documents(a, b)
    sd = res.sheets[0]
    assert [(o.op, o.at, o.count) for o in sd.row_ops] == [("insert", 5, 1)]
    assert ("+", "1 row(s) inserted at 5") in sd.meta
    assert not res.warnings
    kinds = {c.kind for c in sd.changes}
    assert kinds == {"added"}                      # only the new row's own cell
    assert res.stats["formula"] == 0 and res.stats["formula->value"] == 0


def test_delete_is_reported_and_real_edit_still_found():
    """OZ-042: a delete plus a genuine edit below it: the edit is reported, nothing else."""
    old = "".join(row(i, st(f"A{i}", f"item{i}"), num(f"B{i}", i * 10)) for i in range(1, 9))
    old += row(9, fml("B9", "SUM(B1:B8)", 360))
    new_rows = [i for i in range(1, 9) if i != 3]
    new = ""
    for k, i in enumerate(new_rows, start=1):
        v = 999 if i == 6 else i * 10
        new += row(k, st(f"A{k}", f"item{i}"), num(f"B{k}", v))
    new += row(8, fml("B8", "SUM(B1:B7)", 0))
    res = diff_documents(book(("S", old)), book(("S", new)))
    sd = res.sheets[0]
    assert [(o.op, o.at, o.count) for o in sd.row_ops] == [("delete", 3, 1)]
    assert ("-", "1 row(s) deleted at 3") in sd.meta
    vals = [c for c in sd.changes if c.kind == "value"]
    assert [(c.ref, c.new) for c in vals] == [("B5", "999")]
    assert not res.warnings


def test_real_formula_change_after_insert_is_still_reported():
    """OZ-042: a formula that really changed (not just shifted) is still a change."""
    a = book(("S", row(1, num("A1", 1)) + row(2, num("A2", 2)) + row(3, fml("A3", "A1+A2", 3))))
    b = book(("S", row(1, num("A1", 1)) + row(2, num("A2", 9)) + row(3, num("A3", 2)) + row(4, fml("A4", "A1*A3", 2))))
    res = diff_documents(a, b)
    sd = res.sheets[0]
    assert sd.row_ops and sd.row_ops[0].op == "insert"
    assert any(c.kind == "formula" and c.ref == "A4" for c in sd.changes)


def test_alignment_only_with_clear_gain():
    """OZ-042: with no gain the old address-based behaviour is kept (no row op)."""
    a = book(("S", row(1, num("A1", 1)) + row(2, num("A2", 2))))
    b = book(("S", row(1, num("A1", 1)) + row(2, num("A2", 2)) + row(3, num("A3", 3))))
    res = diff_documents(a, b)
    assert res.sheets[0].row_ops == []
    assert [c.ref for c in res.sheets[0].changes] == ["A3"]


def test_blank_row_inserted_between_data():
    """OZ-042: an inserted empty row shifts everything below it; no cell is 'changed'."""
    a = book(("S", row(1, st("A1", "h")) + row(2, num("A2", 1)) + row(3, fml("A3", "A2*2", 2))))
    b = book(("S", row(1, st("A1", "h")) + row(3, num("A3", 1)) + row(4, fml("A4", "A3*2", 2))))
    res = diff_documents(a, b)
    sd = res.sheets[0]
    assert [(o.op, o.at, o.count) for o in sd.row_ops] == [("insert", 2, 1)]
    assert sd.changes == [] and not res.warnings


def test_other_sheet_reference_into_shifted_sheet():
    """OZ-042: Sheet2!=Data!A3 after a row inserted in Data above row 3 is not a change."""
    data_a = row(1, num("A1", 1)) + row(2, num("A2", 2)) + row(3, num("A3", 3))
    data_b = row(1, num("A1", 1)) + row(2, num("A2", 7)) + row(3, num("A3", 2)) + row(4, num("A4", 3))
    use_a = row(1, fml("A1", "Data!A3+Data!A2", 5))
    use_b = row(1, fml("A1", "Data!A4+Data!A3", 5))
    res = diff_documents(book(("Data", data_a), ("Use", use_a)), book(("Data", data_b), ("Use", use_b)))
    use = [s for s in res.sheets if s.name == "Use"][0]
    assert use.changes == [] and not res.warnings


def test_shift_rows_excel_semantics():
    """OZ-042: shift_rows follows Excel for insert/delete."""
    ins = [("insert", 5, 2)]
    assert shift_rows("A4+A5+A6", ins) == "A4+A7+A8"
    assert shift_rows("SUM(B1:B10)", ins) == "SUM(B1:B12)"          # range spanning the insertion grows
    assert shift_rows("SUM(B6:B10)", ins) == "SUM(B8:B12)"
    assert shift_rows("SUM(B1:B4)", ins) == "SUM(B1:B4)"
    assert shift_rows("$A$9+B$10", ins) == "$A$11+B$12"
    dele = [("delete", 3, 2)]
    assert shift_rows("A2+A3+A6", dele) == "A2+#REF!+A4"
    assert shift_rows("SUM(A1:A10)", dele) == "SUM(A1:A8)"
    assert shift_rows("SUM(A3:A4)", dele) == "SUM(#REF!)"
    assert shift_rows("SUM(A3:A6)", dele) == "SUM(A3:A4)"
    assert shift_rows('"A9"&A9', ins) == '"A9"&A11'                  # strings untouched
    assert shift_rows("Other!A9+A9", ins, sheet="S", home="S") == "Other!A9+A11"
    assert shift_rows("S!A9+Other!A9", ins, sheet="S", home="Other") == "S!A11+Other!A9"
    assert shift_rows("SUM(A6:A7)", [("insert", 1, 1), ("delete", 3, 1)]) == "SUM(A6:A7)"


def test_row_ops_in_every_output_format():
    """OZ-042: text, markdown, html and json all show the row operation."""
    a = book(("S", budget(None)))
    b = book(("S", budget(None, extra=True)))
    res = diff_documents(a, b)
    assert "1 row(s) inserted at 5" in to_text(res)
    assert "1 row(s) inserted at 5" in to_markdown(res)
    assert "1 row(s) inserted at 5" in to_html(res)
    j = to_json_obj(res)
    assert j["sheets"][0]["row_ops"] == [{"op": "insert", "at": 5, "count": 1}]
    assert res.row_ops[0][0] == "S"


@pytest.mark.parametrize("old,new", [
    ("budget.xlsx", "budget_ins.xlsx"), ("tax.xlsx", "tax_del.xlsx"),
    ("tax.xlsx", "tax_ins.xlsx"), ("base.xlsx", "ins_row.xlsx"),
])
def test_acceptance_files(old, new):
    """OZ-042: LibreOffice-made fixtures (fake data) in tests/fixtures/rows: no warnings, the row operation is shown."""
    d = os.path.join(os.path.dirname(__file__), "fixtures", "rows")
    res = diff_documents(load_bytes(open(f"{d}/{old}", "rb").read(), old), load_bytes(open(f"{d}/{new}", "rb").read(), new))
    assert not res.warnings
    assert any(sd.row_ops for sd in res.sheets)
