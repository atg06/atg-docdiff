"""OZ-055: impact analysis - which formulas depend on the cells that changed."""
import json

from builders import sheet_data, xlsx

from docdiff.diff import diff_documents
from docdiff.loader import load_bytes
from docdiff.render import to_json


def num(a, v):
    return f'<c r="{a}"><v>{v}</v></c>'


def fml(a, f, v=0):
    return f'<c r="{a}"><f>{f}</f><v>{v}</v></c>'


def row(r, *cells):
    return f'<row r="{r}">' + "".join(cells) + "</row>"


def book(*sheets, extra=""):
    return load_bytes(xlsx([(n, sheet_data(x)) for n, x in sheets], workbook_extra=extra), "b.xlsx")


def impacts(old, new):
    return {(i.sheet, i.source): i for i in diff_documents(old, new).impacts}


def chain(b1):
    return "".join([
        row(1, num("B1", b1)),
        row(2, num("B2", 5), fml("D2", "B1*B2", 10)),
        row(3, fml("E3", "D2+1", 11)),
        row(4, fml("F4", "E3+1", 12)),            # third level: must not be listed
    ])


def test_direct_and_second_level_dependents():
    """OZ-055: B1 -> D2 (direct) -> E3 (indirect); the third level is not listed."""
    imp = impacts(book(("S", chain(2))), book(("S", chain(3))))
    i = imp[("S", "B1")]
    assert i.kind == "value"
    assert i.direct == ["S!D2"] and i.direct_count == 1
    assert i.indirect == ["S!E3"] and i.indirect_count == 1


def test_range_and_cross_sheet_dependents():
    """OZ-055: SUM ranges and other sheets' references count as dependents, listed with sheet names."""
    def data(v):
        return row(1, num("A1", v)) + row(2, num("A2", 2)) + row(3, num("A3", 3))
    old = book(("Data", data(1)), ("Rep", row(1, fml("A1", "SUM(Data!A1:A3)", 6)) + row(2, fml("A2", "A1*2", 12))))
    new = book(("Data", data(5)), ("Rep", row(1, fml("A1", "SUM(Data!A1:A3)", 10)) + row(2, fml("A2", "A1*2", 20))))
    i = impacts(old, new)[("Data", "A1")]
    assert i.direct == ["Rep!A1"] and i.indirect == ["Rep!A2"]


def test_whole_column_reference_and_quoted_sheet():
    """OZ-055: whole-column refs and quoted sheet names resolve."""
    old = book(("My Data", row(1, num("B1", 1))), ("T", row(1, fml("A1", "SUM('My Data'!B:B)", 1))))
    new = book(("My Data", row(1, num("B1", 2))), ("T", row(1, fml("A1", "SUM('My Data'!B:B)", 2))))
    assert impacts(old, new)[("My Data", "B1")].direct == ["T!A1"]


def test_defined_name_is_resolved():
    """OZ-055: a formula that uses a defined name depends on the cells the name points to."""
    names = '<definedNames><definedName name="Rate">S!$B$1</definedName></definedNames>'
    def mk(v):
        return book(("S", row(1, num("B1", v)) + row(2, fml("A2", "Rate*100", v * 100))), extra=names)
    i = impacts(mk(1), mk(2))[("S", "B1")]
    assert i.direct == ["S!A2"]


def test_long_lists_are_capped_with_a_count():
    """OZ-055: only the first 10 dependents (runs like C2:C7 count as one) are listed, the count stays exact."""
    def mk(v):
        rows = [row(1, num("A1", v))] + [row(r, fml(f"C{r}", "A1+1", v + 1)) for r in range(2, 8)]
        rows += [row(r, fml(f"D{r}", "A1+2", v + 2)) for r in range(8, 36, 2)]   # 14 non-contiguous cells
        return book(("S", "".join(rows)))
    i = impacts(mk(1), mk(2))[("S", "A1")]
    assert i.direct_count == 20
    assert len(i.direct) == 10 and i.direct[0] == "S!C2:C7" and i.direct[1] == "S!D8"


def test_unrelated_and_recalc_only_changes_have_no_impact():
    """OZ-055: nothing depends on the edited cell -> no entry; recalculated values are not sources."""
    old = book(("S", row(1, num("A1", 1), num("B1", 1), fml("C1", "B1", 1))))
    new = book(("S", row(1, num("A1", 2), num("B1", 1), fml("C1", "B1", 2))))   # only A1 edited, C1 recalc
    assert diff_documents(old, new).impacts == []


def test_no_changes_no_graph(monkeypatch):
    """OZ-055: the dependency graph is built only when something changed."""
    import docdiff.impact as impact
    monkeypatch.setattr(impact, "_Graph", lambda *a: (_ for _ in ()).throw(AssertionError("graph built")))
    b = book(("S", chain(2)))
    assert diff_documents(b, book(("S", chain(2)))).impacts == []


def test_impact_follows_row_insert():
    """OZ-055: impacts are reported in the new workbook's addresses after row alignment."""
    old = book(("S", row(1, num("A1", 1)) + row(2, fml("A2", "A1+1", 2))))
    new = book(("S", row(1, num("A1", 1)) + row(2, num("A2", 9)) + row(3, fml("A3", "A1+A2", 10))))
    imp = impacts(old, new)
    assert imp[("S", "A2")].direct == ["S!A3"]


def test_json_carries_impacts():
    """OZ-055: JSON output has an `impacts` list with sheet-qualified cells."""
    data = json.loads(to_json(diff_documents(book(("S", chain(2))), book(("S", chain(3))))))
    first = data["impacts"][0]
    assert first["source"] == "B1" and first["direct"] == ["S!D2"] and first["indirect"] == ["S!E3"]
    assert first["direct_count"] == 1 and first["sheet"] == "S"
