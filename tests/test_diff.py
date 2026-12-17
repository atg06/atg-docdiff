from builders import docx, p, pptx, shape, sheet_data, xlsx

from docdiff.diff import diff_documents, word_diff
from docdiff.loader import empty, load_bytes


def row(r, *cells):
    return f'<row r="{r}">' + "".join(cells) + "</row>"


def num(addr, v):
    return f'<c r="{addr}"><v>{v}</v></c>'


def fml(addr, f, v=None):
    return f'<c r="{addr}"><f>{f}</f>' + (f"<v>{v}</v>" if v is not None else "") + "</c>"


def book(*sheets, **kw):
    return load_bytes(xlsx([(n, sheet_data(x)) for n, x in sheets], **kw), "b.xlsx")


def test_identical_files():
    a = book(("S", row(1, num("A1", 1), fml("B1", "A1*2", 2))))
    b = book(("S", row(1, num("A1", 1), fml("B1", "A1*2", 2))))
    res = diff_documents(a, b)
    assert res.identical
    assert res.stats["cells_changed"] == 0


def test_change_classification():
    a = book(("S", row(1, num("A1", 1), fml("B1", "A1*2", 2), fml("C1", "A1+1", 2), num("D1", 5), num("E1", 9), fml("F1", "A1", 1))))
    b = book(("S", row(1, num("A1", 3), num("B1", 2), fml("C1", "A1+2", 5), fml("D1", "A1+4", 7), num("G1", 1), fml("F1", "A1", 3))))
    res = diff_documents(a, b)
    kinds = {c.ref: c.kind for c in res.sheets[0].changes}
    assert kinds == {"A1": "value", "B1": "formula->value", "C1": "formula", "D1": "value->formula",
                     "E1": "removed", "G1": "added"}
    assert res.sheets[0].recalc == 1  # F1: same formula, new result
    codes = {w.code for w in res.warnings}
    assert "formula-overwritten" in codes
    assert "hardcoded-number" in codes  # C1: +2 introduced, D1: +4 introduced


def test_copied_formula_edits_collapse_into_one_line():
    old = "".join(row(r, num(f"A{r}", r), fml(f"B{r}", f"A{r}*2", r * 2)) for r in range(1, 501))
    new = "".join(row(r, num(f"A{r}", r), fml(f"B{r}", f"A{r}*3", r * 3)) for r in range(1, 501))
    res = diff_documents(book(("S", old)), book(("S", new)))
    ch = res.sheets[0].changes
    assert len(ch) == 1
    assert ch[0].ref == "B1:B500" and ch[0].count == 500
    assert res.stats["formula"] == 500


def test_runs_break_on_pattern_change_and_gaps():
    old = "".join(row(r, fml(f"B{r}", f"A{r}", 0)) for r in range(1, 7))
    new = "".join(row(r, fml(f"B{r}", f"A{r}*2" if r != 4 else "A4*9", 0)) for r in range(1, 7))
    refs = [c.ref for c in diff_documents(book(("S", old)), book(("S", new))).sheets[0].changes]
    assert refs == ["B1:B3", "B4", "B5:B6"]


def test_sheet_rename_detection_and_order():
    data = "".join(row(r, num(f"A{r}", r)) for r in range(1, 20))
    a = book(("Data", data), ("Calc", row(1, num("A1", 1))))
    b = book(("Calc", row(1, num("A1", 1))), ("Data 2024", data + row(20, num("A20", 20))))
    res = diff_documents(a, b)
    renamed = [s for s in res.sheets if s.status == "renamed"]
    assert len(renamed) == 1 and renamed[0].old_name == "Data" and renamed[0].name == "Data 2024"
    assert [c.ref for c in renamed[0].changes] == ["A20"]
    assert any(k == "(sheet order)" for k, _, _ in res.names)


def test_added_removed_hidden_sheets_and_names():
    a = book(("A", row(1, num("A1", 1))), ("Gone", row(1, num("A1", 1))),
             workbook_extra='<definedNames><definedName name="Rate">A!$A$1</definedName></definedNames>')
    b = book(("A", row(1, num("A1", 1))), ("New", ""), sheet_states={"New": "veryHidden"},
             workbook_extra='<definedNames><definedName name="Rate">A!$B$1</definedName></definedNames>')
    res = diff_documents(a, b)
    st = {s.name: s.status for s in res.sheets}
    assert st == {"A": "unchanged", "New": "added", "Gone": "removed"}
    codes = {w.code for w in res.warnings}
    assert {"hidden-sheet", "sheet-removed"} <= codes
    assert ("Rate", "A!$A$1", "A!$B$1") in res.names


def test_error_and_reference_warnings():
    a = book(("S", row(1, fml("A1", "B1/C1", 1), fml("A2", "Other!B1", 3), fml("A3", "B3", 1))))
    b = book(("S", row(1, fml("A1", "B1/C1", "#DIV/0!"), fml("A2", "#REF!", "#REF!"), fml("A3", "[1]Prices!B3", 1))))
    b.workbook.sheets[0].cells[(1, 1)].value = "#DIV/0!"
    codes = {w.code: w.where for w in diff_documents(a, b).warnings}
    assert codes["new-error"] == ["S!A1:A2"]  # consecutive cells collapse into a range
    assert codes["broken-reference"] == ["S!A2"]
    assert codes["external-link"] == ["S!A3"]


def test_new_file_vs_empty():
    b = book(("S", row(1, num("A1", 1))))
    res = diff_documents(empty("(none)", "xlsx"), b)
    assert res.sheets[0].status == "added"
    assert res.stats["added"] == 1


def test_docx_text_diff_with_word_level_segments():
    a = load_bytes(docx(p("Intro") + p("The fee is 30 days.") + p("Bye")), "a.docx")
    b = load_bytes(docx(p("Intro") + p("The fee is 45 days.") + p("New para") + p("Bye")), "b.docx")
    res = diff_documents(a, b)
    assert not res.identical
    assert res.stats == {"lines_added": 1, "lines_removed": 0, "lines_changed": 1}
    h = res.hunks[0]
    assert h.section == "Body"
    minus_idx = next(i for i, (op, t) in enumerate(h.lines) if op == "-")
    assert ("-", "30") in h.words[minus_idx]


def test_pptx_diff_reports_slide_section():
    a = load_bytes(pptx([shape(["Plan"], ph="title"), shape(["Budget"], ph="title") + shape(["10k"], ph="body")]), "a.pptx")
    b = load_bytes(pptx([shape(["Plan"], ph="title"), shape(["Budget"], ph="title") + shape(["12k"], ph="body")]), "b.pptx")
    res = diff_documents(a, b)
    assert res.hunks[0].section == "Slide 2: Budget"  # OZ-024


def test_word_diff():
    segs = word_diff("pay within 30 days", "pay within 45 days")
    assert ("-", "30") in segs and ("+", "45") in segs
