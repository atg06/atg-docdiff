from builders import sheet_data, xlsx

from docdiff.loader import load_bytes


def wb(data):
    return load_bytes(data, "t.xlsx").workbook


def test_shared_formulas_are_expanded_like_excel():
    rows = (
        '<row r="1"><c r="A1"><v>1</v></c><c r="B1"><f t="shared" ref="B1:B4" si="0">A1*2</f><v>2</v></c></row>'
        '<row r="2"><c r="A2"><v>2</v></c><c r="B2"><f t="shared" si="0"/><v>4</v></c></row>'
        '<row r="3"><c r="A3"><v>3</v></c><c r="B3"><f t="shared" si="0"/><v>6</v></c></row>'
        '<row r="4"><c r="C4"><f t="shared" ref="C4:D4" si="1">$A$1+B4</f><v>9</v></c>'
        '<c r="D4"><f t="shared" si="1"/><v>0</v></c></row>'
    )
    w = wb(xlsx([("S", sheet_data(rows))]))
    cells = w.sheets[0].cells
    assert cells[(2, 2)].formula == "A2*2"
    assert cells[(3, 2)].formula == "A3*2"
    assert cells[(4, 3)].formula == "$A$1+B4"
    assert cells[(4, 4)].formula == "$A$1+C4"
    assert cells[(3, 2)].value == "6"


def test_shared_formula_child_before_master_is_resolved():
    rows = ('<row r="1"><c r="A1"><f t="shared" si="7"/><v>1</v></c></row>'
            '<row r="2"><c r="A2"><f t="shared" ref="A1:A2" si="7">B2+1</f><v>2</v></c></row>')
    cells = wb(xlsx([("S", sheet_data(rows))])).sheets[0].cells
    assert cells[(1, 1)].formula == "B1+1"


def test_value_types_and_inline_strings():
    rows = (
        '<row r="1">'
        '<c r="A1" t="s"><v>0</v></c>'
        '<c r="B1" t="inlineStr"><is><t>inline "q"</t></is></c>'
        '<c r="C1" t="b"><v>1</v></c>'
        '<c r="D1" t="e"><v>#N/A</v></c>'
        '<c r="E1" t="str"><f>"a"&amp;"b"</f><v>ab</v></c>'
        '<c r="F1"><v>3.25</v></c>'
        '<c r="G1" s="0"/>'
        '<c r="H1" t="s"><v>1</v></c>'
        "</row>"
    )
    sst = ["hello", '<si><r><t>rich </t></r><r><t>text</t></r><rPh><t>ignored</t></rPh></si>']
    cells = wb(xlsx([("S", sheet_data(rows))], shared_strings=sst)).sheets[0].cells
    assert cells[(1, 1)].value == '"hello"'
    assert cells[(1, 2)].value == '"inline \\"q\\""'
    assert cells[(1, 3)].value == "TRUE"
    assert cells[(1, 4)].value == "#N/A"
    assert cells[(1, 5)].render() == '="a"&"b"  \u2192 "ab"'
    assert cells[(1, 6)].value == "3.25"
    assert (1, 7) not in cells               # style-only cell is not content
    assert cells[(1, 8)].value == '"rich text"'


def test_cells_without_r_attributes():
    rows = '<row><c><v>1</v></c><c><v>2</v></c></row><row><c><v>3</v></c></row>'
    cells = wb(xlsx([("S", sheet_data(rows))])).sheets[0].cells
    assert {(1, 1), (1, 2), (2, 1)} == set(cells)


STYLES = (
    '<numFmts count="1"><numFmt numFmtId="164" formatCode="dd/mm/yyyy\\ hh:mm"/></numFmts>'
    '<cellXfs count="4"><xf numFmtId="0"/><xf numFmtId="14"/><xf numFmtId="164"/><xf numFmtId="4"/></cellXfs>'
)


def test_dates_follow_number_formats():
    rows = ('<row r="1"><c r="A1" s="1"><v>45306</v></c><c r="B1" s="2"><v>45306.5</v></c>'
            '<c r="C1" s="3"><v>45306</v></c><c r="D1" s="1"><v>1</v></c></row>')
    cells = wb(xlsx([("S", sheet_data(rows))], styles=STYLES)).sheets[0].cells
    assert cells[(1, 1)].value == "2024-01-15"
    assert cells[(1, 2)].value == "2024-01-15 12:00:00"
    assert cells[(1, 3)].value == "45306"          # #,##0.00 is not a date
    assert cells[(1, 4)].value == "1900-01-01"


def test_1904_date_system():
    rows = '<row r="1"><c r="A1" s="1"><v>0</v></c></row>'
    w = wb(xlsx([("S", sheet_data(rows))], styles=STYLES, workbook_pr='<workbookPr date1904="1"/>'))
    assert w.date1904
    assert w.sheets[0].cells[(1, 1)].value == "1904-01-01"


def test_structure_names_hidden_merged_comments_tables():
    sheet = sheet_data('<row r="1"><c r="A1"><v>1</v></c></row>') + '<mergeCells><mergeCell ref="B2:C3"/></mergeCells>'
    comments = ('<comments xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
                '<authors><author>Ayşe</author></authors><commentList>'
                '<comment ref="A1" authorId="0"><text><r><t>Ayşe:</t></r><r><t>\ncheck this</t></r></text></comment>'
                "</commentList></comments>")
    table = ('<table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" id="1" name="T1" '
             'displayName="Sales" ref="A1:C9"/>')
    data = xlsx(
        [("Main", sheet), ("Secret", sheet_data("")), ("Deep", sheet_data(""))],
        sheet_states={"Secret": "hidden", "Deep": "veryHidden"},
        workbook_extra=('<definedNames><definedName name="Rate">Main!$A$1</definedName>'
                        '<definedName name="Local" localSheetId="1">Secret!$A$1</definedName>'
                        '<definedName name="_xlnm._FilterDatabase" hidden="1">Main!$A$1</definedName></definedNames>'),
        sheet_rels={1: [("rId1", "comments", "../comments1.xml"), ("rId2", "table", "../tables/table1.xml")]},
        extra_parts={"xl/comments1.xml": comments, "xl/tables/table1.xml": table},
    )
    w = wb(data)
    main, secret, deep = w.sheets
    assert (secret.state, deep.state) == ("hidden", "veryHidden")
    assert main.merged == ["B2:C3"]
    assert main.comments == {"A1": "check this"}
    assert main.tables == {"Sales": "A1:C9"}
    assert w.names == {"Rate": "Main!$A$1", "Secret!Local": "Secret!$A$1"}
    text = load_bytes(data, "t.xlsx").text
    assert "## Sheet: Secret  [hidden]" in text
    assert "comment A1: \"check this\"" in text


def test_strict_ooxml_namespaces():
    data = xlsx([("S", sheet_data('<row r="1"><c r="A1"><f>1+1</f><v>2</v></c></row>'))], strict=True)
    cells = wb(data).sheets[0].cells
    assert cells[(1, 1)].formula == "1+1"


def test_threaded_comments():
    tc = ('<ThreadedComments xmlns="http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments">'
          '<threadedComment ref="B2" id="{1}"><text>Is this right?</text></threadedComment>'
          '<threadedComment ref="B2" id="{2}" parentId="{1}"><text>Yes</text></threadedComment>'
          "</ThreadedComments>")
    data = xlsx([("S", sheet_data(""))],
                sheet_rels={1: [("rId1", "threadedComment", "../threadedComments/t1.xml")]},
                extra_parts={"xl/threadedComments/t1.xml": tc})
    assert wb(data).sheets[0].comments == {"B2": "Is this right? | Yes"}


def test_array_formula_marked():
    rows = '<row r="1"><c r="A1"><f t="array" ref="A1:A3">TRANSPOSE(B1:D1)</f><v>1</v></c></row>'
    assert wb(xlsx([("S", sheet_data(rows))])).sheets[0].cells[(1, 1)].formula == "{TRANSPOSE(B1:D1)}"


def test_excel_xstring_escapes_are_decoded():
    sst = ["line1_x000D_\nline2", "keep _x005F_x0041_ literal"]
    rows = '<row r="1"><c r="A1" t="s"><v>0</v></c><c r="B1" t="s"><v>1</v></c></row>'
    cells = wb(xlsx([("S", sheet_data(rows))], shared_strings=sst)).sheets[0].cells
    assert cells[(1, 1)].value == '"line1\\r\\nline2"'
    assert cells[(1, 2)].value == '"keep _x0041_ literal"'
