"""Word/PowerPoint round 3: header/footer naming, tracked changes in side parts,
OZ-045 list kinds, stable slide headings, ZWNJ/ZWJ (K-013), OZ-018 Word SmartArt."""

from builders import NS_W, docx, p, pptx, shape

from docdiff.diff import diff_documents
from docdiff.loader import load_bytes
from docdiff.textsafe import visible

from test_regressions import SMART

R = 'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'


def hdr(text, tag="hdr"):
    return f'<w:{tag} xmlns:w="{NS_W}">{p(text)}</w:{tag}>'


def sect(*refs):
    inner = "".join(f'<w:{k}Reference w:type="{t}" r:id="{rid}"/>' for k, t, rid in refs)
    return f"<w:sectPr {R}>{inner}</w:sectPr>"


def test_header_footer_named_by_type_not_file_name():
    def build(hname, fname):
        return load_bytes(docx(p("Body") + sect(("header", "default", "h1"), ("footer", "first", "f1")),
                               doc_rels=[("h1", "header", hname), ("f1", "footer", fname)],
                               extra_parts={"word/" + hname: hdr("TOP"), "word/" + fname: hdr("BOTTOM", "ftr")}), "x.docx")
    a, b = build("header1.xml", "footer1.xml"), build("header7.xml", "footer9.xml")
    assert "## Header (default)\nTOP" in a.text and "## Footer (first page)\nBOTTOM" in a.text
    assert "header1" not in a.text
    assert diff_documents(a, b).identical


def test_header_names_with_several_sections():
    body = (f'<w:p><w:pPr>{sect(("header", "default", "h1"))}</w:pPr></w:p>' + p("Mid")
            + sect(("header", "default", "h2"), ("header", "even", "h3")))
    d = load_bytes(docx(body, doc_rels=[("h1", "header", "header1.xml"), ("h2", "header", "header2.xml"),
                                        ("h3", "header", "header3.xml")],
                        extra_parts={"word/header1.xml": hdr("ONE"), "word/header2.xml": hdr("TWO"),
                                     "word/header3.xml": hdr("EVEN")}), "x.docx")
    assert "## Header (default, section 1)\nONE" in d.text
    assert "## Header (default, section 2)\nTWO" in d.text
    assert "## Header (even pages, section 2)\nEVEN" in d.text


def test_tracked_changes_in_side_parts_are_detected():
    ins = '<w:ins w:id="1" w:author="a"><w:r><w:t>new</w:t></w:r></w:ins>'
    plain = load_bytes(docx(p("Body")), "a.docx")
    assert not plain.tracked_changes
    for rel, part, xml in [
        ("header", "header1.xml", f'<w:hdr xmlns:w="{NS_W}"><w:p>{ins}</w:p></w:hdr>'),
        ("footer", "footer1.xml", f'<w:ftr xmlns:w="{NS_W}"><w:p>{ins}</w:p></w:ftr>'),
        ("footnotes", "footnotes.xml", f'<w:footnotes xmlns:w="{NS_W}"><w:footnote w:id="1"><w:p>{ins}</w:p></w:footnote></w:footnotes>'),
        ("endnotes", "endnotes.xml", f'<w:endnotes xmlns:w="{NS_W}"><w:endnote w:id="1"><w:p>{ins}</w:p></w:endnote></w:endnotes>'),
    ]:
        d = load_bytes(docx(p("Body"), doc_rels=[("r1", rel, part)], extra_parts={"word/" + part: xml}), "b.docx")
        assert d.tracked_changes, rel
        assert [w.code for w in diff_documents(plain, d).warnings] == ["tracked-changes"], rel


NUMBERING = (f'<w:numbering xmlns:w="{NS_W}">'
             '<w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:numFmt w:val="bullet"/></w:lvl></w:abstractNum>'
             '<w:abstractNum w:abstractNumId="1"><w:lvl w:ilvl="0"><w:numFmt w:val="decimal"/></w:lvl>'
             '<w:lvl w:ilvl="1"><w:numFmt w:val="lowerLetter"/></w:lvl></w:abstractNum>'
             '<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>'
             '<w:num w:numId="2"><w:abstractNumId w:val="1"/></w:num></w:numbering>')
LIST_STYLES = ('<w:style w:styleId="LB"><w:name w:val="List Bullet"/><w:pPr><w:numPr><w:numId w:val="1"/></w:numPr></w:pPr></w:style>'
               '<w:style w:styleId="LN"><w:name w:val="List Number"/><w:pPr><w:numPr><w:numId w:val="2"/></w:numPr></w:pPr></w:style>')


def _list_doc(body):
    return load_bytes(docx(body, doc_rels=[("rN", "numbering", "numbering.xml")],
                           extra_parts={"word/numbering.xml": NUMBERING}, styles=LIST_STYLES), "l.docx")


def test_oz045_list_kind_bullet_vs_numbered():
    """OZ-045: numFmt from numbering.xml decides '- ' vs '1. '."""
    d = _list_doc(p("apple", style="LB") + p("pear", style="LN")
                  + '<w:p><w:pPr><w:numPr><w:ilvl w:val="1"/><w:numId w:val="2"/></w:numPr></w:pPr><w:r><w:t>sub</w:t></w:r></w:p>'
                  + '<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr><w:r><w:t>direct</w:t></w:r></w:p>')
    assert "- apple\n1. pear\n  1. sub\n- direct" in d.text
    # no numbering.xml -> bullet fallback
    assert "- x" in load_bytes(docx(p("x", num=0)), "n.docx").text


def test_oz045_changing_list_type_is_a_difference():
    a, b = _list_doc(p("item", style="LB")), _list_doc(p("item", style="LN"))
    res = diff_documents(a, b)
    assert not res.identical
    assert ("-", "- item") in res.hunks[0].lines and ("+", "1. item") in res.hunks[0].lines


def _deck(*titles):
    return load_bytes(pptx([shape([t], ph="title") + shape([t + " body"], ph="body") for t in titles]), "d.pptx")


def test_slide_insert_only_marks_new_slide():
    a = _deck("One", "Two", "Three", "Four")
    b = _deck("One", "New", "Two", "Three", "Four")
    assert "## Slide: Two" in b.text and "## Slide 3" not in b.text
    res = diff_documents(a, b)
    # 5 added = blank + the 4 lines of the new slide; 1 changed = the "(N slides)" count line
    assert res.stats == {"lines_added": 5, "lines_removed": 0, "lines_changed": 1}
    assert not any(op == "-" and not t.startswith("# Presentation") for h in res.hunks for op, t in h.lines)
    added = [t for h in res.hunks for op, t in h.lines if op == "+"]
    assert "## Slide: New" in added and not any("Two" in t or "Three" in t for t in added)
    res2 = diff_documents(b, a)  # deletion is symmetric
    assert res2.stats["lines_removed"] == 5 and res2.stats["lines_added"] == 0 and res2.stats["lines_changed"] == 1


def test_zwnj_zwj_not_flagged_but_zwsp_and_bidi_are():
    assert visible("a\u200cb\u200dc") == "a\u200cb\u200dc"
    assert visible("a\u200bb") == "a<U+200B>b"
    assert visible("\u202e") == "<U+202E>" and visible("\u202a\u2066") == "<U+202A><U+2066>"


def test_oz018_smartart_text_in_word():
    """OZ-018: SmartArt text inside a Word drawing is read, ignoring transition points."""
    def doc(text):
        drawing = ('<w:p><w:r><w:drawing><wp:inline><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
                   '<a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/diagram">'
                   '<dgm:relIds xmlns:dgm="http://schemas.openxmlformats.org/drawingml/2006/diagram" '
                   'r:dm="rIdD" r:lo="x" r:qs="y" r:cs="z"/></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>')
        return load_bytes(docx(drawing, doc_rels=[("rIdD", "diagramData", "diagrams/data1.xml")],
                               extra_parts={"word/diagrams/data1.xml": SMART.format(text)}), "s.docx")
    a, b = doc("Revenue up 10%"), doc("Revenue down 40%")
    assert "[smartart: Revenue up 10%]" in a.text and "ignored" not in a.text
    assert not diff_documents(a, b).identical
    assert diff_documents(a, doc("Revenue up 10%")).identical
