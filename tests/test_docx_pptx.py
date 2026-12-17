from builders import NS_W, docx, p, pptx, shape

from docdiff.loader import load_bytes

STYLES = (
    '<w:style w:type="paragraph" w:styleId="Baslik1"><w:name w:val="heading 1"/><w:pPr><w:outlineLvl w:val="0"/></w:pPr></w:style>'
    '<w:style w:type="paragraph" w:styleId="Ozel"><w:name w:val="My Section"/><w:basedOn w:val="Baslik2"/></w:style>'
    '<w:style w:type="paragraph" w:styleId="Baslik2"><w:name w:val="heading 2"/><w:pPr><w:outlineLvl w:val="1"/></w:pPr></w:style>'
    '<w:style w:type="paragraph" w:styleId="Madde"><w:name w:val="List Bullet"/><w:pPr><w:numPr><w:numId w:val="3"/></w:numPr></w:pPr></w:style>'
)


def text(data, name="t.docx"):
    return load_bytes(data, name).text


def test_headings_lists_and_inheritance():
    body = p("Title", "Baslik1") + p("Inherited", "Ozel") + p("one", num=0) + p("deep", num=2) + p("styled", "Madde") + p("plain")
    t = text(docx(body, styles=STYLES))
    assert "# Title" in t
    assert "## Inherited" in t
    assert "- one" in t and "    - deep" in t and "- styled" in t
    assert "\nplain\n" in t


def test_tracked_changes_hyperlinks_tabs_breaks():
    body = (
        '<w:p><w:r><w:t>Pay </w:t></w:r>'
        '<w:del w:id="1" w:author="x"><w:r><w:delText>30</w:delText></w:r></w:del>'
        '<w:ins w:id="2" w:author="x"><w:r><w:t>45</w:t></w:r></w:ins>'
        '<w:r><w:t xml:space="preserve"> days</w:t><w:tab/><w:t>end</w:t><w:br/><w:t>next</w:t></w:r></w:p>'
        '<w:p><w:hyperlink r:id="rIdL"><w:r><w:t>site</w:t></w:r></w:hyperlink></w:p>'
    )
    t = text(docx(body, doc_rels=[("rIdL", "hyperlink", "https://example.com/x")]))
    assert "Pay {--30--}{++45++} days\tend\u21b5next" in t
    assert "site <https://example.com/x>" in t


def test_tables_with_pipes_and_nested_content():
    body = ("<w:tbl><w:tr><w:tc>" + p("a|b") + p("second") + "</w:tc><w:tc>" + p("c") + "</w:tc></w:tr></w:tbl>")
    assert "| a\\|b / second | c |" in text(docx(body))


def test_images_alt_text_and_textbox_not_duplicated():
    drawing = (
        '<w:p><w:r><mc:AlternateContent><mc:Choice Requires="wps"><w:drawing>'
        '<wp:inline><wp:docPr id="1" name="Picture 1" descr="Revenue chart"/></wp:inline>'
        '<w:txbxContent>' + p("box text") + '</w:txbxContent>'
        '</w:drawing></mc:Choice><mc:Fallback><w:pict><v:shape><w:txbxContent>' + p("box text") +
        '</w:txbxContent></v:shape></w:pict></mc:Fallback></mc:AlternateContent></w:r></w:p>'
    )
    t = text(docx(drawing))
    assert "[image: Revenue chart]" in t
    assert t.count("box text") == 1


def test_footnotes_comments_headers():
    notes = (f'<w:footnotes xmlns:w="{NS_W}"><w:footnote w:type="separator" w:id="-1">{p("---")}</w:footnote>'
             f'<w:footnote w:id="1">{p("Source: survey")}</w:footnote></w:footnotes>')
    comments = f'<w:comments xmlns:w="{NS_W}"><w:comment w:id="0" w:author="Ali">{p("too long")}</w:comment></w:comments>'
    header = f'<w:hdr xmlns:w="{NS_W}">{p("CONFIDENTIAL")}</w:hdr>'
    body = '<w:p><w:r><w:t>Claim</w:t></w:r><w:r><w:footnoteReference w:id="1"/></w:r></w:p>'
    t = text(docx(body, doc_rels=[("r1", "footnotes", "footnotes.xml"), ("r2", "comments", "comments.xml"),
                                  ("r3", "header", "header1.xml")],
                  extra_parts={"word/footnotes.xml": notes, "word/comments.xml": comments, "word/header1.xml": header}))
    assert "Claim[^1]" in t
    assert "[^1]: Source: survey" in t and "---" not in t
    assert "comment 0 (Ali): too long" in t
    assert "## Header (unreferenced)\nCONFIDENTIAL" in t


def test_slides_follow_presentation_order_not_file_names():
    data = pptx([shape(["First file"], ph="title"), shape(["Second file"], ph="title")], order=[2, 1])
    t = text(data, "t.pptx")
    assert t.index("Slide: Second file") < t.index("Slide: First file")


def test_slide_content_notes_hidden_tables_images():
    tbl = ('<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="5" name="Table"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>'
           '<a:graphic><a:graphicData><a:tbl><a:tr><a:tc><a:txBody><a:p><a:r><a:t>Q1</a:t></a:r></a:p></a:txBody></a:tc>'
           '<a:tc><a:txBody><a:p><a:r><a:t>10</a:t></a:r></a:p></a:txBody></a:tc></a:tr></a:tbl></a:graphicData></a:graphic></p:graphicFrame>')
    pic = '<p:pic><p:nvPicPr><p:cNvPr id="6" name="Picture 3" descr="Team photo"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr></p:pic>'
    grp = '<p:grpSp>' + shape(["grouped"]) + '</p:grpSp>'
    tree = shape(["Results"], ph="title") + shape(["point", "sub"], ph="body", levels=[0, 1]) + tbl + pic + grp
    t = text(pptx([tree, shape(["x"])], notes={1: "say hello"}, hidden=[2]), "t.pptx")
    assert "title: Results" in t
    assert "body:\n  point\n    sub" in t
    assert "| Q1 | 10 |" in t
    assert "[image: Team photo]" in t
    assert "grouped" in t
    assert "notes:\n  say hello" in t and "7" not in t.split("notes:")[1]
    assert "## Slide  [hidden]" in t
