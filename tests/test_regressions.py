"""One test per bug found by the independent QA / security review agents."""

import io
import os
import subprocess
import sys
import time
import zipfile

import pytest
from builders import NS_A, NS_W, docx, make_zip, p, pptx, rels, shape, sheet_data, xlsx

from docdiff import ooxml
from docdiff.cli import main
from docdiff.diff import diff_documents
from docdiff.loader import load_bytes
from docdiff.ooxml import DocDiffError

STYLES = ('<numFmts count="3"><numFmt numFmtId="164" formatCode="[$-en-US]d mmmm yyyy"/>'
          '<numFmt numFmtId="165" formatCode="[h]:mm"/><numFmt numFmtId="166" formatCode="[$-x-sysdate]dddd, mmmm dd, yyyy"/></numFmts>'
          '<cellXfs count="5"><xf numFmtId="0"/><xf numFmtId="164"/><xf numFmtId="165"/><xf numFmtId="14"/><xf numFmtId="166"/></cellXfs>')


def cells(data):
    return load_bytes(data, "t.xlsx").workbook.sheets[0].cells


def book(rows, **kw):
    return load_bytes(xlsx([("S", sheet_data(rows))], **kw), "t.xlsx")


# ------------------------------------------------------------------ security
def test_utf16_without_bom_dtd_is_refused():
    x = '<?xml version="1.0" encoding="UTF-16"?><!DOCTYPE a [<!ENTITY b "AAAA">]><workbook>&b;</workbook>'
    for enc in ("utf-16-le", "utf-16-be"):
        data = make_zip({"_rels/.rels": rels([("rId1", "officeDocument", "xl/workbook.xml")]), "xl/workbook.xml": x.encode(enc)})
        with pytest.raises(DocDiffError, match="DTD"):
            load_bytes(data, "x.xlsx")


def test_expat_gate_refuses_even_if_precheck_is_fooled(monkeypatch):
    monkeypatch.setattr(ooxml, "check_xml", lambda d, p="?": None)
    x = '<!DOCTYPE a [<!ENTITY b "x">]><a>&b;</a>'.encode("utf-16")
    with pytest.raises(DocDiffError, match="DTD"):
        ooxml.parse_xml(x, "p")


def test_small_file_with_millions_of_elements_is_refused(monkeypatch):
    monkeypatch.setattr(ooxml, "MAX_TREE_ELEMENTS", 50_000)
    body = "<w:p/>" * 100_000
    t = time.time()
    with pytest.raises(DocDiffError, match="XML elements"):
        load_bytes(docx(body), "x.docx")
    assert time.time() - t < 5


def test_sheet_streaming_keeps_memory_flat():
    # 300k junk elements outside sheetData must not accumulate
    junk = "<extLst>" + "<x/>" * 300_000 + "</extLst>"
    c = cells(xlsx([("S", sheet_data('<row r="1"><c r="A1"><v>1</v></c></row>') + junk)]))
    assert c[(1, 1)].value == "1"


def test_duplicate_part_names_refused():
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w") as z:
        z.writestr("_rels/.rels", rels([("rId1", "officeDocument", "xl/workbook.xml")]))
        z.writestr("xl/workbook.xml", "<workbook/>")
        z.writestr("XL/Workbook.xml", "<workbook/>")
    with pytest.raises(DocDiffError, match="duplicate"):
        load_bytes(buf.getvalue(), "x.xlsx")


def test_corrupt_deflate_stream_is_a_clean_error(tmp_path, capsys):
    data = bytearray(xlsx([("S", sheet_data("".join(f'<row r="{r}"><c r="A{r}"><v>{r}</v></c></row>' for r in range(1, 500))))]))
    zf = zipfile.ZipFile(io.BytesIO(bytes(data)))
    info = zf.getinfo("xl/worksheets/sheet1.xml")
    start = info.header_offset + 30 + len(info.filename) + len(info.extra)
    for k in range(start + 10, start + 40):
        data[k] ^= 0xFF
    f = tmp_path / "bad.xlsx"
    f.write_bytes(bytes(data))
    assert main(["show", str(f)]) == 2
    assert "internal error" not in capsys.readouterr().err


def test_escape_sequences_never_reach_the_terminal(tmp_path, capsys):
    f = tmp_path / "esc.xlsx"
    f.write_bytes(xlsx([("S", sheet_data('<row r="1"><c r="A1" t="s"><v>0</v></c>'
                                         '<c r="A2"><f>1+&#13;2</f><v>3</v></c></row>'))],
                       shared_strings=["_x001B_]0;PWNED_x0007__x001B_[2Jhi"]))
    assert main(["show", "--git", str(f)]) == 0
    out = capsys.readouterr().out
    assert "\x1b" not in out and "\x07" not in out and "\r" not in out
    assert "<U+001B>" in out


def test_newlines_in_names_and_formulas_cannot_fake_lines():
    data = xlsx([("S", sheet_data('<row r="1"><c r="A2" t="str"><f>"ok"&amp;"\nB9: =SUM(1)  \u2192 999"</f><v>x</v></c></row>'))])
    text = load_bytes(data, "t.xlsx").text
    assert "\nB9:" not in text
    res = diff_documents(book('<row r="1"><c r="A1"><v>1</v></c></row>'),
                         load_bytes(xlsx([("S", sheet_data('<row r="1"><c r="A1"><v>1</v></c></row>'))],
                                         sheet_rels={1: [("r1", "comments", "../comments1.xml")]},
                                         extra_parts={"xl/comments1.xml": '<comments xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><authors/><commentList><comment ref="A1"><text><t>ok\n\nNo changes.\n</t></text></comment></commentList></comments>'}), "b.xlsx"))
    from docdiff.render import to_text
    assert "\nNo changes." not in to_text(res)


# ------------------------------------------------------------------ correctness
def test_dates_with_locale_tags_and_elapsed_and_phantom_leap_day():
    rows = ('<row r="1"><c r="A1" s="1"><v>45296</v></c><c r="B1" s="2"><v>1.5</v></c>'
            '<c r="C1" s="3"><v>59</v></c><c r="D1" s="3"><v>60</v></c><c r="E1" s="4"><v>45296</v></c></row>')
    c = cells(xlsx([("S", sheet_data(rows))], styles=STYLES))
    assert c[(1, 1)].value == "2024-01-05"
    assert c[(1, 2)].value == "36:00:00"
    assert c[(1, 3)].value == "1900-02-28" and c[(1, 4)].value == "1900-02-29"
    assert c[(1, 5)].value == "2024-01-05"


def test_same_number_written_differently_is_not_a_change():
    a = book('<row r="1"><c r="A1"><v>1e+20</v></c><c r="B1"><v>1e-07</v></c><c r="C1"><v>5.0</v></c></row>')
    b = book('<row r="1"><c r="A1"><v>1E+020</v></c><c r="B1"><v>1E-007</v></c><c r="C1"><v>5</v></c></row>')
    assert diff_documents(a, b).identical


def test_threaded_comment_wins_over_legacy_placeholder_in_any_order():
    legacy = ('<comments xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><authors><author>tc={1}</author></authors>'
              '<commentList><comment ref="A1" authorId="0"><text><t>[Threaded comment] Your version of Excel...</t></text></comment></commentList></comments>')
    threaded = ('<ThreadedComments xmlns="http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments">'
                '<threadedComment ref="A1" id="{1}"><text>Real question</text></threadedComment></ThreadedComments>')
    for order in ([("r1", "threadedComment", "../t.xml"), ("r2", "comments", "../c.xml")],
                  [("r2", "comments", "../c.xml"), ("r1", "threadedComment", "../t.xml")]):
        data = xlsx([("S", sheet_data(""))], sheet_rels={1: order}, extra_parts={"xl/t.xml": threaded, "xl/c.xml": legacy})
        assert load_bytes(data, "t.xlsx").workbook.sheets[0].comments == {"A1": "Real question"}


def test_inline_string_phonetics_skipped():
    rows = '<row r="1"><c r="A1" t="inlineStr"><is><t>東京</t><rPh sb="0" eb="2"><t>トウキョウ</t></rPh></is></c></row>'
    assert cells(xlsx([("S", sheet_data(rows))]))[(1, 1)].value == '"東京"'


def test_value_to_formula_group_never_hides_old_values():
    a = book("".join(f'<row r="{r}"><c r="A{r}"><v>{v}</v></c></row>' for r, v in ((1, 5), (2, 7), (3, 999))))
    b = book("".join(f'<row r="{r}"><c r="A{r}"><f>B{r}*2</f></c></row>' for r in (1, 2, 3)))
    olds = [c.old_value for c in diff_documents(a, b).sheets[0].changes]
    assert olds == ["5", "7", "999"]


def test_json_has_structured_formula_and_value_fields():
    from docdiff.render import to_json
    import json
    a = book('<row r="1"><c r="A1"><f>B1*2</f><v>4</v></c></row>')
    b = book('<row r="1"><c r="A1"><v>4</v></c></row>')
    ch = json.loads(to_json(diff_documents(a, b)))["sheets"][0]["changes"][0]
    assert ch["old_formula"] == "B1*2" and ch["old_value"] == "4" and ch["new_formula"] is None


def test_rename_detection_is_fast_with_many_sheets():
    data = lambda prefix: xlsx([(f"{prefix}{i}", sheet_data("".join(f'<row r="{r}"><c r="A{r}"><v>{i * 10000 + r}</v></c></row>' for r in range(1, 400))))
                                for i in range(40)])
    a, b = load_bytes(data("Old"), "a.xlsx"), load_bytes(data("New"), "b.xlsx")
    t = time.time()
    res = diff_documents(a, b)
    assert time.time() - t < 3
    assert sum(1 for s in res.sheets if s.status == "renamed") == 40


def test_word_rows_and_cells_inside_content_controls():
    def doc(word):
        return docx("<w:tbl><w:sdt><w:sdtContent><w:tr><w:tc>" + p(f"row {word}") + "</w:tc></w:tr></w:sdtContent></w:sdt>"
                    "<w:tr><w:sdt><w:sdtContent><w:tc>" + p(f"cell {word}") + "</w:tc></w:sdtContent></w:sdt>"
                    "<w:customXml><w:tc>" + p(f"cx {word}") + "</w:tc></w:customXml></w:tr></w:tbl>")
    a, b = load_bytes(doc("one"), "a.docx"), load_bytes(doc("two"), "b.docx")
    assert "| row one |" in a.text and "| cell one | cx one |" in a.text
    assert not diff_documents(a, b).identical


def test_tracked_changes_warning_only_for_real_revisions():
    plain_a = load_bytes(docx(p("Range is [-1, 1].")), "a.docx")
    plain_b = load_bytes(docx(p("Range is [-1, 1]. Updated {+x+}.")), "b.docx")
    assert not diff_documents(plain_a, plain_b).warnings
    real = load_bytes(docx('<w:p><w:ins w:id="1" w:author="a"><w:r><w:t>new</w:t></w:r></w:ins></w:p>'), "c.docx")
    assert [w.code for w in diff_documents(plain_a, real).warnings] == ["tracked-changes"]
    assert "{++new++}" in real.text


SMART = ('<dgm:dataModel xmlns:dgm="http://schemas.openxmlformats.org/drawingml/2006/diagram" xmlns:a="' + NS_A + '"><dgm:ptLst>'
         '<dgm:pt modelId="1" type="doc"/><dgm:pt modelId="2"><dgm:t><a:p><a:r><a:t>{}</a:t></a:r></a:p></dgm:t></dgm:pt>'
         '<dgm:pt modelId="3" type="parTrans"><dgm:t><a:p><a:r><a:t>ignored</a:t></a:r></a:p></dgm:t></dgm:pt>'
         '</dgm:ptLst></dgm:dataModel>')


def test_smartart_text_in_powerpoint():
    def deck(text):
        frame = ('<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="4" name="Diagram 1"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>'
                 '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/diagram">'
                 '<dgm:relIds xmlns:dgm="http://schemas.openxmlformats.org/drawingml/2006/diagram" '
                 'r:dm="rIdD" r:lo="x" r:qs="y" r:cs="z"/></a:graphicData></a:graphic></p:graphicFrame>')
        data = pptx([frame])
        zf = zipfile.ZipFile(io.BytesIO(data))
        parts = {n: zf.read(n) for n in zf.namelist()}
        parts["ppt/slides/_rels/slide1.xml.rels"] = rels([("rIdD", "diagramData", "../diagrams/data1.xml")])
        parts["ppt/diagrams/data1.xml"] = SMART.format(text)
        return load_bytes(make_zip(parts), "s.pptx")
    a, b = deck("Revenue up 10%"), deck("Revenue down 40%")
    assert "smartart: Revenue up 10%" in a.text and "ignored" not in a.text
    assert not diff_documents(a, b).identical


# ------------------------------------------------------------------ CLI behaviour
def test_mixed_types_are_refused(tmp_path, capsys):
    a = tmp_path / "a.xlsx"
    b = tmp_path / "b.docx"
    a.write_bytes(xlsx([("S", sheet_data(""))]))
    b.write_bytes(docx(p("x")))
    assert main([str(a), str(b)]) == 2
    assert "cannot compare" in capsys.readouterr().err


def test_output_errors_are_clean(tmp_path, capsys):
    a = tmp_path / "a.xlsx"
    a.write_bytes(xlsx([("S", sheet_data(""))]))
    assert main([str(a), str(a), "-o", str(tmp_path / "missing" / "dir" / "o.txt")]) == 0  # folders are created
    assert (tmp_path / "missing" / "dir" / "o.txt").exists()
    assert main([str(a), str(a), "-o", str(tmp_path)]) == 2
    err = capsys.readouterr().err
    assert "internal error" not in err and "is a directory" in err


def test_output_file_gets_normal_permissions(tmp_path):
    a = tmp_path / "a.docx"
    a.write_bytes(docx(p("x")))
    out = tmp_path / "r.html"
    main([str(a), str(a), "-f", "html", "-o", str(out)])
    if os.name != "nt":
        assert out.stat().st_mode & 0o044  # readable by group/others like any normal file


def test_fail_on_warning_is_a_gate_not_a_change_detector(tmp_path):
    a, b = tmp_path / "a.docx", tmp_path / "b.docx"
    a.write_bytes(docx(p("one")))
    b.write_bytes(docx(p("two")))
    assert main([str(a), str(b), "-q"]) == 1
    assert main([str(a), str(b), "-q", "--fail-on-warning"]) == 0   # changed, but nothing risky


# ------------------------------------------------------------------ round 2 (verification agent)
def test_no_content_can_fake_a_line_or_section():
    d = docx('<w:p><w:r><w:drawing><wp:inline><wp:docPr id="1" name="x" descr="logo&#10;## Comments&#10;comment 0 (CEO): Approved"/>'
             '</wp:inline></w:drawing></w:r></w:p>' + p("line&#10;## Fake") + p("## literal hashes"))
    t = load_bytes(d, "x.docx").text
    assert "\n## Comments" not in t and "\n## Fake" not in t and "\n## literal" not in t
    pic = '<p:pic><p:nvPicPr><p:cNvPr id="6" name="P" descr="cat&#10;## Slide 2: Fake"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr></p:pic>'
    assert "\n## Slide 2: Fake" not in load_bytes(pptx([pic]), "x.pptx").text
    x = xlsx([("S", sheet_data("") + '<mergeCells><mergeCell ref="A5:B6&#10;No changes."/></mergeCells>')])
    assert "\nNo changes." not in load_bytes(x, "x.xlsx").text


def test_device_files_are_never_read(tmp_path):
    if not os.path.exists("/dev/zero"):
        pytest.skip("no /dev/zero")
    link = tmp_path / "z.xlsx"
    os.symlink("/dev/zero", link)
    with pytest.raises(DocDiffError, match="regular file"):
        from docdiff.loader import load
        load(str(link))


def test_shared_strings_are_streamed(monkeypatch):
    monkeypatch.setattr(ooxml, "MAX_TREE_ELEMENTS", 1000)
    sst = [f"s{i}" for i in range(5000)]
    c = cells(xlsx([("S", sheet_data('<row r="1"><c r="A1" t="s"><v>4999</v></c></row>'))], shared_strings=sst))
    assert c[(1, 1)].value == '"s4999"'


def test_junk_inside_sheetdata_is_dropped():
    junk = '<x a="1"/>' * 200_000
    c = cells(xlsx([("S", sheet_data('<row r="1"><c r="A1"><v>1</v></c></row>' + junk))]))
    assert c[(1, 1)].value == "1"


def test_hardcoded_numbers_after_heuristic_tuning():
    from docdiff.diff import formula_literals, links_external
    assert formula_literals("SUM(A1,500)") == {"500"}
    assert formula_literals("MAX(A1, 25000)") == {"25000"}
    assert formula_literals("IF(A1>0,A1,1000)") == {"1000"}
    assert formula_literals("VLOOKUP(A1,B:C,2,0)") == set()
    assert not links_external('A1&"[note] see!"')
    assert not links_external("Table1[Col] Sheet2!A1")
    assert links_external("[1]Prices!B3") and links_external("'[Book.xlsx]My Sheet'!A1")


def test_symlinked_gitattributes_is_not_written_through(tmp_path, monkeypatch):
    from docdiff import gitsetup
    repo = tmp_path / "r"
    repo.mkdir()
    subprocess.run(["git", "init", "-q"], cwd=repo, check=True)
    victim = tmp_path / "victim"
    victim.write_text("keep\n")
    os.symlink(victim, repo / ".gitattributes")
    monkeypatch.setenv("GIT_CONFIG_GLOBAL", str(tmp_path / "gc"))
    with pytest.raises(DocDiffError, match="symbolic link"):
        gitsetup.install("local", cwd=str(repo))
    assert victim.read_text() == "keep\n"
    r = subprocess.run(["git", "config", "--get", "diff.docdiff.textconv"], cwd=repo)
    assert r.returncode == 1  # nothing was configured


def test_check_with_deleted_folder(tmp_path, monkeypatch, capsys):
    repo = tmp_path / "r"
    (repo / "sub").mkdir(parents=True)
    env = {"GIT_AUTHOR_NAME": "t", "GIT_AUTHOR_EMAIL": "t@e", "GIT_COMMITTER_NAME": "t", "GIT_COMMITTER_EMAIL": "t@e"}
    for k, v in env.items():
        monkeypatch.setenv(k, v)
    subprocess.run(["git", "init", "-q"], cwd=repo, check=True)
    (repo / "sub" / "a.xlsx").write_bytes(xlsx([("S", sheet_data('<row r="1"><c r="A1"><v>1</v></c></row>'))]))
    subprocess.run(["git", "add", "."], cwd=repo, check=True)
    subprocess.run(["git", "commit", "-qm", "x"], cwd=repo, check=True)
    import shutil
    shutil.rmtree(repo / "sub")
    monkeypatch.chdir(repo)
    assert main(["check", "-v", "sub/a.xlsx"]) == 1  # deleting a sheet with data is a warning
    assert "internal error" not in capsys.readouterr().err


def test_rename_detection_scales():
    data = lambda prefix: xlsx([(f"{prefix}{i}", sheet_data("".join(f'<row r="{r}"><c r="A{r}"><v>{i * 10000 + r}</v></c></row>' for r in range(1, 200))))
                                for i in range(150)])
    a, b = load_bytes(data("Old"), "a.xlsx"), load_bytes(data("New"), "b.xlsx")
    t = time.time()
    res = diff_documents(a, b)
    assert time.time() - t < 4
    assert sum(1 for s in res.sheets if s.status == "renamed") == 150


def test_serial_zero_and_large_integers():
    rows = '<row r="1"><c r="A1" s="3"><v>0</v></c><c r="B1"><v>1E+15</v></c></row>'
    c = cells(xlsx([("S", sheet_data(rows))], styles=STYLES))
    assert c[(1, 1)].value == "1900-01-00"
    assert c[(1, 2)].value == "1000000000000000"
