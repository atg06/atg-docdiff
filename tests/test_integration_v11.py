"""v1.1 phase 2: extras wired into the diff, impacts/meta rendering (en+tr), CLI/MCP flags, gitsetup in
Turkish and the interactive HTML report (OZ-054)."""
import base64
import hashlib
import io
import json
import re
import subprocess

import openpyxl
import pytest
from openpyxl.styles import Font
from openpyxl.worksheet.datavalidation import DataValidation

from builders import docx, make_zip, p, pptx, sheet_data, xlsx
from _extras_helpers import save
from docdiff import gitsetup, i18n, mcp
from docdiff.cli import main
from docdiff.diff import diff_documents
from docdiff.loader import load_bytes
from docdiff.render import to_html, to_json, to_json_obj, to_markdown, to_text


# ---------------------------------------------------------------- helpers
def _wb(validation=True, bold=False, value=5):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "S"
    ws["A1"] = value
    ws["B2"] = "x"
    if validation:
        dv = DataValidation(type="list", formula1='"a,b"')
        ws.add_data_validation(dv)
        dv.add("C1:C9")
    if bold:
        ws["A1"].font = Font(bold=True)
    return wb


def _pair(**kw_new):
    return load_bytes(save(_wb()), "a.xlsx"), load_bytes(save(_wb(**kw_new)), "b.xlsx")


def _num(a, v):
    return f'<c r="{a}"><v>{v}</v></c>'


def _fml(a, f, v=0):
    return f'<c r="{a}"><f>{f}</f><v>{v}</v></c>'


def _row(r, *cells):
    return f'<row r="{r}">' + "".join(cells) + "</row>"


def _impact_pair():
    def book(b3):
        return load_bytes(xlsx([("S", sheet_data(
            _row(3, _num("B3", b3)) + _row(4, _fml("D3", "B3*2", 2)) + _row(5, _fml("D10", "D3+1", 3))))]), "b.xlsx")
    return book(1), book(2)


def _with_part(data: bytes, name: str, blob: bytes) -> bytes:
    import zipfile
    z = zipfile.ZipFile(io.BytesIO(data))
    parts = {n: z.read(n) for n in z.namelist()}
    parts[name] = blob
    return make_zip(parts)


# ---------------------------------------------------------------- 1. extras visible
def test_validation_removed_is_meta_and_warning_en_tr():
    """OZ-049: the removed rule shows up as a meta line and a 'validation-removed' warning."""
    a, b = _pair(validation=False)
    res = diff_documents(a, b)
    sd = res.sheets[0]
    assert any("data validation C1:C9" in tx for _op, tx in sd.meta)
    assert [w.code for w in res.warnings] == ["validation-removed"]
    assert "Data validation rule was removed" in to_text(res)
    i18n.set_lang("tr")
    tr = to_text(res)
    assert "veri doğrulama C1:C9" in tr and "Veri doğrulama kuralı kaldırılmış" in tr
    assert "data validation" not in tr


def test_formatting_is_opt_in_in_api_and_cli(tmp_path, capsys):
    """OZ-048: default off; --formatting turns it on in diff, check-less cli and shows tr labels."""
    pa, pb = tmp_path / "a.xlsx", tmp_path / "b.xlsx"
    pa.write_bytes(save(_wb()))
    pb.write_bytes(save(_wb(bold=True)))
    off = diff_documents(load_bytes(pa.read_bytes(), "a"), load_bytes(pb.read_bytes(), "b"))
    assert off.identical
    on = diff_documents(load_bytes(pa.read_bytes(), "a"), load_bytes(pb.read_bytes(), "b"), formatting=True)
    assert not on.identical and any(tx.startswith("format A1:") for _o, tx in on.sheets[0].meta)
    assert main(["diff", str(pa), str(pb), "--color", "never"]) == 0
    capsys.readouterr()
    assert main(["diff", str(pa), str(pb), "--color", "never", "--formatting"]) == 1
    assert "format A1: bold off \u2192 on" in capsys.readouterr().out
    assert main(["diff", str(pa), str(pb), "--color", "never", "--formatting", "--lang", "tr"]) == 1
    assert "biçim A1: kalın kapalı \u2192 açık" in capsys.readouterr().out


def test_formatting_flag_exists_on_ci_and_check():
    from docdiff.cli import build_parser
    for sub, extra in (("ci", ["--base", "x"]), ("check", ["f.xlsx"]), ("diff", ["a", "b"])):
        assert build_parser().parse_args([sub, *extra, "--formatting"]).formatting is True
        assert build_parser().parse_args([sub, *extra]).formatting is False


# ---------------------------------------------------------------- 1b. macros in docm / pptm
@pytest.mark.parametrize("kind,part", [("docm", "word/vbaProject.bin"), ("pptm", "ppt/vbaProject.bin")])
def test_macro_warning_for_docm_and_pptm(kind, part):
    """OZ-051: added macro project -> workbook_meta line + 'macros-changed' warning; shown en and tr."""
    base = docx(p("hello")) if kind == "docm" else pptx([""])
    old = load_bytes(base, f"a.{kind}")
    new = load_bytes(_with_part(base, part, b"FAKEVBA" * 10), f"b.{kind}")
    res = diff_documents(old, new)
    assert not res.identical          # a macro-only change is a change
    assert [w.code for w in res.warnings] == ["macros-changed"] and res.warnings[0].where == [part]
    assert res.workbook_meta[0][0] == "+" and "macro project added" in res.workbook_meta[0][1]
    assert "Macros were added or changed" in to_text(res) and "macro project added" in to_text(res)
    assert json.loads(to_json(res))["workbook_meta"][0][0] == "+"
    i18n.set_lang("tr")
    out = to_text(res)
    assert "makro projesi eklendi" in out and "Makrolar eklenmiş veya değişmiş" in out and "70 bayt" in out
    assert "macro project" not in to_markdown(res)
    assert diff_documents(new, load_bytes(_with_part(base, part, b"FAKEVBA" * 10), "c")).identical


# ---------------------------------------------------------------- 2. impacts + meta rendering
def test_impacts_rendered_everywhere_en_and_tr():
    """OZ-055: 'Impact: B3 -> D3 (..)' in text/md/html/json, translated in tr."""
    res = diff_documents(*_impact_pair())
    assert res.impacts and res.impacts[0].direct == ["S!D3"]
    en = to_text(res)
    assert "Impact" in en and "B3 \u2192 D3; then: D10" in en
    assert "#### Impact" in to_markdown(res) and "B3 \u2192 D3" in to_markdown(res)
    assert "<summary>Impact" in to_html(res)
    assert json.loads(to_json(res))["impacts"][0]["direct"] == ["S!D3"]
    i18n.set_lang("tr")
    tr = to_text(res)
    assert "Etki" in tr and "B3 \u2192 D3; ardından: D10" in tr and "then" not in tr
    assert "#### Etki" in to_markdown(res) and "<summary>Etki" in to_html(res)


def test_long_impact_lists_are_shortened():
    """OZ-055: more than 6 dependents -> '(+N)'; more than 15 sources -> 'more' line unless --max-lines 0."""
    n = 30
    def book(v):
        rows = "".join(_row(i, _num(f"A{i}", v), _fml(f"B{i}", f"A{i}*2"), *[_fml(f"{c}{i}", f"A{i}+1") for c in "CDEFGHI"]) for i in range(1, n + 1))
        return load_bytes(xlsx([("S", sheet_data(rows))]), "x.xlsx")
    res = diff_documents(book(1), book(2))
    text = to_text(res)
    assert "(+" in text and "more changed cell(s) with impact" in text
    full = to_text(res, max_lines=0)
    assert "more changed cell(s) with impact" not in full


def test_meta_patterns_translated():
    """OZ-047/048/049/050/051 meta lines have Turkish forms; unknown lines stay as they are."""
    i18n.set_lang("tr")
    f = i18n.meta_text
    assert f("2 column(s) inserted at D") == "D sütununa 2 sütun eklendi"
    assert f("3 column(s) deleted at B") == "B sütunundan 3 sütun silindi"
    assert f('format C3: number format "General" \u2192 "0.00", italic off \u2192 on, fill none \u2192 #FFFF00') == \
        'biçim C3: sayı biçimi "General" \u2192 "0.00", eğik kapalı \u2192 açık, dolgu none \u2192 #FFFF00'
    assert f("data validation A1:A9: list a") == "veri doğrulama A1:A9: list a"
    assert f("conditional format A1:A9: cellIs") == "koşullu biçim A1:A9: cellIs"
    assert f("chart 'Gelir': series 'Q1' range S!B1:B9 \u2192 B1:B12") == "grafik 'Gelir': seri 'Q1' aralık S!B1:B9 \u2192 B1:B12"
    assert f("chart #1 removed (bar, 2 series)") == "grafik #1 silindi (bar, 2 seri)"
    assert f("macro project removed (xl/vbaProject.bin, 5 bytes, sha256 ab)") == \
        "makro projesi silindi (xl/vbaProject.bin, 5 bayt, sha256 ab)"
    assert f("something unknown") == "something unknown"


# ---------------------------------------------------------------- 3. MCP + gitsetup
def test_mcp_formatting_and_lang_arguments(tmp_path):
    pa, pb = tmp_path / "a.xlsx", tmp_path / "b.xlsx"
    pa.write_bytes(save(_wb()))
    pb.write_bytes(save(_wb(bold=True)))
    args = {"old": str(pa), "new": str(pb)}
    assert "format A1" not in mcp.call_tool("office_diff", args)
    assert "format A1: bold off \u2192 on" in mcp.call_tool("office_diff", {**args, "formatting": True})
    assert "biçim A1: kalın kapalı \u2192 açık" in mcp.call_tool("office_diff", {**args, "formatting": True, "lang": "tr"})
    assert "Excel çalışma kitabı" in mcp.call_tool("office_diff", {**args, "formatting": True, "lang": "tr"})
    # the argument never leaks into the next call (server language stays untouched)
    assert "Excel workbook" in mcp.call_tool("office_diff", {**args, "formatting": True})
    with pytest.raises(Exception):
        mcp.call_tool("office_diff", {**args, "lang": "de"})
    with pytest.raises(Exception):
        mcp.call_tool("office_diff", {**args, "formatting": "yes"})
    props = {t["name"]: t["inputSchema"]["properties"] for t in mcp.TOOLS}
    assert all("lang" in v for v in props.values()) and "formatting" in props["office_diff"]


def test_mcp_error_text_follows_lang(tmp_path):
    res = mcp.handle({"jsonrpc": "2.0", "id": 1, "method": "tools/call", "params": {
        "name": "office_read", "arguments": {"path": str(tmp_path / "nope.xlsx"), "lang": "tr"}}})
    assert res["result"]["isError"] and res["result"]["content"][0]["text"].startswith("Hata: ")


def test_gitsetup_output_in_turkish(tmp_path):
    subprocess.run(["git", "init", "-q", str(tmp_path)], check=True)
    i18n.set_lang("tr")
    out = "\n".join(gitsetup.install("local", cwd=str(tmp_path)))
    assert "ayarlandı: diff.docdiff.textconv" in out and "güncellendi:" in out and "set diff" not in out
    assert "zaten güncel:" in "\n".join(gitsetup.install("local", cwd=str(tmp_path)))
    st = "\n".join(gitsetup.status(cwd=str(tmp_path)))
    assert "yerel öznitelikleri" in st and "yönetilen blok var" in st
    assert "temizlendi:" in "\n".join(gitsetup.uninstall("local", cwd=str(tmp_path)))
    assert "kaldırılacak bir şey yok" in "\n".join(gitsetup.uninstall("local", cwd=str(tmp_path)))
    i18n.set_lang("en")
    assert "nothing to remove" in "\n".join(gitsetup.uninstall("local", cwd=str(tmp_path)))


# ---------------------------------------------------------------- 4. OZ-054 interactive report
def _script_and_csp(page):
    scripts = re.findall(r"<script[^>]*>(.*?)</script>", page, re.S)
    csp = re.search(r"Content-Security-Policy' content=\"([^\"]*)\"", page).group(1)
    return scripts, csp


def test_html_csp_hash_matches_the_only_script():
    """OZ-054: script-src allows exactly the sha256 of the report's own inline script; nothing external."""
    page = to_html(diff_documents(*_impact_pair()))
    scripts, csp = _script_and_csp(page)
    assert len(scripts) == 1
    digest = base64.b64encode(hashlib.sha256(scripts[0].encode("utf-8")).digest()).decode()
    assert f"script-src 'sha256-{digest}'" in csp
    assert csp.startswith("default-src 'none'") and "unsafe-inline'" in csp
    assert "script-src 'unsafe" not in csp and "unsafe-eval" not in csp
    assert not re.search(r"(src|href)=['\"]?(https?:)?//", page) and "<link" not in page and "<img" not in page
    for bad in ("innerHTML", "eval(", "fetch(", "XMLHttpRequest", "document.write"):
        assert bad not in scripts[0]


def test_html_has_filter_search_and_collapse_elements():
    page = to_html(diff_documents(*_impact_pair()))
    assert "id='bar'" in page and "role='toolbar'" in page and "hidden>" in page.split("id='bar'")[1][:60]
    assert "data-f='all'" in page and "data-f='value'" in page and "data-f='impact'" in page
    assert "id='q' type='search'" in page and "id='xa'" in page and "id='ca'" in page
    assert page.count("<details open>") >= 2 and "data-k='value'" in page
    tr = (i18n.set_lang("tr"), to_html(diff_documents(*_impact_pair())))[1]
    assert "placeholder='Ara\u2026'" in tr and "Tümünü aç" in tr and "Tümü (" in tr and "Search" not in tr


def test_html_complete_without_javascript():
    """OZ-054: strip the script: every change is still in the page, sections are open, toolbar is the only hidden part."""
    res = diff_documents(*_impact_pair())
    page = to_html(res)
    nojs = re.sub(r"<script.*?</script>", "", page, flags=re.S)
    assert "<script" not in nojs
    assert "<td class='mono'>B3</td>" in nojs and "<summary>Impact" in nojs and "B3 \u2192 D3" in nojs
    assert "<details open>" in nojs
    hidden = re.findall(r"<[^>]*\bhidden\b[^>]*>", nojs)
    assert hidden and all(("id='bar'" in h or "id='none'" in h) for h in hidden)   # only toolbar + empty-state


def test_html_text_documents_get_line_filters():
    a = load_bytes(docx(p("one") + p("two")), "a.docx")
    b = load_bytes(docx(p("one") + p("three") + p("four")), "b.docx")
    page = to_html(diff_documents(a, b))
    assert "data-f='add'" in page and "data-f='del'" in page and "data-k='ctx'" in page
    scripts, csp = _script_and_csp(page)
    assert len(scripts) == 1 and "sha256-" in csp


def test_html_without_changes_has_no_script():
    a, _ = _impact_pair()
    page = to_html(diff_documents(a, a))
    assert "<script" not in page and "script-src" not in page


def test_html_evil_names_are_still_escaped():
    wb = xlsx([("&lt;img src=x onerror=alert(1)&gt;", sheet_data(_row(1, _num("A1", 1))))])
    wb2 = xlsx([("&lt;img src=x onerror=alert(1)&gt;", sheet_data(_row(1, _num("A1", 2))))])
    page = to_html(diff_documents(load_bytes(wb, "a.xlsx"), load_bytes(wb2, "b.xlsx")))
    assert "<img" not in page and "&lt;img" in page
