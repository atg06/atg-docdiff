import json
import os
import subprocess
import sys

from builders import docx, p, sheet_data, xlsx

from docdiff.cli import main
from docdiff.diff import diff_documents
from docdiff.loader import load_bytes
from docdiff.render import md_escape, to_html, to_json, to_markdown, to_text

EVIL = '<script>alert(1)</script> @octocat | `x` ![img](http://e/x.png)'


def _book(val):
    return load_bytes(xlsx([("S", sheet_data(f'<row r="1"><c r="A1" t="inlineStr"><is><t>{val}</t></is></c></row>'))]), "x.xlsx")


def _evil_pair():
    from html import escape
    return _book("old"), _book(escape(EVIL))


def test_markdown_is_safe_for_github():
    res = diff_documents(*_evil_pair())
    md = to_markdown(res)
    assert "<script>" not in md
    assert "@octocat" not in md
    assert "![img]" not in md
    assert "\\|" in md  # pipes escaped inside table cells


def test_markdown_fence_longer_than_content_backticks():
    a = load_bytes(docx(p("a")), "a.docx")
    b = load_bytes(docx(p("````` code")), "b.docx")
    md = to_markdown(diff_documents(a, b))
    assert "``````diff" in md


def test_html_escapes_everything_and_has_csp():
    page = to_html(diff_documents(*_evil_pair()))
    assert "<script>" not in page
    assert "Content-Security-Policy" in page


def test_json_roundtrip():
    obj = json.loads(to_json(diff_documents(*_evil_pair())))
    assert obj["kind"] == "xlsx" and obj["identical"] is False
    assert obj["tool"]["name"] == "atg-docdiff"


def test_text_without_color_has_no_escape_codes():
    out = to_text(diff_documents(*_evil_pair()), color=False)
    assert "\033[" not in out


def test_md_escape_basic():
    assert md_escape("a|b") == "a\\|b"
    assert md_escape("<b>") == "&lt;b&gt;"
    assert md_escape("hi @all") == "hi &#64;all"


# ---------------------------------------------------------------- CLI
def write(tmp_path, name, data):
    path = tmp_path / name
    path.write_bytes(data)
    return str(path)


def test_cli_exit_codes(tmp_path, capsys):
    a = write(tmp_path, "a.xlsx", xlsx([("S", sheet_data('<row r="1"><c r="A1"><v>1</v></c></row>'))]))
    b = write(tmp_path, "b.xlsx", xlsx([("S", sheet_data('<row r="1"><c r="A1"><v>2</v></c></row>'))]))
    assert main([a, a]) == 0
    assert main([a, b]) == 1
    assert main(["diff", a, b, "--quiet"]) == 1
    assert main([a, str(tmp_path / "missing.xlsx")]) == 2
    assert "error" in capsys.readouterr().err


def test_cli_formats_and_output_file(tmp_path):
    a = write(tmp_path, "a.docx", docx(p("one")))
    b = write(tmp_path, "b.docx", docx(p("two")))
    for fmt in ("text", "md", "json", "html"):
        out = tmp_path / f"r.{fmt}"
        assert main(["diff", a, b, "-f", fmt, "-o", str(out)]) == 1
        assert out.stat().st_size > 50


def test_cli_dev_null_side(tmp_path, capsys):
    b = write(tmp_path, "b.xlsx", xlsx([("S", sheet_data('<row r="1"><c r="A1"><v>1</v></c></row>'))]))
    assert main(["/dev/null", b]) == 1
    assert "added" in capsys.readouterr().out


def test_show_git_mode_never_fails(tmp_path, capsys):
    junk = write(tmp_path, "broken.xlsx", b"definitely not a zip")
    assert main(["show", "--git", junk]) == 0
    out = capsys.readouterr().out
    assert "could not read" in out and "sha256:" in out
    assert main(["show", junk]) == 2


def test_fail_on_warning(tmp_path):
    a = write(tmp_path, "a.xlsx", xlsx([("S", sheet_data('<row r="1"><c r="A1"><f>B1</f><v>1</v></c></row>'))]))
    b = write(tmp_path, "b.xlsx", xlsx([("S", sheet_data('<row r="1"><c r="A1"><v>1</v></c></row>'))]))
    assert main([a, b, "--quiet", "--fail-on-warning"]) == 1


def test_module_entry_point_runs(tmp_path):
    a = write(tmp_path, "a.pptx", b"")
    r = subprocess.run([sys.executable, "-m", "docdiff", "--version"], capture_output=True, text=True)
    assert r.returncode == 0 and "atg-docdiff" in r.stdout
    del a


def test_unicode_output_survives_non_utf8_locale(tmp_path):
    a = write(tmp_path, "a.xlsx", xlsx([("Satış", sheet_data('<row r="1"><c r="A1" t="inlineStr"><is><t>ğüşiöç 漢字</t></is></c></row>'))]))
    env = dict(os.environ, PYTHONIOENCODING="ascii", LC_ALL="C", LANG="C")
    r = subprocess.run([sys.executable, "-m", "docdiff", "show", a], capture_output=True, env=env)
    assert r.returncode == 0
    assert "Satış".encode() in r.stdout


def test_control_and_bidi_characters_are_shown_not_obeyed():
    a = load_bytes(xlsx([("S\u202eX", sheet_data('<row r="1"><c r="A1" t="inlineStr"><is><t>ok</t></is></c></row>'))]), "a\x1b[2J.xlsx")
    b = load_bytes(xlsx([("S\u202eX", sheet_data('<row r="1"><c r="A1" t="inlineStr"><is><t>x\u202etxt.exe</t></is></c></row>'))]), "b.xlsx")
    res = diff_documents(a, b)
    for out in (to_text(res, color=True), to_markdown(res), to_html(res)):
        assert "\x1b[2J" not in out and "\u202e" not in out
        assert "U+202E" in out
    assert md_escape("a\x1bb") == "a&lt;U+001B&gt;b"
