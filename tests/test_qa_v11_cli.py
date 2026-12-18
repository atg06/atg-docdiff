"""QA v1.1 findings: option-first shortcut, HTML counters, version, exe commands, Turkish CLI texts."""
import os
import re
import subprocess
import sys
from html.parser import HTMLParser

import pytest

from docdiff import __version__, gitsetup, i18n
from docdiff.cli import main
from docdiff.diff import diff_documents
from docdiff.loader import load
from docdiff.render import to_html, to_text

HERE = os.path.dirname(__file__)
EX = os.path.join(HERE, "..", "examples")
A, B = os.path.join(EX, "budget_v1.xlsx"), os.path.join(EX, "budget_v2.xlsx")
CA, CB = os.path.join(EX, "contract_v1.docx"), os.path.join(EX, "contract_v2.docx")


# --- 1. `docdiff -q OLD NEW` (OZ-046) -----------------------------------
def test_option_first_shortcut(capsys):
    assert main(["-q", A, B]) == 1
    assert capsys.readouterr().out == ""
    assert main(["-f", "json", A, B]) == 1
    assert '"kind"' in capsys.readouterr().out or capsys.readouterr().out == ""
    assert main(["--lang", "tr", "-q", A, B]) == 1
    assert main(["-q", A, A]) == 0


def test_shortcut_keeps_other_forms(capsys):
    with pytest.raises(SystemExit) as e:
        main(["--version"])
    assert e.value.code == 0
    assert __version__ in capsys.readouterr().out
    with pytest.raises(SystemExit) as e:
        main(["--help"])
    assert e.value.code == 0
    assert "diff" in capsys.readouterr().out
    assert main(["--lang", "tr", "show", CA]) == 0
    assert capsys.readouterr().out.strip()
    assert main(["--lang=tr", A, B, "-q"]) == 1


# --- 2. HTML counters (OZ-054) ------------------------------------------
class _Count(HTMLParser):
    def __init__(self):
        super().__init__()
        self.k = 0
        self.by = {}
        self.buttons = {}
        self._btn = None
        self._text = ""

    def handle_starttag(self, tag, attrs):
        a = dict(attrs)
        if "data-k" in a:
            self.k += 1
            self.by[a["data-k"]] = self.by.get(a["data-k"], 0) + 1
        if tag == "button" and "data-f" in a:
            self._btn, self._text = a["data-f"], ""

    def handle_data(self, data):
        if self._btn:
            self._text += data

    def handle_endtag(self, tag):
        if tag == "button" and self._btn:
            m = re.search(r"\((\d+)\)\s*$", self._text)
            self.buttons[self._btn] = int(m[1])
            self._btn = None


def _check_counts(page):
    c = _Count()
    c.feed(page)
    assert c.buttons["all"] == c.k
    for k, n in c.by.items():
        if k in c.buttons:
            assert c.buttons[k] == n
    return c


def test_html_counters_match_items_xlsx():
    from builders import sheet_data, xlsx
    # many cells + workbook-level meta so several [data-k] items share one kind
    res = diff_documents(load(A), load(B), formatting=True)
    c = _check_counts(to_html(res))
    assert c.k > 0


def test_html_counters_match_items_docx():
    res = diff_documents(load(CA), load(CB))
    c = _check_counts(to_html(res))
    assert c.by.get("ctx", 0) == 0 or c.buttons["all"] == c.k  # context lines count in "All"


def test_html_counters_meta_per_item():
    from docdiff.render import to_html as th
    res = diff_documents(load(A), load(B), formatting=True)
    res.workbook_meta = [("+", "x one"), ("+", "x two"), ("-", "x three")]
    c = _check_counts(th(res))
    assert c.by["meta"] >= 3 and c.buttons["meta"] == c.by["meta"]


def test_html_counters_browser():
    pw = pytest.importorskip("playwright.sync_api")
    res = diff_documents(load(A), load(B), formatting=True)
    path = os.path.join(os.environ.get("TMPDIR", "/tmp"), "docdiff_qa_counts.html")
    with open(path, "w", encoding="utf-8") as fh:
        fh.write(to_html(res))
    with pw.sync_playwright() as p:
        try:
            b = p.chromium.launch(args=["--no-sandbox"])
        except Exception:
            pytest.skip("no browser")
        pg = b.new_page()
        pg.goto("file://" + path)
        vis = "[...document.querySelectorAll('[data-k]')].filter(e=>!e.hidden).length"
        for btn in pg.query_selector_all("#bar [data-f]"):
            label = btn.inner_text()
            btn.click()
            n = int(re.search(r"\((\d+)\)", label)[1])
            assert pg.evaluate(vis) == n
            assert str(n) in pg.inner_text("#cnt")
        b.close()


# --- 3. version (K-025) ---------------------------------------------------
def test_version_110():
    assert __version__ == "1.1.0"
    toml = open(os.path.join(HERE, "..", "pyproject.toml"), encoding="utf-8").read()
    assert re.search(r'^version = "1\.1\.0"', toml, re.M)


# --- 4. PyInstaller exe (OZ-058) -------------------------------------------
def test_frozen_commands(monkeypatch):
    monkeypatch.setattr(sys, "frozen", True, raising=False)
    monkeypatch.setattr(sys, "executable", "C:\\Tools\\docdiff.exe")
    assert gitsetup.python_command() == "'C:/Tools/docdiff.exe'"
    assert "-m docdiff" not in gitsetup.textconv_command()
    assert gitsetup.textconv_command().startswith("'C:/Tools/docdiff.exe' show --git")
    assert "-m docdiff" not in gitsetup.difftool_command()
    assert gitsetup.difftool_command().startswith("'C:/Tools/docdiff.exe' diff ")


def test_unfrozen_commands(monkeypatch):
    monkeypatch.delattr(sys, "frozen", raising=False)
    assert gitsetup.python_command().endswith("-m docdiff")


# --- 5. Turkish CLI texts (OZ-046) -----------------------------------------
def test_argparse_turkish(capsys):
    assert main(["--lang", "tr"]) == 0
    out = capsys.readouterr().out
    assert "kullanım:" in out and "usage:" not in out and "positional arguments" not in out
    with pytest.raises(SystemExit) as e:
        main(["--lang", "tr", "diff", "--help"])
    out = capsys.readouterr().out
    assert e.value.code == 0
    assert "kullanım:" in out and "seçenekler:" in out
    assert "bu yardım iletisini göster ve çık" in out
    assert "show this help" not in out and "write to this file" not in out
    with pytest.raises(SystemExit) as e:
        main(["--lang", "tr", "diff"])
    assert e.value.code == 2
    err = capsys.readouterr().err
    assert "şu bağımsız değişkenler gerekli" in err and "required" not in err
    with pytest.raises(SystemExit):
        main(["--lang", "tr", "diff", "-f", "pdf", A, B])
    assert "geçersiz seçim" in capsys.readouterr().err


def test_argparse_english_and_restored(capsys):
    import argparse
    orig = argparse._
    with pytest.raises(SystemExit):
        main(["--lang", "en", "diff"])
    assert "the following arguments are required" in capsys.readouterr().err
    with pytest.raises(SystemExit):
        main(["--lang", "tr", "diff"])
    capsys.readouterr()
    assert argparse._ is orig


def test_oserror_turkish(capsys, tmp_path):
    assert main(["--lang", "tr", "show", str(tmp_path / "yok.xlsx")]) == 2
    err = capsys.readouterr().err
    missing = "Sistem belirtilen dosyayı bulamıyor" if sys.platform == "win32" else "Böyle bir dosya veya klasör yok"
    assert missing in err and "No such file" not in err and "cannot find" not in err
    assert main(["--lang", "tr", "show", str(tmp_path)]) == 2
    assert "normal dosya değil" in capsys.readouterr().err
    assert main(["--lang", "tr", "diff", A, B, "-o", str(tmp_path)]) == 2
    assert "klasör" in capsys.readouterr().err
    i18n.set_lang("tr")
    assert "Erişim reddedildi" in i18n.error_text("x.xlsx: Permission denied")
    assert "yazılamadı" in i18n.error_text("cannot write o.html: Permission denied")
    i18n.set_lang("en")
    assert i18n.error_text("x: Permission denied") == "x: Permission denied"


def test_mcp_errors_turkish():
    i18n.set_lang("tr")
    for src, want in [("/x/a.xlsx is not inside a git repository", "git deposunun içinde değil"),
                      ("/x/a.xlsx: no existing folder to run git in", "mevcut bir klasör yok"),
                      ("invalid revision", "geçersiz revizyon"),
                      ("format must be text, markdown or json", "format değeri"),
                      ("'path' must be a non-empty string", "boş olmayan")]:
        assert want in i18n.error_text(src)


def test_impact_no_repeated_heading():
    res = diff_documents(load(A), load(B))
    if not res.impacts:
        pytest.skip("example has no impact")
    for lang, head in (("en", "Impact"), ("tr", "Etki")):
        i18n.set_lang(lang)
        out = to_text(res, color=False, max_lines=0)
        assert head in out
        assert f"{head}:" not in out
    i18n.set_lang("en")


def test_language_env_var():
    d = i18n.detect_lang
    assert d(None, {"LANGUAGE": "tr:en"}) == "tr"
    assert d(None, {"LANGUAGE": "en:tr"}) == "en"
    assert d(None, {"LANGUAGE": "de:tr"}) == "tr"
    assert d(None, {"LC_ALL": "en_US.UTF-8", "LANGUAGE": "tr"}) == "en"
    assert d(None, {"LC_MESSAGES": "tr_TR.UTF-8", "LANGUAGE": "en"}) == "tr"
    assert d(None, {"LANGUAGE": "en", "LANG": "tr_TR.UTF-8"}) == "en"
    assert d(None, {"LANGUAGE": "tr", "LANG": "en_US.UTF-8"}) == "tr"
    assert d(None, {"DOCDIFF_LANG": "en", "LANGUAGE": "tr"}) == "en"
