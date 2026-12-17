"""OZ-046: Turkish UI, language detection, JSON lang field, CI report, action input."""
import json
import os
import re
import shutil
import subprocess

import pytest

from builders import docx, p, sheet_data, xlsx

from docdiff import i18n
from docdiff.cli import main
from docdiff.diff import diff_documents
from docdiff.loader import load
from docdiff.render import to_html, to_json, to_markdown, to_text

HERE = os.path.dirname(__file__)
EX = os.path.join(HERE, "..", "examples")
A, B = os.path.join(EX, "budget_v1.xlsx"), os.path.join(EX, "budget_v2.xlsx")
CA, CB = os.path.join(EX, "contract_v1.docx"), os.path.join(EX, "contract_v2.docx")


@pytest.fixture
def res():
    return diff_documents(load(A), load(B))


# --- language detection ------------------------------------------------
def test_detect_priority_cli_over_env():  # OZ-046
    assert i18n.detect_lang("tr", {"DOCDIFF_LANG": "en"}) == "tr"
    assert i18n.detect_lang("en", {"DOCDIFF_LANG": "tr"}) == "en"
    assert i18n.detect_lang("auto", {"DOCDIFF_LANG": "tr"}) == "tr"


def test_detect_docdiff_lang_over_locale_vars():
    assert i18n.detect_lang(None, {"DOCDIFF_LANG": "en", "LANG": "tr_TR.UTF-8"}) == "en"
    assert i18n.detect_lang(None, {"DOCDIFF_LANG": "TR"}) == "tr"


def test_detect_locale_env_order():
    assert i18n.detect_lang(None, {"LANG": "tr_TR.UTF-8"}) == "tr"
    assert i18n.detect_lang(None, {"LC_MESSAGES": "tr_TR.UTF-8", "LANG": "en_US.UTF-8"}) == "tr"
    assert i18n.detect_lang(None, {"LC_ALL": "en_US.UTF-8", "LC_MESSAGES": "tr_TR"}) == "en"
    assert i18n.detect_lang(None, {"LC_ALL": "C", "LANG": "tr_TR.UTF-8"}) == "tr"  # C carries no language
    assert i18n.detect_lang(None, {"LANGUAGE": "tr", "LANG": "de_DE"}) == "tr"  # GNU order: LANGUAGE before LANG


def test_unknown_language_is_english():
    assert i18n.detect_lang("xx", {}) == "en"
    assert i18n.detect_lang(None, {"DOCDIFF_LANG": "klingon"}) == "en"
    assert i18n.detect_lang(None, {"LANG": "de_DE.UTF-8"}) == "en"
    assert i18n.detect_lang(None, {}) == "en"


def test_windows_ui_language(monkeypatch):
    monkeypatch.setattr(i18n, "_is_windows", lambda: True)
    monkeypatch.setattr(i18n, "_windows_lang", lambda: "tr")
    monkeypatch.setattr(i18n.locale, "getlocale", lambda *a: (None, None))
    assert i18n.detect_lang(None, {}) == "tr"
    assert i18n.detect_lang(None, {"DOCDIFF_LANG": "en"}) == "en"
    monkeypatch.setattr(i18n.locale, "getlocale", lambda *a: ("Turkish_Turkey", "1254"))
    monkeypatch.setattr(i18n, "_windows_lang", lambda: "en")
    assert i18n.detect_lang(None, {}) == "tr"


def test_set_get_lang_and_t():
    assert i18n.set_lang("tr") == "tr" and i18n.get_lang() == "tr"
    assert i18n.t("no_changes") == "Değişiklik yok."
    assert i18n.t("nonexistent.key") == "nonexistent.key"
    i18n.set_lang("en")
    assert i18n.t("n.cell", n=1) == "1 cell" and i18n.t("n.cell", n=3) == "3 cells"


# --- rendering -----------------------------------------------------------
def test_text_tr(res):
    i18n.set_lang("tr")
    out = to_text(res)
    for s in ("Uyarılar", "Formül sabit bir değerle ezilmiş", "Hücre artık hata gösteriyor",
              "Formüle yeni sabit sayı gömülmüş", "Sayfa gizlenmiş", "formül→değer", "Özet:",
              "yeniden hesaplandı", "3 hücre, değerler D2 için gösteriliyor", 'Sayfa "Budget"'):
        assert s in out
    for s in ("Warnings", "Summary", "Sheet ", "recalculated", "changed in", "values shown", "warning"):
        assert s not in out
    assert "Değişiklik yok." in to_text(diff_documents(load(A), load(A)))


def test_text_en_unchanged(res):
    i18n.set_lang("en")
    out = to_text(res)
    assert "Warnings" in out and "Formula overwritten with a fixed value" in out and "Summary:" in out


def test_meta_patterns():
    i18n.set_lang("tr")
    assert i18n.meta_text("1 row(s) inserted at 4") == "4. satıra 1 satır eklendi"
    assert i18n.meta_text("2 row(s) deleted at 7").endswith("2 satır silindi")
    assert i18n.meta_text("rows hidden: 3, 5 (+2 more)") == "satırlar gizlendi: 3, 5 (+2 daha)"
    assert i18n.meta_text("something new from the future") == "something new from the future"
    i18n.set_lang("en")
    assert i18n.meta_text("1 row(s) inserted at 4") == "1 row(s) inserted at 4"


def test_unknown_warning_code_keeps_message():
    i18n.set_lang("tr")
    assert i18n.warning_text("never-seen", "Original text") == "Original text"
    assert i18n.warning_text("hidden-sheet", "Sheet is hidden") == "Sayfa gizlenmiş"


def test_markdown_tr(res):
    i18n.set_lang("tr")
    md = to_markdown(res)
    assert "Excel çalışma kitabı" in md and "| Hücre | Değişiklik | Önce | Sonra |" in md
    assert "[!WARNING]" in md and "Sayfa gizlenmiş" in md and "formül→değer" in md
    assert "Sheet" not in md and "Before" not in md


def test_markdown_doc_tr():
    i18n.set_lang("tr")
    md = to_markdown(diff_documents(load(CA), load(CB)), max_lines=3)
    assert "Word belgesi" in md and "Çıktı kısaltıldı" in md


def test_html_tr(res):
    i18n.set_lang("tr")
    h = to_html(res)
    assert "<html lang='tr'>" in h and "Bunları inceleyin" in h and "değişen hücre" in h
    assert "Review these" not in h and "cells changed" not in h
    assert "Content-Security-Policy" in h and h.count("<script") == 1  # OZ-054: only the report's own script
    i18n.set_lang("en")
    assert "Review these" in to_html(res) and "<html lang='en'>" in to_html(res)


def test_json_keys_english_lang_and_summary(res):
    i18n.set_lang("tr")
    d = json.loads(to_json(res))
    assert d["lang"] == "tr" and "Özet" not in d["summary"] and "uyarı" in d["summary"]
    assert d["warnings"][0]["code"] == "formula-overwritten"
    assert d["warnings"][0]["message"] == "Formula overwritten with a fixed value"  # data stays English
    assert {"identical", "summary", "tool", "sheets", "stats"} <= set(d)
    i18n.set_lang("en")
    d = json.loads(to_json(res))
    assert d["lang"] == "en" and "warnings" in d["summary"]


# --- CLI ----------------------------------------------------------------
def test_cli_lang_option_positions(capsys):
    assert main(["--lang", "tr", A, B, "--color", "never"]) == 1
    assert "Özet:" in capsys.readouterr().out
    assert main(["diff", A, B, "--color", "never", "--lang=tr"]) == 1
    assert "Özet:" in capsys.readouterr().out
    assert main([A, B, "--color", "never", "--lang", "en"]) == 1
    assert "Summary:" in capsys.readouterr().out


def test_cli_env_lang(monkeypatch, capsys):
    monkeypatch.setenv("DOCDIFF_LANG", "tr")
    main([A, B, "--color", "never"])
    assert "Özet:" in capsys.readouterr().out
    monkeypatch.setenv("DOCDIFF_LANG", "tr")
    main(["--lang", "en", A, B, "--color", "never"])  # flag beats env
    assert "Summary:" in capsys.readouterr().out


def test_cli_errors_tr(capsys, tmp_path):
    assert main(["--lang", "tr", str(tmp_path / "x.docx"), CB]) == 2
    err = capsys.readouterr().err
    assert err.startswith("docdiff: hata:")
    assert main(["--lang", "tr", A, CB]) == 2
    err = capsys.readouterr().err
    assert "karşılaştırılamaz" in err and "cannot compare" not in err
    assert main(["--lang", "tr", A, B, "-f", "md", "--open", "-q"]) in (0, 1)
    assert "--open yalnızca" in capsys.readouterr().err
    assert main(["--lang", "en", A, CB]) == 2
    assert "docdiff: error: cannot compare" in capsys.readouterr().err


def test_invalid_lang_flag_rejected():
    with pytest.raises(SystemExit):
        main(["--lang", "de", A, B])


# --- CI report ---------------------------------------------------------------
def _git(cwd, *a):
    subprocess.run(["git", *a], cwd=cwd, check=True, stdout=subprocess.PIPE, stderr=subprocess.PIPE)


@pytest.mark.skipif(shutil.which("git") is None, reason="git needed")
def test_ci_report_tr(tmp_path):
    from docdiff import ci
    _git(tmp_path, "init", "-q", "-b", "main")
    _git(tmp_path, "config", "user.email", "t@t")
    _git(tmp_path, "config", "user.name", "t")
    _git(tmp_path, "config", "commit.gpgsign", "false")
    shutil.copy(CA, tmp_path / "c.docx")
    _git(tmp_path, "add", ".")
    _git(tmp_path, "commit", "-qm", "base")
    shutil.copy(CB, tmp_path / "c.docx")
    shutil.copy(A, tmp_path / "n.xlsx")
    _git(tmp_path, "add", ".")
    _git(tmp_path, "commit", "-qm", "change")
    i18n.set_lang("tr")
    report, results, errors = ci.build_report("HEAD~1", "HEAD", str(tmp_path))
    assert "Office dosya değişiklikleri — 2 dosya" in report
    assert "n.xlsx (yeni dosya)" in report and "atg-docdiff" in report and "ile oluşturuldu" in report
    assert "Office file changes" not in report and "Generated by" not in report
    _git(tmp_path, "rm", "-q", "c.docx", "n.xlsx")
    _git(tmp_path, "commit", "-qm", "rm")
    report, _, _ = ci.build_report("HEAD", "HEAD", str(tmp_path))
    assert "Excel, Word veya PowerPoint değişikliği yok" in report
    i18n.set_lang("en")
    report, _, _ = ci.build_report("HEAD", "HEAD", str(tmp_path))
    assert "No Excel, Word or PowerPoint changes" in report


def test_ci_caution_tr(tmp_path, monkeypatch):
    from docdiff import ci
    i18n.set_lang("tr")
    monkeypatch.setattr(ci, "ensure_rev", lambda *a: None)
    monkeypatch.setattr(ci, "_git", lambda *a, **k: subprocess.CompletedProcess([], 1, b"", b""))
    monkeypatch.setattr(ci, "changed_files", lambda *a: [ci.FileChange("M", "bad.docx", "bad.docx")])
    (tmp_path / "bad.docx").write_bytes(b"not a zip")
    monkeypatch.setattr(ci, "read_blob", lambda rev, path, cwd: b"not a zip")
    report, _, errors = ci.build_report("a", None, str(tmp_path))
    assert "> [!CAUTION]" in report and "okunamadı" in report
    assert "zip paketi değil" in report and "[!CAUTION]" in report


# --- action.yml -----------------------------------------------------------------
def test_action_lang_input():
    text = open(os.path.join(HERE, "..", "action.yml"), encoding="utf-8").read()
    assert re.search(r"^  lang:\n(?:    .*\n)*?    default: \"en\"", text, re.M)
    assert "IN_LANG: ${{ inputs.lang }}" in text
    run = text.split("      run: |", 2)[-1]
    assert "${{" not in run  # never interpolate inputs into the script
    assert '--lang "$lang"' in run
