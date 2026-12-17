"""End-to-end on real files saved by LibreOffice (see scripts/make_examples.py)."""
import os

import pytest

from docdiff.diff import diff_documents
from docdiff.loader import load

EX = os.path.join(os.path.dirname(__file__), "..", "examples")


def pair(name, ext):
    return load(os.path.join(EX, f"{name}_v1.{ext}")), load(os.path.join(EX, f"{name}_v2.{ext}"))


def test_budget_story():
    res = diff_documents(*pair("budget", "xlsx"))
    codes = {w.code: w.where for w in res.warnings}
    assert codes["formula-overwritten"] == ["Budget!D5"]
    assert codes["new-error"] == ["Budget!E10"]
    assert codes["hardcoded-number"] == ["Budget!D2:D4 (1.1)", "Budget!D6:D9 (1.1)"]
    assert codes["hidden-sheet"] == ["tmp_agent"]
    sheets = {s.name: s for s in res.sheets}
    assert sheets["FX Rates"].status == "renamed" and sheets["FX Rates"].old_name == "Rates"
    refs = [c.ref for c in sheets["Budget"].changes]
    assert refs == ["D2:D4", "B3", "D5", "D6:D9", "E10"]
    # cached values written by LibreOffice are shown
    d5 = next(c for c in sheets["Budget"].changes if c.ref == "D5")
    assert d5.old == "=B5*C5  \u2192 3375" and d5.new == "3375"


def test_contract_story():
    res = diff_documents(*pair("contract", "docx"))
    assert res.stats == {"lines_added": 1, "lines_removed": 0, "lines_changed": 2}
    minus = [t for h in res.hunks for op, t in h.lines if op == "-"]
    assert any("30 days" in t for t in minus)


def test_deck_story():
    res = diff_documents(*pair("deck", "pptx"))
    assert [h.section for h in res.hunks] == ["Slide 2: Revenue"]  # OZ-024


@pytest.mark.parametrize("name,ext", [("budget", "xlsx"), ("contract", "docx"), ("deck", "pptx")])
def test_self_diff_is_identical(name, ext):
    a, _ = pair(name, ext)
    assert diff_documents(a, load(a.name)).identical
