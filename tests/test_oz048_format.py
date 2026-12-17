"""OZ-048: formatting changes (number format, bold/italic, font colour, fill), opt-in."""
import openpyxl
from openpyxl.styles import Font, PatternFill

from _extras_helpers import extras


def _wb(**kw):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "S"
    ws["A1"] = 5
    ws["B2"] = "x"
    return wb, ws


def test_format_changes_listed_when_enabled():
    """OZ-048: number format, bold, italic, font color, fill are reported with old -> new."""
    a, _ = _wb()
    b, ws = _wb()
    ws["A1"].number_format = "0.00%"
    ws["A1"].font = Font(bold=True, italic=True, color="FFFF0000")
    ws["B2"].fill = PatternFill("solid", fgColor="FFFFFF00")
    r = extras(a, b, formatting=True)
    lines = [t for _op, t in r.sheets["S"]]
    a1 = [t for t in lines if t.startswith("format A1:")][0]
    assert 'number format "General" \u2192 "0.00%"' in a1
    assert "bold off \u2192 on" in a1 and "italic off \u2192 on" in a1
    assert "font color theme:1 \u2192 #FF0000" in a1
    b2 = [t for t in lines if t.startswith("format B2:")][0]
    assert "fill none \u2192 #FFFF00" in b2


def test_format_off_by_default_and_value_only_is_silent():
    """OZ-048: formatting=False reports nothing; identical styles report nothing."""
    a, _ = _wb()
    b, ws = _wb()
    ws["A1"].font = Font(bold=True)
    assert "S" not in extras(a, b).sheets
    c, _ = _wb()
    d, _ = _wb()
    assert not extras(c, d, formatting=True)


def test_format_removed_and_fontcolor_change():
    """OZ-048: removing bold and changing colour are both caught."""
    a, wa = _wb()
    wa["A1"].font = Font(bold=True, color="FF00FF00")
    b, wb_ = _wb()
    wb_["A1"].font = Font(color="FF0000FF")
    lines = [t for _o, t in extras(a, b, formatting=True).sheets["S"]]
    assert any("bold on \u2192 off" in t and "#00FF00 \u2192 #0000FF" in t for t in lines)
