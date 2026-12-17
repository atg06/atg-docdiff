"""OZ-049: data validation + conditional formatting rule diffs."""
import openpyxl
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import PatternFill
from openpyxl.worksheet.datavalidation import DataValidation

from _extras_helpers import extras


def _wb():
    wb = openpyxl.Workbook()
    wb.active.title = "S"
    return wb, wb.active


def _dv(ws, rng, formula, typ="list"):
    dv = DataValidation(type=typ, formula1=formula)
    dv.add(rng)
    ws.add_data_validation(dv)


def test_validation_removed_warns():
    """OZ-049: a removed data validation -> '-' meta line and 'validation-removed' warning."""
    a, wa = _wb()
    _dv(wa, "A1:A9", '"a,b,c"')
    b, _ = _wb()
    r = extras(a, b)
    assert ("-", 'data validation A1:A9: list "a,b,c"') in r.sheets["S"]
    assert ("validation-removed", "S!A1:A9") in r.warnings


def test_validation_added_and_changed_no_warning():
    """OZ-049: added / changed validations are listed but do not warn."""
    a, wa = _wb()
    _dv(wa, "A1:A9", '"a,b"')
    b, wb_ = _wb()
    _dv(wb_, "A1:A9", '"a,b,c"')
    _dv(wb_, "C1", "1", typ="whole")
    r = extras(a, b)
    metas = r.sheets["S"]
    assert ("~", 'data validation A1:A9: list "a,b" \u2192 list "a,b,c"') in metas
    assert any(op == "+" and "C1" in t for op, t in metas)
    assert not r.warnings


def test_conditional_format_added_removed_changed():
    """OZ-049: conditional formatting rules diff per range."""
    red = PatternFill(bgColor="FFFF0000")
    a, wa = _wb()
    wa.conditional_formatting.add("A1:A5", CellIsRule(operator="greaterThan", formula=["5"], fill=red))
    wa.conditional_formatting.add("B1:B5", CellIsRule(operator="lessThan", formula=["0"], fill=red))
    b, wb_ = _wb()
    wb_.conditional_formatting.add("A1:A5", CellIsRule(operator="greaterThan", formula=["10"], fill=red))
    wb_.conditional_formatting.add("C1:C5", CellIsRule(operator="equal", formula=["1"], fill=red))
    metas = extras(a, b).sheets["S"]
    assert ("~", "conditional format A1:A5: cellIs greaterThan 5 \u2192 cellIs greaterThan 10") in metas
    assert ("-", "conditional format B1:B5: cellIs lessThan 0") in metas
    assert ("+", "conditional format C1:C5: cellIs equal 1") in metas
