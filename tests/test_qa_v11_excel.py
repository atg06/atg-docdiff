"""QA v1.1 Excel findings: OZ-060 xlsx images, OZ-049/OZ-050 re-save noise, pptx chart type, OZ-047 perf paths."""
import io
import re

import openpyxl
from openpyxl.drawing.image import Image as XI
from openpyxl.worksheet.datavalidation import DataValidation
from PIL import Image

from _extras_helpers import extras, save
from docdiff.diff import diff_workbooks, _count_changes
from docdiff.extras import _norm_ref
from docdiff.formula import max_col_hint, shift_cols
from docdiff.loader import load_bytes
from docdiff.xlsx import Cell, Sheet


def _png(color):
    b = io.BytesIO()
    Image.new("RGB", (40, 40), color).save(b, "PNG")
    b.seek(0)
    return b


def _img_wb(*colors):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "S"
    ws["A1"] = 1
    for i, c in enumerate(colors):
        im = XI(_png(c))
        im.anchor = f"E{2 + i * 5}"
        ws.add_image(im)
    return wb


def test_xlsx_image_content_change_detected():
    """OZ-060: same name/anchor, different bytes -> 'image ... changed #a -> #b' (always on, no --formatting)."""
    r = extras(_img_wb((255, 0, 0)), _img_wb((0, 0, 255)))
    lines = [t for k, t in r.sheets["S"] if t.startswith("image")]
    assert len(lines) == 1 and re.search(r"changed #[0-9a-f]{8} \u2192 #[0-9a-f]{8}", lines[0])


def test_xlsx_image_added_removed_and_same():
    """OZ-060: added / removed pictures are listed, an identical picture is silent."""
    same = extras(_img_wb((1, 2, 3)), _img_wb((1, 2, 3)))
    assert "S" not in same.sheets
    add = extras(_img_wb((1, 2, 3)), _img_wb((1, 2, 3), (9, 9, 9)))
    assert any(k == "+" and "added" in t and "image" in t for k, t in add.sheets["S"])
    rem = extras(_img_wb((1, 2, 3), (9, 9, 9)), _img_wb((1, 2, 3)))
    assert any(k == "-" and "removed" in t and "image" in t for k, t in rem.sheets["S"])


def test_xlsx_image_change_is_a_diff_result():
    """OZ-060: the whole diff is no longer 'No changes'."""
    a, b = save(_img_wb((255, 0, 0))), save(_img_wb((0, 0, 255)))
    res = diff_workbooks(load_bytes(a, "a.xlsx").workbook, load_bytes(b, "b.xlsx").workbook, "a", "b")
    assert not res.identical


def _dv_wb(**kw):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "S"
    dv = DataValidation(**kw)
    dv.add("D1:D5")
    ws.add_data_validation(dv)
    return wb


def test_validation_default_operator_and_formula2_normalised():
    """OZ-049: operator="between" / formula2 "0" written by LibreOffice on a re-save is not a change."""
    a = _dv_wb(type="list", formula1='"a,b,c"')
    b = _dv_wb(type="list", formula1='"a,b,c"', operator="between", formula2="0")
    assert "S" not in extras(a, b).sheets
    c = _dv_wb(type="whole", formula1="1", formula2="9")
    d = _dv_wb(type="whole", formula1="1", formula2="9", operator="between")
    assert "S" not in extras(c, d).sheets
    e = _dv_wb(type="whole", formula1="1", formula2="10", operator="between")
    assert "S" in extras(c, e).sheets   # a real formula2 change still shows


def test_chart_sheet_name_quotes_normalised():
    """OZ-050: 'Data'!$B$1 == Data!$B$1, but names that need quotes keep them."""
    assert _norm_ref("'Data'!$B$1") == "Data!$B$1"
    assert _norm_ref("'My Data'!$B$1") == "'My Data'!$B$1"
    assert _norm_ref("'A1'!$B$1") == "'A1'!$B$1"
    assert _norm_ref("'it''s'!$B$1") == "'it''s'!$B$1"


def _chart_wb(cache):
    from openpyxl.chart import BarChart, Reference
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Data"
    for i in range(1, 5):
        ws.cell(i, 1, i)
    ch = BarChart()
    ch.add_data(Reference(ws, min_col=1, min_row=1, max_row=4))
    ws.add_chart(ch, "D2")
    return wb


def test_chart_cache_compared_only_when_both_sides_have_one():
    """OZ-050: openpyxl writes no cache; LibreOffice does -> no 'cached values' noise."""
    from docdiff.extras import ChartInfo, SeriesInfo, diff_charts
    s1 = SeriesInfo(name="S", val_ref="Data!$A$1:$A$4", val_cache=[])
    s2 = SeriesInfo(name="S", val_ref="Data!$A$1:$A$4", val_cache=["1", "2"])
    s3 = SeriesInfo(name="S", val_ref="Data!$A$1:$A$4", val_cache=["1", "3"])
    c = lambda s: [ChartInfo(title="T", kind="bar", series=[s])]
    assert diff_charts(c(s1), c(s2)) == []
    assert any("cached values" in t for _k, t in diff_charts(c(s2), c(s3)))


def test_cond_format_default_attributes_not_shown():
    """OZ-049: text="" rank=0 percent=0 bottom=0 aboveAverage=0 are schema defaults."""
    from docdiff.xlsx import _collect_rule
    import xml.etree.ElementTree as ET
    el = ET.fromstring('<conditionalFormatting sqref="A1"><cfRule type="cellIs" operator="greaterThan" '
                       'priority="1" rank="0" percent="0" bottom="0" aboveAverage="0" text=""><formula>5</formula></cfRule>'
                       '</conditionalFormatting>')
    sh = Sheet(name="S")
    _collect_rule(sh, "conditionalFormatting", el, lambda t: t)
    assert sh.cond_formats == [("A1", "cellIs", "greaterThan", "5", "")]
    el = ET.fromstring('<conditionalFormatting sqref="A1"><cfRule type="aboveAverage" aboveAverage="0" priority="1"/>'
                       '</conditionalFormatting>')
    sh = Sheet(name="S")
    _collect_rule(sh, "conditionalFormatting", el, lambda t: t)
    assert sh.cond_formats[0][4] == "aboveAverage=0"   # below-average rule keeps its meaning


def test_pptx_chart_type_change_visible():
    """OZ-050: column -> line chart changes the pptx chart line."""
    from pptx import Presentation
    from pptx.chart.data import CategoryChartData
    from pptx.enum.chart import XL_CHART_TYPE
    from pptx.util import Inches

    def deck(ct):
        prs = Presentation()
        s = prs.slides.add_slide(prs.slide_layouts[6])
        cd = CategoryChartData()
        cd.categories = ["a", "b"]
        cd.add_series("S1", [1, 1])
        s.shapes.add_chart(ct, Inches(1), Inches(1), Inches(4), Inches(3), cd)
        buf = io.BytesIO()
        prs.save(buf)
        return load_bytes(buf.getvalue(), "t.pptx").text

    a, b = deck(XL_CHART_TYPE.COLUMN_CLUSTERED), deck(XL_CHART_TYPE.LINE)
    assert a != b and "[bar]" in a and "[line]" in b


def test_max_col_hint_is_conservative():
    """OZ-047 perf: skipping shift_cols is only allowed when no reference reaches the changed columns."""
    for f in ("=A2+B2", "=SUM($A$1:C9)", "=Sheet2!D4*2", "=SUM(A:C)", "=IF(A1>0,\"Z9\",1)", "=LOG10(A1)", "=X1+1"):
        hint = max_col_hint(f)
        for at in range(1, 30):
            ops = [("insert", at, 2)]
            if hint < at:
                assert shift_cols(f, ops) == f, (f, at)


def test_column_insert_still_aligned_on_big_lines():
    """OZ-047 perf: sampled signatures of very long columns still find the inserted column."""
    n = 6000

    def sheet(shift):
        cells = {}
        for r in range(1, n + 1):
            for c, v in enumerate((str(r), str(r * 2), f"t{r % 7}")):
                col = c + 1 + (1 if shift and c >= 1 else 0)
                cells[(r, col)] = Cell(r, col, v, None)
            if shift:
                cells[(r, 2)] = Cell(r, 2, str(r * 3), None)
        return Sheet(name="Data", cells=cells)

    from docdiff.xlsx import Workbook
    old, new = Workbook(), Workbook()
    old.sheets, new.sheets = [sheet(False)], [sheet(True)]
    res = diff_workbooks(old, new, "a", "b")
    sd = res.sheets[0]
    assert [(o.op, o.at) for o in sd.col_ops] == [("insert", 2)]
    assert _count_changes(old.sheets[0], new.sheets[0]) > n
