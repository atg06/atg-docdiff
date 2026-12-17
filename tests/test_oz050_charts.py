"""OZ-050 (xlsx part): chart title / series / range comparison + shared chart_summary."""
import openpyxl
from openpyxl.chart import BarChart, LineChart, Reference, Series

from _extras_helpers import extras, save
from builders import make_zip, xlsx
from docdiff.extras import chart_summary, diff_charts
from docdiff.loader import load_bytes
from docdiff.ooxml import Package


def _wb(last_row=5, title="Gelir", series_title="Q1", kind=BarChart):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Sheet1"
    for i in range(1, 9):
        ws.append([f"c{i}", i * 10])
    ch = kind()
    ch.title = title
    s = Series(Reference(ws, min_col=2, min_row=2, max_row=last_row), title=series_title)
    ch.series.append(s)
    ch.set_categories(Reference(ws, min_col=1, min_row=2, max_row=last_row))
    ws.add_chart(ch, "D2")
    return wb


def test_series_range_change_line():
    """OZ-050: a series range change is reported like chart 'Gelir': series 'Q1' range A -> B."""
    r = extras(_wb(5), _wb(6))
    assert ("~", "chart 'Gelir': series 'Q1' range Sheet1!$B$2:$B$5 \u2192 $B$2:$B$6") in r.sheets["Sheet1"]
    assert any("categories" in t for _o, t in r.sheets["Sheet1"])


def test_title_series_name_and_type_changes_and_removal():
    """OZ-050: series rename, chart type change; identical charts give nothing."""
    assert "Sheet1" not in extras(_wb(), _wb()).sheets
    r = extras(_wb(), _wb(series_title="Q2", kind=LineChart))
    txt = [t for _o, t in r.sheets["Sheet1"]]
    assert any("series 'Q1' name \u2192 'Q2'" in t for t in txt)
    assert any("type bar \u2192 line" in t for t in txt)
    a = _wb()
    b = openpyxl.Workbook()
    b.active.title = "Sheet1"
    assert ("-", "chart 'Gelir' removed (bar, 1 series)") in extras(a, b).sheets["Sheet1"]
    assert extras(b, a).sheets["Sheet1"][0][0] == "+"


def test_chart_summary_cached_values_for_pptx_reuse():
    """OZ-050: chart_summary reads titles, refs and cached values from any package."""
    chart = (
        '<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" '
        'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><c:chart>'
        '<c:title><c:tx><c:rich><a:p><a:r><a:t>Satis</a:t></a:r></a:p></c:rich></c:tx></c:title>'
        "<c:plotArea><c:lineChart><c:ser><c:tx><c:strRef><c:f>S!$B$1</c:f><c:strCache><c:ptCount val=\"1\"/>"
        '<c:pt idx="0"><c:v>Ocak</c:v></c:pt></c:strCache></c:strRef></c:tx>'
        "<c:cat><c:strRef><c:f>S!$A$2:$A$3</c:f></c:strRef></c:cat>"
        '<c:val><c:numRef><c:f>S!$B$2:$B$3</c:f><c:numCache><c:ptCount val="2"/>'
        '<c:pt idx="0"><c:v>1</c:v></c:pt><c:pt idx="1"><c:v>2</c:v></c:pt></c:numCache></c:numRef></c:val>'
        "</c:ser></c:lineChart></c:plotArea></c:chart></c:chartSpace>"
    )
    def pkg(v2):
        return Package(make_zip({"[Content_Types].xml": "<Types/>", "ppt/charts/chart1.xml": chart.replace("<c:v>2</c:v>", f"<c:v>{v2}</c:v>")}))
    a, b = chart_summary(pkg(2), "ppt/charts/chart1.xml"), chart_summary(pkg(9), "ppt/charts/chart1.xml")
    assert (a.title, a.kind, a.series[0].name, a.series[0].val_ref) == ("Satis", "line", "Ocak", "S!$B$2:$B$3")
    assert a.series[0].val_cache == ["1", "2"]
    assert ("~", "chart 'Satis': series 'Ocak' cached values [1, 2] \u2192 [1, 9]") in diff_charts([a], [b])
