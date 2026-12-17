"""OZ-050 (pptx): chart title, series names and cached values appear in the dump."""
import io

from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE
from pptx.util import Inches

from docdiff.loader import load_bytes


def _deck(values, title="Gelir", series="Q1", n_extra=0):
    prs = Presentation()
    s = prs.slides.add_slide(prs.slide_layouts[6])
    cd = CategoryChartData()
    cd.categories = [f"c{i}" for i in range(len(values))]
    cd.add_series(series, values)
    cd.add_series("Q2", [8, 9, 11][: len(values)] + [1] * max(0, len(values) - 3))
    gf = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(1), Inches(1), Inches(4), Inches(3), cd)
    if title:
        gf.chart.has_title = True
        gf.chart.chart_title.text_frame.text = title
    buf = io.BytesIO()
    prs.save(buf)
    return buf.getvalue()


def _t(d):
    return load_bytes(d, "t.pptx").text


def test_chart_title_series_values():
    """OZ-050: 'chart: Title — Q1: ... | Q2: ...'."""
    t = _t(_deck([10, 12, 15]))
    assert "chart: [bar] Gelir \u2014 Q1: 10, 12, 15 | Q2: 8, 9, 11" in t


def test_chart_value_change_is_visible():
    """OZ-050: a cached value change alters the chart line."""
    assert _t(_deck([10, 12, 15])) != _t(_deck([10, 12, 16]))
    assert _t(_deck([10, 12, 15], series="Q1")) != _t(_deck([10, 12, 15], series="H1"))


def test_chart_long_series_truncated():
    """OZ-050: long series are abbreviated, line stays bounded."""
    line = next(l for l in _t(_deck(list(range(100)))).splitlines() if l.startswith("chart:"))
    assert "\u2026" in line and len(line) < 500


def test_chart_without_title_still_lists_series():
    """OZ-050: untitled chart still shows series."""
    line = next(l for l in _t(_deck([1, 2, 3], title=None)).splitlines() if l.startswith("chart:"))
    assert "Q1: 1, 2, 3" in line
