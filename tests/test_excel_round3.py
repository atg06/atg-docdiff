"""Excel round 3: OZ-043 related fixes, K-014 literals, renames, memory, serial dates."""
import subprocess
import sys
import time

import pytest
from builders import sheet_data, xlsx

from docdiff.diff import diff_documents, diff_text, formula_literals
from docdiff.loader import load_bytes


def book(*sheets, **kw):
    return load_bytes(xlsx([(n, sheet_data(x)) for n, x in sheets], **kw), "b.xlsx")


# item 3 -------------------------------------------------------------------
def test_hunk_section_comes_from_first_changed_line():
    """Round3-3: the hunk label is the section of the first CHANGED line, not of leading context."""
    a = "## One\nl1\nl2\nl3\nl4\n## Two\nm1\nm2\nm3\n"
    b = "## One\nl1\nl2\nl3\nl4\n## Two\nm1\nm2\nCHANGED\n"
    res = diff_text(a, b, "docx", "a", "b", context=5)
    assert res.hunks[0].section == "Two"
    # context reaches back into section One, but the change is in Two
    a2 = "## One\nx\n## Two\ny\nz\n"
    b2 = "## One\nx\n## Two\ny\nZ\n"
    assert diff_text(a2, b2, "docx", "a", "b", context=4).hunks[0].section == "Two"


# item 4 -------------------------------------------------------------------
def _empty_book(prefix, n):
    return load_bytes(xlsx([(f"{prefix}{i}", "") for i in range(n)]), "e.xlsx")


def test_rename_detection_empty_sheets_is_fast():
    """Round3-4: 1000 renamed empty sheets pair up without a cubic scan."""
    a, b = _empty_book("A", 1000), _empty_book("B", 1000)
    t = time.time()
    res = diff_documents(a, b)
    assert time.time() - t < 2.0
    assert sum(1 for s in res.sheets if s.status == "renamed") == 1000


# item 5 (K-014) -----------------------------------------------------------
def test_literals_numeric_value_and_multiset():
    """Round3-5: K-014 numeric equality and multiplicity."""
    assert formula_literals("A1*1.50") == formula_literals("A1*1.5")
    assert formula_literals("A1*1E3") == formula_literals("A1*1000")
    assert formula_literals("A1*1.1*1.1")["1.1"] == 2
    assert not (formula_literals("A1*1.1") - formula_literals("A1*1.10"))
    assert formula_literals("A1*1.1*1.1") - formula_literals("A1*1.1")


def test_literals_context_rules():
    """Round3-5: K-014 exemptions only where an argument is structural."""
    assert formula_literals("SUM(B2:B10,30)") == {"30"}
    assert formula_literals("A1+30") == {"30"}
    assert formula_literals("VLOOKUP(A1,B:E,3,0)") == set()
    assert formula_literals("ROUND(A1,-3)") == set()
    assert formula_literals("ROUND(A1,2)") == set()
    assert formula_literals("MATCH(A1,B:B,-1)") == set()
    assert formula_literals("INDEX(A1:C9,5,2)") == set()
    assert formula_literals("LEFT(A1,3)&RIGHT(A1,4)&MID(A1,2,5)") == set()
    assert formula_literals("DATE(2024,12,31)") == set()
    assert formula_literals("EDATE(A1,6)+EOMONTH(A1,12)+DATEVALUE(\"2024-01-05\")+TIME(8,30,0)") == set()
    assert formula_literals("DATE(2024,1,1)+45") == {"45"}


def test_hardcoded_number_warning_on_repeated_literal():
    """Round3-5: =A1*1.1 -> =A1*1.1*1.1 is caught; =A1*1.10 -> =A1*1.1 is not."""
    def b(f):
        return book(("S", f'<row r="1"><c r="A1"><v>2</v></c><c r="B1"><f>{f}</f><v>1</v></c></row>'))

    res = diff_documents(b("A1*1.1"), b("A1*1.1*1.1"))
    assert [w.code for w in res.warnings] == ["hardcoded-number"]
    assert not diff_documents(b("A1*1.10"), b("A1*1.1")).warnings
    assert diff_documents(b("SUM(A1:A3)"), b("SUM(A1:A3,30)")).warnings
    assert not diff_documents(b("A1+1"), b("DATE(2024,5,6)")).warnings


# item 6 -------------------------------------------------------------------
def test_defined_name_ref_warns():
    """Round3-6: a defined name that turns into #REF! raises broken-reference."""
    a = book(("S", ""), workbook_extra='<definedNames><definedName name="Rate">S!$A$1</definedName></definedNames>')
    b = book(("S", ""), workbook_extra='<definedNames><definedName name="Rate">#REF!</definedName></definedNames>')
    res = diff_documents(a, b)
    w = [w for w in res.warnings if w.code == "broken-reference"]
    assert w and "defined name Rate" in w[0].where[0]
    assert not diff_documents(b, b).warnings


# item 7 -------------------------------------------------------------------
_MEM = r"""
import resource, sys, zipfile
sys.path.insert(0, %r)
from builders import xlsx
from docdiff.loader import load_bytes
n = 1200000
body = "".join('<row r="%%d"/>' %% i for i in range(1, n + 1))
data = xlsx([("S", "<sheetData>" + body + "</sheetData>")])
del body
base = resource.getrusage(resource.RUSAGE_SELF).ru_maxrss
d = load_bytes(data, "m.xlsx")
peak = resource.getrusage(resource.RUSAGE_SELF).ru_maxrss
unit = 1024 * 1024 if sys.platform == "darwin" else 1024  # ru_maxrss: bytes on macOS, KB elsewhere
print(peak // unit, (peak - base) // unit)
"""


def test_sheet_streaming_memory_is_flat():
    """Round3-7: millions of empty <row/> elements are dropped as they finish."""
    import os

    pytest.importorskip("resource")  # Unix only

    here = os.path.dirname(os.path.abspath(__file__))
    out = subprocess.run([sys.executable, "-I", "-c", _MEM % here], capture_output=True, text=True, timeout=300,
                         env={"PATH": "/usr/bin:/bin", "PYTHONPATH": os.path.join(here, "..", "src") + ":" + here})
    assert out.returncode == 0, out.stderr
    peak_mb, delta_mb = map(int, out.stdout.split())
    assert delta_mb < 25, out.stdout  # unfixed: ~50 MB more for 1.2M rows


def test_junk_elements_inside_sheetdata_do_not_pile_up():
    """Round3-7: junk directly in <sheetData> is released too (flat memory)."""
    from docdiff import xlsx as X

    class P(list):
        pass

    parent = [object() for _ in range(5)]
    el = parent[3]
    assert X._drop_finished(parent, el) is True
    assert len(parent) == 1
    assert X._drop_finished(parent, object()) is False


# item 8 -------------------------------------------------------------------
STYLES = ('<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><cellXfs count="2">'
          '<xf numFmtId="0"/><xf numFmtId="14"/></cellXfs></styleSheet>')


def test_negative_serial_date_matches_plain_number():
    """Round3-8: a negative serial in a date-formatted cell shows '-1', like an unstyled cell."""
    styled = book(("S", '<row r="1"><c r="A1" s="1"><v>-1</v></c></row>'), styles=STYLES)
    plain = book(("S", '<row r="1"><c r="A1"><v>-1</v></c></row>'))
    assert styled.workbook.sheets[0].cells[(1, 1)].value == plain.workbook.sheets[0].cells[(1, 1)].value == "-1"


def test_str_cached_value_unescapes_xstring():
    """Round3-8: t="str" cached formula results decode _xHHHH_ escapes."""
    b = book(("S", '<row r="1"><c r="A1" t="str"><f>B1</f><v>a_x000D_b_x005F_x</v></c></row>'))
    assert b.workbook.sheets[0].cells[(1, 1)].value == '"a\\rb_x"'
