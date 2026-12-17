"""OZ-051: macro project detection for xlsx/docx/pptx kinds (never executed)."""
import hashlib
import struct

from builders import docx, make_zip, pptx, xlsx
from docdiff.extras import diff_extras, diff_macros, macro_info, _vba_module_names
from docdiff.loader import load_bytes
from docdiff.ooxml import Package


def _with_bin(base: bytes, path: str, blob: bytes) -> Package:
    import io, zipfile
    src = zipfile.ZipFile(io.BytesIO(base))
    parts = {n: src.read(n) for n in src.namelist()}
    parts[path] = blob
    return Package(make_zip(parts))


def _x(blob=None):
    base = xlsx([("S", "<sheetData/>")])
    return _with_bin(base, "xl/vbaProject.bin", blob) if blob is not None else Package(base)


def _ole(names):
    """Tiny valid compound file: Root -> VBA storage -> given streams."""
    ss = 512
    ents = [("Root Entry", 5), ("VBA", 1)] + [(n, 2) for n in names]
    d = b""
    for i, (n, t) in enumerate(ents):
        nm = n.encode("utf-16-le") + b"\0\0"
        e = nm.ljust(64, b"\0") + struct.pack("<H", len(nm)) + bytes([t, 1])
        left = right = child = 0xFFFFFFFF
        if i == 0:
            child = 1
        elif i == 1:
            child = 2 if names else 0xFFFFFFFF
        elif i >= 2 and i + 1 < len(ents):
            right = i + 1
        e += struct.pack("<III", left, right, child) + b"\0" * (128 - len(e) - 12)
        d += e
    d = d.ljust(512, b"\0")
    fat = struct.pack("<II", 0xFFFFFFFD, 0xFFFFFFFE).ljust(512, b"\xff")  # sector0 = FAT, sector1 = dir
    hdr = bytearray(512)
    hdr[:8] = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"
    struct.pack_into("<H", hdr, 0x1E, 9)
    struct.pack_into("<I", hdr, 0x2C, 1)
    struct.pack_into("<I", hdr, 0x30, 1)
    struct.pack_into("<II", hdr, 0x44, 0xFFFFFFFE, 0)
    hdr[0x4C:0x4C + 436] = b"\xff" * 436
    struct.pack_into("<I", hdr, 0x4C, 0)
    return bytes(hdr) + fat + d


def test_macro_added_changed_removed():
    """OZ-051: vbaProject.bin added -> '+' + macros-changed; changed -> '~' + warning; removed -> '-' no warning."""
    blob1, blob2 = b"FAKEVBA-1" * 10, b"FAKEVBA-2" * 10
    m, w = diff_macros(_x(), _x(blob1))
    assert m[0][0] == "+" and hashlib.sha256(blob1).hexdigest()[:16] in m[0][1] and "90 bytes" in m[0][1]
    assert w == [("macros-changed", "xl/vbaProject.bin")]
    m, w = diff_macros(_x(blob1), _x(blob2))
    assert m[0][0] == "~" and w and w[0][0] == "macros-changed"
    m, w = diff_macros(_x(blob1), _x())
    assert m[0][0] == "-" and not w
    assert diff_macros(_x(blob1), _x(blob1)) == ([], [])


def test_macros_in_docx_and_pptx_and_workbook_hook():
    """OZ-051: works for docm/pptm packages and through diff_extras (Workbook.pkg)."""
    d = _with_bin(docx("<w:p/>"), "word/vbaProject.bin", b"x" * 20)
    p = _with_bin(pptx([""]), "ppt/vbaProject.bin", b"y")
    assert macro_info(d).part == "word/vbaProject.bin" and macro_info(d).size == 20
    assert macro_info(p).part == "ppt/vbaProject.bin"
    a = load_bytes(xlsx([("S", "<sheetData/>")]), "a.xlsm").workbook
    b = load_bytes(xlsx([("S", "<sheetData/>")], extra_parts={"xl/vbaProject.bin": b"abc"}), "b.xlsm").workbook
    r = diff_extras(a, b)
    assert r.warnings == [("macros-changed", "xl/vbaProject.bin")] and r.workbook[0][0] == "+"


def test_vba_module_names_from_ole_directory_and_garbage_safe():
    """OZ-051: module names come from the OLE directory only; garbage gives None, never raises."""
    assert _vba_module_names(_ole(["ThisWorkbook", "Module1", "dir", "_VBA_PROJECT"])) == ["Module1", "ThisWorkbook"]
    assert _vba_module_names(b"not ole at all" * 50) is None
    assert _vba_module_names(_ole(["A"])[:700]) is None
    m, _ = diff_macros(_x(_ole(["Module1"])), _x(_ole(["Module1", "Evil"])))
    assert "modules added: Evil" in m[0][1]
