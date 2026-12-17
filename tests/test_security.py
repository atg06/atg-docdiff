"""Hostile inputs must be refused cleanly - never hang, explode or crash."""

import io
import time
import zipfile

import pytest
from builders import make_zip, rels, sheet_data, xlsx

from docdiff import ooxml
from docdiff.loader import load_bytes
from docdiff.ooxml import DocDiffError


def test_billion_laughs_refused_fast():
    bomb = ('<?xml version="1.0"?><!DOCTYPE lolz [<!ENTITY lol "lol">'
            + "".join(f'<!ENTITY lol{i} "{"&lol%s;" % ("" if i == 1 else i - 1) * 10}">' for i in range(1, 10))
            + ']><workbook>&lol9;</workbook>')
    data = make_zip({"_rels/.rels": rels([("rId1", "officeDocument", "xl/workbook.xml")]), "xl/workbook.xml": bomb})
    t = time.time()
    with pytest.raises(DocDiffError, match="DTD"):
        load_bytes(data, "bomb.xlsx")
    assert time.time() - t < 1


def test_external_entity_refused():
    xxe = '<?xml version="1.0"?><!DOCTYPE x [<!ENTITY e SYSTEM "file:///etc/passwd">]><workbook>&e;</workbook>'
    data = make_zip({"_rels/.rels": rels([("rId1", "officeDocument", "xl/workbook.xml")]), "xl/workbook.xml": xxe})
    with pytest.raises(DocDiffError):
        load_bytes(data, "xxe.xlsx")


def test_utf16_doctype_also_refused():
    x = '<?xml version="1.0" encoding="UTF-16"?><!DOCTYPE a [<!ENTITY b "c">]><workbook/>'.encode("utf-16")
    data = make_zip({"_rels/.rels": rels([("rId1", "officeDocument", "xl/workbook.xml")]), "xl/workbook.xml": x})
    with pytest.raises(DocDiffError, match="DTD"):
        load_bytes(data, "u16.xlsx")


def test_zip_bomb_part_refused(monkeypatch):
    monkeypatch.setattr(ooxml, "MAX_MEMBER_BYTES", 1024 * 1024)
    huge = sheet_data("") + "<!--" + "A" * (3 * 1024 * 1024) + "-->"
    data = xlsx([("S", huge)])
    assert len(data) < 100_000  # tiny on disk ...
    with pytest.raises(DocDiffError, match="too large|zip bomb"):
        load_bytes(data, "bomb.xlsx")


def test_lying_zip_header_is_still_bounded(monkeypatch):
    """Declared sizes can lie; a part that claims to be small must not expand unchecked."""
    big = "<sheetData/>" + " " * (512 * 1024)
    data = xlsx([("S", big)])
    pkg = ooxml.Package(data, "x")
    info = zipfile.ZipFile(io.BytesIO(data)).getinfo("xl/worksheets/sheet1.xml")
    info.file_size = 10  # header claims 10 bytes
    pkg._infos["xl/worksheets/sheet1.xml"] = info
    with pytest.raises(DocDiffError):
        pkg.read("xl/worksheets/sheet1.xml")


def test_ratio_rule(monkeypatch):
    monkeypatch.setattr(ooxml, "RATIO_FLOOR", 1024)
    monkeypatch.setattr(ooxml, "MAX_RATIO", 100)
    data = xlsx([("S", sheet_data("") + "<!--" + "0" * 2_000_000 + "-->")])
    with pytest.raises(DocDiffError, match="zip bomb"):
        load_bytes(data, "r.xlsx")


def test_too_many_parts(monkeypatch):
    monkeypatch.setattr(ooxml, "MAX_MEMBERS", 5)
    data = make_zip({f"f{i}.xml": "<a/>" for i in range(10)})
    with pytest.raises(DocDiffError, match="too many"):
        load_bytes(data, "m.xlsx")


@pytest.mark.parametrize("payload,msg", [
    (b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1" + b"\0" * 100, "legacy"),
    (b"hello world, not a zip", "not an Office"),
    (b"PK\x03\x04garbage-garbage", "corrupt"),
])
def test_non_ooxml_inputs(payload, msg):
    with pytest.raises(DocDiffError, match=msg):
        load_bytes(payload, "x.xlsx")


def test_zip_without_office_parts():
    with pytest.raises(DocDiffError, match="no main document"):
        load_bytes(make_zip({"readme.txt": "hi"}), "x.xlsx")


def test_malformed_xml_is_reported_not_crashing():
    data = make_zip({"_rels/.rels": rels([("rId1", "officeDocument", "xl/workbook.xml")]), "xl/workbook.xml": "<workbook><sheets>"})
    with pytest.raises(DocDiffError, match="malformed"):
        load_bytes(data, "x.xlsx")


def test_relationship_targets_cannot_escape_the_package():
    # A '../../etc/passwd' target just resolves to a missing part inside the zip.
    data = xlsx([("S", sheet_data(""))])
    zf = zipfile.ZipFile(io.BytesIO(data))
    parts = {n: zf.read(n) for n in zf.namelist()}
    parts["xl/_rels/workbook.xml.rels"] = rels([("rId1", "worksheet", "../../../../etc/passwd")])
    wb = load_bytes(make_zip(parts), "x.xlsx").workbook
    assert wb.sheets[0].cells == {}


def test_missing_shared_string_index_does_not_crash():
    data = xlsx([("S", sheet_data('<row r="1"><c r="A1" t="s"><v>99</v></c></row>'))], shared_strings=["only"])
    assert "missing shared string" in load_bytes(data, "x.xlsx").text
