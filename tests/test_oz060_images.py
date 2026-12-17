"""OZ-060: image lines carry a short content hash so same-alt-text pictures that change are visible."""
import io
import re

from builders import NS_R, docx, make_zip, p
from pptx import Presentation
from pptx.util import Inches

from docdiff.loader import load_bytes

PNG1 = b"\x89PNG\r\n\x1a\n" + b"one" * 20
PNG2 = b"\x89PNG\r\n\x1a\n" + b"two" * 20


def _pic(rid, alt="Logo", attr="r:embed"):
    return ('<w:p><w:r><w:drawing><wp:inline><wp:docPr id="1" name="Picture 1" descr="%s"/>'
            '<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData><pic:pic xmlns:pic="x">'
            '<pic:blipFill><a:blip %s="%s" xmlns:r="%s"/></pic:blipFill></pic:pic></a:graphicData></a:graphic>'
            '</wp:inline></w:drawing></w:r></w:p>' % (alt, attr, rid, NS_R))


def _doc(body, media=PNG1, rels=None):
    return docx(body, doc_rels=rels or [("rImg", "image", "media/i.png")], extra_parts={"word/media/i.png": media})


def _t(data, name="t.docx"):
    return load_bytes(data, name).text


def test_docx_image_hash_changes_with_content():
    """OZ-060: same alt text, different bytes -> different line."""
    a = _t(_doc(_pic("rImg")))
    b = _t(_doc(_pic("rImg"), PNG2))
    la = re.search(r"\[image: Logo #[0-9a-f]{8}\]", a)
    lb = re.search(r"\[image: Logo #[0-9a-f]{8}\]", b)
    assert la and lb and la.group(0) != lb.group(0)


def test_docx_same_image_twice_same_hash():
    """OZ-060: the same media part used twice gives the same hash."""
    t = _t(_doc(_pic("rImg") + _pic("rImg")))
    hashes = re.findall(r"#([0-9a-f]{8})\]", t)
    assert len(hashes) == 2 and hashes[0] == hashes[1]


def test_docx_linked_and_missing_target():
    """OZ-060: linked pictures say 'linked'; a missing part adds no hash."""
    linked = _t(docx(_pic("rL", attr="r:link"), doc_rels=[("rL", "image", "http://example.com/a.png")]))
    assert "[image: Logo linked]" in linked
    missing = _t(docx(_pic("rImg"), doc_rels=[("rImg", "image", "media/none.png")]))
    assert "[image: Logo]" in missing


def test_docx_no_alt_text():
    """OZ-060: without alt text the object name is used and the hash still appears."""
    assert re.search(r"\[image: Picture 1 #[0-9a-f]{8}\]", _t(_doc(_pic("rImg", alt=""))))


def _deck(png, alt="Logo"):
    prs = Presentation()
    s = prs.slides.add_slide(prs.slide_layouts[6])
    pic = s.shapes.add_picture(io.BytesIO(png), Inches(1), Inches(1))
    pic._element.nvPicPr.cNvPr.set("descr", alt)
    buf = io.BytesIO()
    prs.save(buf)
    return buf.getvalue()


def _png(color):
    import struct
    import zlib

    def chunk(t, d):
        c = struct.pack(">I", len(d)) + t + d
        return c + struct.pack(">I", zlib.crc32(t + d) & 0xFFFFFFFF)
    raw = b"\x00" + bytes(color)
    return (b"\x89PNG\r\n\x1a\n" + chunk(b"IHDR", struct.pack(">IIBBBBB", 1, 1, 8, 2, 0, 0, 0))
            + chunk(b"IDAT", zlib.compress(raw)) + chunk(b"IEND", b""))


def test_pptx_image_hash_changes_with_content():
    """OZ-060: pptx picture with the same alt text but new pixels changes its line."""
    a = _t(_deck(_png((255, 0, 0))), "a.pptx")
    b = _t(_deck(_png((0, 0, 255))), "b.pptx")
    ra = re.search(r"\[image: Logo #[0-9a-f]{8}\]", a)
    rb = re.search(r"\[image: Logo #[0-9a-f]{8}\]", b)
    assert ra and rb and ra.group(0) != rb.group(0)
    assert _t(_deck(_png((255, 0, 0))), "c.pptx") == a


def test_media_helper_is_package_generic():
    """OZ-060: media.part_hash works on any package (xlsx drawings can reuse it)."""
    from docdiff.media import part_hash
    from docdiff.ooxml import Package
    pkg = Package(make_zip({"xl/media/a.png": PNG1}), "x.xlsx")
    assert re.fullmatch(r"[0-9a-f]{8}", part_hash(pkg, "xl/media/a.png"))
    assert part_hash(pkg, "xl/media/none.png") is None
