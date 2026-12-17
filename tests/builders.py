"""Build raw OOXML packages by hand, so tests control every byte.

Real producers (Excel, LibreOffice, Google Sheets, openpyxl) all write slightly
different XML; hand-built parts let us reproduce each quirk exactly.
"""

from __future__ import annotations

import io
import zipfile
from typing import Dict, List, Optional, Sequence, Tuple

NS_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
NS_R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
NS_PKG = "http://schemas.openxmlformats.org/package/2006/relationships"
REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/"
NS_W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
NS_P = "http://schemas.openxmlformats.org/presentationml/2006/main"
NS_A = "http://schemas.openxmlformats.org/drawingml/2006/main"

# ISO/IEC 29500 "strict" namespaces
STRICT_MAIN = "http://purl.oclc.org/ooxml/spreadsheetml/main"
STRICT_R = "http://purl.oclc.org/ooxml/officeDocument/relationships"
STRICT_REL = "http://purl.oclc.org/ooxml/officeDocument/relationships/"


def make_zip(parts: Dict[str, bytes | str], compression=zipfile.ZIP_DEFLATED) -> bytes:
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", compression) as z:
        for name, data in parts.items():
            z.writestr(name, data.encode("utf-8") if isinstance(data, str) else data)
    return buf.getvalue()


def rels(items: Sequence[Tuple[str, str, str]], rel_base: str = REL) -> str:
    body = "".join(
        f'<Relationship Id="{rid}" Type="{rel_base}{t}" Target="{target}"'
        + (' TargetMode="External"' if target.startswith("http") else "")
        + "/>"
        for rid, t, target in items
    )
    return f'<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="{NS_PKG}">{body}</Relationships>'


def xlsx(
    sheets: List[Tuple[str, str]],
    shared_strings: Optional[List[str]] = None,
    styles: Optional[str] = None,
    workbook_extra: str = "",
    workbook_pr: str = "",
    sheet_states: Optional[Dict[str, str]] = None,
    extra_parts: Optional[Dict[str, str]] = None,
    sheet_rels: Optional[Dict[int, List[Tuple[str, str, str]]]] = None,
    strict: bool = False,
) -> bytes:
    """sheets: [(name, inner XML of <worksheet>)]"""
    main_ns, r_ns, rel_base = (STRICT_MAIN, STRICT_R, STRICT_REL) if strict else (NS_MAIN, NS_R, REL)
    sheet_states = sheet_states or {}
    parts: Dict[str, bytes | str] = {}
    parts["[Content_Types].xml"] = '<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>'
    parts["_rels/.rels"] = rels([("rId1", "officeDocument", "xl/workbook.xml")], rel_base)
    wb_rels = []
    sheet_els = []
    for i, (name, _xml) in enumerate(sheets, 1):
        state = f' state="{sheet_states[name]}"' if name in sheet_states else ""
        sheet_els.append(f'<sheet name="{name}" sheetId="{i}" r:id="rId{i}"{state}/>')
        wb_rels.append((f"rId{i}", "worksheet", f"worksheets/sheet{i}.xml"))
    n = len(sheets)
    if shared_strings is not None:
        wb_rels.append((f"rId{n + 1}", "sharedStrings", "sharedStrings.xml"))
        sis = "".join(s if s.startswith("<si>") else f"<si><t xml:space=\"preserve\">{s}</t></si>" for s in shared_strings)
        parts["xl/sharedStrings.xml"] = f'<sst xmlns="{main_ns}" count="{len(shared_strings)}">{sis}</sst>'
    if styles is not None:
        wb_rels.append((f"rId{n + 2}", "styles", "styles.xml"))
        parts["xl/styles.xml"] = f'<styleSheet xmlns="{main_ns}">{styles}</styleSheet>'
    parts["xl/_rels/workbook.xml.rels"] = rels(wb_rels, rel_base)
    parts["xl/workbook.xml"] = (
        f'<workbook xmlns="{main_ns}" xmlns:r="{r_ns}">{workbook_pr}<sheets>{"".join(sheet_els)}</sheets>{workbook_extra}</workbook>'
    )
    for i, (_name, inner) in enumerate(sheets, 1):
        parts[f"xl/worksheets/sheet{i}.xml"] = f'<worksheet xmlns="{main_ns}" xmlns:r="{r_ns}">{inner}</worksheet>'
        if sheet_rels and i in sheet_rels:
            parts[f"xl/worksheets/_rels/sheet{i}.xml.rels"] = rels(sheet_rels[i], rel_base)
    for k, v in (extra_parts or {}).items():
        parts[k] = v
    return make_zip(parts)


def sheet_data(rows: str) -> str:
    return f"<sheetData>{rows}</sheetData>"


def docx(body: str, extra_parts: Optional[Dict[str, str]] = None,
         doc_rels: Optional[List[Tuple[str, str, str]]] = None, styles: Optional[str] = None) -> bytes:
    parts: Dict[str, bytes | str] = {
        "[Content_Types].xml": '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>',
        "_rels/.rels": rels([("rId1", "officeDocument", "word/document.xml")]),
        "word/document.xml": (
            f'<w:document xmlns:w="{NS_W}" xmlns:r="{NS_R}" '
            'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" '
            'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" '
            'xmlns:v="urn:schemas-microsoft-com:vml">'
            f"<w:body>{body}</w:body></w:document>"
        ),
    }
    r = list(doc_rels or [])
    if styles is not None:
        r.append(("rIdStyles", "styles", "styles.xml"))
        parts["word/styles.xml"] = f'<w:styles xmlns:w="{NS_W}">{styles}</w:styles>'
    parts["word/_rels/document.xml.rels"] = rels(r)
    parts.update(extra_parts or {})
    return make_zip(parts)


def p(text: str, style: Optional[str] = None, num: Optional[int] = None) -> str:
    ppr = ""
    if style or num is not None:
        ppr = "<w:pPr>"
        if style:
            ppr += f'<w:pStyle w:val="{style}"/>'
        if num is not None:
            ppr += f'<w:numPr><w:ilvl w:val="{num}"/><w:numId w:val="1"/></w:numPr>'
        ppr += "</w:pPr>"
    return f'<w:p>{ppr}<w:r><w:t xml:space="preserve">{text}</w:t></w:r></w:p>'


def pptx(slides: List[str], order: Optional[List[int]] = None, notes: Optional[Dict[int, str]] = None,
         hidden: Sequence[int] = ()) -> bytes:
    """slides: inner XML of <p:spTree>; order: indexes (1-based) in presentation order."""
    order = order or list(range(1, len(slides) + 1))
    parts: Dict[str, bytes | str] = {
        "[Content_Types].xml": '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>',
        "_rels/.rels": rels([("rId1", "officeDocument", "ppt/presentation.xml")]),
    }
    pres_rels = []
    ids = []
    for pos, idx in enumerate(order):
        pres_rels.append((f"rId{idx}", "slide", f"slides/slide{idx}.xml"))
        ids.append(f'<p:sldId id="{256 + pos}" r:id="rId{idx}"/>')
    parts["ppt/_rels/presentation.xml.rels"] = rels(pres_rels)
    parts["ppt/presentation.xml"] = (
        f'<p:presentation xmlns:p="{NS_P}" xmlns:r="{NS_R}" xmlns:a="{NS_A}">'
        f'<p:sldIdLst>{"".join(ids)}</p:sldIdLst></p:presentation>'
    )
    for i, tree in enumerate(slides, 1):
        show = ' show="0"' if i in hidden else ""
        parts[f"ppt/slides/slide{i}.xml"] = (
            f'<p:sld xmlns:p="{NS_P}" xmlns:r="{NS_R}" xmlns:a="{NS_A}"{show}><p:cSld><p:spTree>{tree}</p:spTree></p:cSld></p:sld>'
        )
        if notes and i in notes:
            parts[f"ppt/slides/_rels/slide{i}.xml.rels"] = rels([("rId1", "notesSlide", f"../notesSlides/notesSlide{i}.xml")])
            parts[f"ppt/notesSlides/notesSlide{i}.xml"] = (
                f'<p:notes xmlns:p="{NS_P}" xmlns:a="{NS_A}"><p:cSld><p:spTree>'
                '<p:sp><p:nvSpPr><p:cNvPr id="2" name="Slide Image"/><p:cNvSpPr/><p:nvPr><p:ph type="sldImg"/></p:nvPr></p:nvSpPr></p:sp>'
                '<p:sp><p:nvSpPr><p:cNvPr id="3" name="Notes"/><p:cNvSpPr/><p:nvPr><p:ph type="body" idx="1"/></p:nvPr></p:nvSpPr>'
                f'<p:txBody><a:p><a:r><a:t>{notes[i]}</a:t></a:r></a:p></p:txBody></p:sp>'
                '<p:sp><p:nvSpPr><p:cNvPr id="4" name="Num"/><p:cNvSpPr/><p:nvPr><p:ph type="sldNum"/></p:nvPr></p:nvSpPr>'
                '<p:txBody><a:p><a:r><a:t>7</a:t></a:r></a:p></p:txBody></p:sp>'
                "</p:spTree></p:cSld></p:notes>"
            )
    return make_zip(parts)


def shape(text_paras: List[str], ph: Optional[str] = None, levels: Optional[List[int]] = None, name: str = "S") -> str:
    nvpr = f'<p:nvPr><p:ph type="{ph}"/></p:nvPr>' if ph else "<p:nvPr/>"
    paras = ""
    for i, t in enumerate(text_paras):
        lvl = (levels or [0] * len(text_paras))[i]
        ppr = f'<a:pPr lvl="{lvl}"/>' if lvl else ""
        paras += f"<a:p>{ppr}<a:r><a:t>{t}</a:t></a:r></a:p>"
    return (f'<p:sp><p:nvSpPr><p:cNvPr id="2" name="{name}"/><p:cNvSpPr/>{nvpr}</p:nvSpPr>'
            f"<p:txBody>{paras}</p:txBody></p:sp>")
