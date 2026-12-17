"""PowerPoint (.pptx/.pptm/.potx/.ppsx) to reviewable text.

Slides in presentation order, each shape's text with bullet depth, tables as
rows, images/charts as markers, hidden slides flagged, speaker notes included.
"""

from __future__ import annotations

from typing import List, Optional, Tuple

from .media import image_line, image_tag
from .ooxml import Package, smartart_text, text_of
from .textsafe import one_line

Section = Tuple[str, List[str]]

TITLE_TYPES = {"title", "ctrTitle"}
SKIP_PH = {"sldNum", "dt", "ftr", "hdr"}


def _para_text(p) -> str:
    parts: List[str] = []
    for ch in p:
        if ch.tag == "r" or ch.tag == "fld":
            t = ch.find("t")
            parts.append((t.text or "") if t is not None else "")
        elif ch.tag == "br":
            parts.append("\u21b5")
    return one_line("".join(parts))


def _text_body(tx) -> List[str]:
    lines: List[str] = []
    for p in tx.findall("p"):
        text = _para_text(p)
        if not text.strip():
            continue
        ppr = p.find("pPr")
        depth = 0
        if ppr is not None:
            try:
                depth = int(ppr.get("lvl", "0"))
            except ValueError:
                depth = 0
        lines.append("  " * depth + text)
    return lines


def _placeholder(sp) -> Optional[str]:
    for ph in sp.iter("ph"):
        return ph.get("type", "body")
    return None


def _shape_lines(node, rels, pkg=None) -> Tuple[Optional[str], List[str]]:
    """Return (title, lines) for a spTree/grpSp."""
    title = None
    lines: List[str] = []
    for el in node:
        tag = el.tag
        if tag == "sp":
            ph = _placeholder(el)
            if ph in SKIP_PH:
                continue
            tx = el.find("txBody")
            body = _text_body(tx) if tx is not None else []
            if not body:
                continue
            if ph in TITLE_TYPES:
                t = " ".join(s.strip() for s in body)
                if title is None:
                    title = t
                lines.append(f"title: {t}")
            else:
                label = "subtitle" if ph == "subTitle" else ("body" if ph else "text")
                lines.append(f"{label}:")
                lines.extend("  " + b for b in body)
        elif tag == "grpSp":
            t, sub = _shape_lines(el, rels, pkg)
            if title is None and t:
                title = t
            lines.extend(sub)
        elif tag == "graphicFrame":
            tbl = next(iter(el.iter("tbl")), None)
            if tbl is not None:
                lines.append("table:")
                for tr in tbl.findall("tr"):
                    cells = []
                    for tc in tr.findall("tc"):
                        tb = tc.find("txBody")
                        cells.append(" / ".join(s.strip() for s in _text_body(tb)) if tb is not None else "")
                    lines.append("  | " + " | ".join(c.replace("|", "\\|") for c in cells) + " |")
            elif smartart_text(pkg, rels, el) is not None:
                lines.append(f"smartart: {one_line(smartart_text(pkg, rels, el))}")
            elif any(True for _ in el.iter("chart")):
                lines.append(_chart_line(el, rels, pkg))  # OZ-050
            else:
                name = _name(el)
                lines.append(f"[object{': ' + one_line(name) if name else ''}]")
        elif tag == "pic":
            desc = ""
            for c in el.iter("cNvPr"):
                desc = c.get("descr") or c.get("title") or c.get("name") or ""
                break
            lines.append(image_line(one_line(desc), image_tag(pkg, rels, el)) if pkg is not None
                         else image_line(one_line(desc), ""))  # OZ-060
        elif tag == "AlternateContent":
            choice = el.find("Choice")
            if choice is None:
                choice = el.find("Fallback")
            if choice is not None:
                t, sub = _shape_lines(choice, rels, pkg)
                if title is None and t:
                    title = t
                lines.extend(sub)
    return title, lines


MAX_SERIES_VALUES = 12
MAX_CHART_LINE = 400


def _cache_values(node) -> List[str]:
    """Cached points (c:strCache / c:numCache) of a c:tx / c:cat / c:val node, in index order."""
    if node is None:
        return []
    pts = []
    for pt in node.iter("pt"):
        v = pt.find("v")
        try:
            idx = int(pt.get("idx", len(pts)))
        except ValueError:
            idx = len(pts)
        pts.append((idx, one_line((v.text or "").strip()) if v is not None else ""))
    pts.sort(key=lambda x: x[0])
    return [v for _i, v in pts]


def _ref(node) -> str:
    f = next(iter(node.iter("f")), None) if node is not None else None
    return one_line((f.text or "").strip()) if f is not None else ""


def chart_text(root) -> str:  # OZ-050
    """'Title — Series1: v1, v2 | Series2: ...' from a chart part's cached data (embedded workbook is never opened)."""
    chart = root.find("chart")
    title = ""
    if chart is not None:
        t = chart.find("title")
        if t is not None:
            title = one_line(" ".join(x.text.strip() for x in t.iter("t") if x.text and x.text.strip()))
    series = []
    for ser in root.iter("ser"):
        tx = ser.find("tx")
        name = " ".join(_cache_values(tx)) or _ref(tx)
        vals = _cache_values(ser.find("val") if ser.find("val") is not None else ser.find("yVal"))
        if vals:
            shown = ", ".join(vals[:MAX_SERIES_VALUES])
            if len(vals) > MAX_SERIES_VALUES:
                shown += f", \u2026 (+{len(vals) - MAX_SERIES_VALUES})"
        else:
            shown = _ref(ser.find("val") if ser.find("val") is not None else ser.find("yVal")) or "-"
        series.append(f"{name}: {shown}" if name else shown)
    out = title
    if series:
        out = (out + " \u2014 " if out else "") + " | ".join(series)
    if len(out) > MAX_CHART_LINE:
        out = out[:MAX_CHART_LINE - 1] + "\u2026"
    return out


def _chart_kind(root) -> str:  # OZ-050: bar / line / pie ... (a combo chart gives "bar+line")
    plot = root.find("chart/plotArea") if root.find("chart") is not None else None
    kinds = []
    for ch in (plot if plot is not None else []):
        if isinstance(ch.tag, str) and ch.tag.endswith("Chart"):
            kinds.append(ch.tag[: -len("Chart")] or ch.tag)
    return "+".join(dict.fromkeys(kinds))


def _chart_line(el, rels, pkg) -> str:
    name = one_line(_name(el))
    text = ""
    kind = ""
    for ch in el.iter("chart"):
        rid = ch.get("r:id")
        if pkg is not None and rid and rid in rels and not rels[rid][2]:
            root = pkg.xml(rels[rid][1])
            if root is not None:
                text = chart_text(root)
                kind = _chart_kind(root)
        break
    text = text or name
    if kind:
        return f"chart: [{kind}] {text}".rstrip()
    return f"chart: {text}" if text else "chart"


def _name(el) -> str:
    for c in el.iter("cNvPr"):
        return c.get("descr") or c.get("name") or ""
    return ""


def load(pkg: Package, main: str) -> List[Section]:
    root = pkg.xml(main)
    rels = pkg.rel_map(main)
    sections: List[Section] = []
    lst = root.find("sldIdLst")
    ids = lst.findall("sldId") if lst is not None else []
    for n, sid in enumerate(ids, 1):
        rid = sid.get("r:id")
        if not rid or rid not in rels or rels[rid][2]:
            continue
        part = rels[rid][1]
        sroot = pkg.xml(part)
        if sroot is None:
            sections.append(("Slide  [missing]", []))
            continue
        hidden = sroot.get("show") in ("0", "false")
        tree = next(iter(sroot.iter("spTree")), None)
        title, lines = _shape_lines(tree, pkg.rel_map(part), pkg) if tree is not None else (None, [])
        for _r, rtype, target, ext in pkg.rels(part):
            if rtype == "notesSlide" and not ext:
                nroot = pkg.xml(target)
                if nroot is None:
                    continue
                notes: List[str] = []
                for sp in nroot.iter("sp"):
                    if _placeholder(sp) != "body":
                        continue
                    tx = sp.find("txBody")
                    if tx is not None:
                        notes.extend(s.strip() for s in _text_body(tx))
                if notes:
                    lines.append("notes:")
                    lines.extend("  " + s for s in notes if s)
        # The slide number is deliberately not part of the heading: inserting or deleting a
        # slide would otherwise make every later heading differ. Readers count the headings.
        header = "Slide"
        if title:
            header += f": {title}"
        if hidden:
            header += "  [hidden]"
        sections.append((header, lines))
    return sections


def dump(sections: List[Section]) -> str:
    out: List[str] = [f"# Presentation ({len(sections)} slide{'s' if len(sections) != 1 else ''})"]
    for name, lines in sections:
        out.append("")
        out.append(f"## {name}")
        out.extend(lines)
    return "\n".join(out) + "\n"
