"""Word document (.docx/.docm/.dotx/.dotm) to reviewable text.

One paragraph per line, headings as '#', lists as '-', tables as '| a | b |',
tracked changes shown inline in CriticMarkup as {++inserted++} and {--deleted--}, plus headers,
footers, footnotes, endnotes and comments in their own sections.
"""

from __future__ import annotations

from typing import Dict, List, Optional, Tuple

from .media import image_line, image_tag
from .ooxml import Package, smartart_text, text_of
from .textsafe import one_line

Section = Tuple[str, List[str]]


class _Ctx:
    def __init__(self, pkg: Package, part: str, styles, numbering=None):
        self.pkg = pkg
        self.part = part
        self.styles = styles
        self.numbering = numbering or {}
        self.rels = pkg.rel_map(part)


class StyleInfo:
    __slots__ = ("name", "outline", "is_list", "based_on", "num_id", "ilvl")

    def __init__(self, name, outline, is_list, based_on, num_id=None, ilvl=None):
        self.name, self.outline, self.is_list, self.based_on = name, outline, is_list, based_on
        self.num_id, self.ilvl = num_id, ilvl


def _style_names(pkg: Package, main: str) -> Dict[str, StyleInfo]:
    raw: Dict[str, StyleInfo] = {}
    for _rid, rtype, target, ext in pkg.rels(main):
        if rtype == "styles" and not ext:
            root = pkg.xml(target)
            if root is None:
                continue
            for st in root.iter("style"):
                sid = st.get("styleId")
                if not sid:
                    continue
                n = st.find("name")
                ppr = st.find("pPr")
                outline = None
                is_list = None
                num_id = None
                ilvl = None
                if ppr is not None:
                    ol = ppr.find("outlineLvl")
                    if ol is not None:
                        try:
                            outline = int(ol.get("val", "9"))
                        except ValueError:
                            outline = None
                    num = ppr.find("numPr")
                    if num is not None:
                        nid = num.find("numId")
                        is_list = not (nid is not None and nid.get("val") == "0")
                        if nid is not None:
                            num_id = nid.get("val")
                        il = num.find("ilvl")
                        if il is not None:
                            ilvl = il.get("val")
                b = st.find("basedOn")
                raw[sid] = StyleInfo((n.get("val") if n is not None else sid) or sid, outline, is_list,
                                     b.get("val") if b is not None else None, num_id, ilvl)
    # resolve inheritance (with a loop guard)
    for sid, info in raw.items():
        seen = {sid}
        cur = info
        while (info.outline is None or info.is_list is None or (info.is_list and info.num_id is None)) \
                and cur.based_on and cur.based_on not in seen:
            seen.add(cur.based_on)
            cur = raw.get(cur.based_on)
            if cur is None:
                break
            if info.outline is None:
                info.outline = cur.outline
            if info.is_list is None:
                info.is_list = cur.is_list
            if info.is_list and info.num_id is None and cur.is_list:
                info.num_id = cur.num_id
            if info.ilvl is None:
                info.ilvl = cur.ilvl
    return raw


def _numbering(pkg: Package, main: str) -> Dict[str, Dict[str, str]]:
    """OZ-045: numId -> {ilvl: numFmt} from numbering.xml (bullet vs numbered lists)."""
    for _rid, rtype, target, ext in pkg.rels(main):
        if rtype != "numbering" or ext:
            continue
        root = pkg.xml(target)
        if root is None:
            return {}
        abstract: Dict[str, Dict[str, str]] = {}
        for an in root.findall("abstractNum"):
            levels = {}
            for lv in an.findall("lvl"):
                nf = lv.find("numFmt")
                if nf is not None:
                    levels[lv.get("ilvl", "0")] = nf.get("val", "")
            abstract[an.get("abstractNumId", "")] = levels
        out: Dict[str, Dict[str, str]] = {}
        for n in root.findall("num"):
            aid = n.find("abstractNumId")
            levels = dict(abstract.get(aid.get("val", "") if aid is not None else "", {}))
            for ov in n.findall("lvlOverride"):
                lv = ov.find("lvl")
                nf = lv.find("numFmt") if lv is not None else None
                if nf is not None:
                    levels[ov.get("ilvl", "0")] = nf.get("val", "")
            out[n.get("numId", "")] = levels
        return out
    return {}


def _list_marker(ctx: "_Ctx", num_id, ilvl: str) -> str:
    fmt = ctx.numbering.get(num_id or "", {}).get(ilvl)
    if fmt is None or fmt in ("bullet", "none", ""):
        return "- "
    return "1. "


def _heading_level(style_id: str, styles: Dict[str, StyleInfo]) -> int:
    info = styles.get(style_id)
    name = (info.name if info else style_id).lower().replace(" ", "")
    if name == "title":
        return 1
    if info is not None and info.outline is not None and 0 <= info.outline <= 8:
        return min(info.outline + 1, 6)
    for prefix in ("heading", "başlık", "baslik", "titre", "überschrift", "titulo", "título"):
        if name.startswith(prefix):
            rest = name[len(prefix):]
            if rest.isdigit():
                return min(int(rest), 6)
    return 0


def _sdt_info(sdt):
    """(kind, label, checked) of a content control; kind '' for plain/structural controls."""
    pr = sdt.find("sdtPr")
    if pr is None:
        return "", "", None
    label = ""
    for name in ("alias", "tag"):
        el = pr.find(name)
        if el is not None and el.get("val"):
            label = one_line(el.get("val"))
            break
    cb = pr.find("checkbox")
    if cb is not None:
        c = cb.find("checked")
        v = (c.get("val", "1") if c is not None else "0").lower()
        return "checkbox", label, v in ("1", "true", "on")
    for kind in ("dropDownList", "comboBox", "date", "text"):
        if pr.find(kind) is not None:
            return kind, label, None
    return "", label, None


def _sdt_inline(sdt, inner: str) -> str:  # OZ-050-forms
    kind, label, checked = _sdt_info(sdt)
    pr = sdt.find("sdtPr")
    if kind == "checkbox":
        box = "[x]" if checked else "[ ]"
        return f"{label} {box}" if label else box
    if not kind:
        return inner
    if pr is not None and pr.find("showingPlcHdr") is not None:
        inner = ""  # placeholder text is not a value
    inner = inner.strip() or "-"
    return f"[{label}: {inner}]" if label else f"[{inner}]"


def _legacy_field(ff) -> str:  # OZ-050-forms
    """Legacy (fldChar/ffData) form field: checkbox state or chosen dropdown entry."""
    name_el = ff.find("name")
    name = one_line(name_el.get("val", "")) if name_el is not None else ""
    cb = ff.find("checkBox")
    if cb is not None:
        c = cb.find("checked")
        d = cb.find("default")
        node = c if c is not None else d
        on = node is not None and node.get("val", "1").lower() in ("1", "true", "on")
        box = "[x]" if on else "[ ]"
        return f"{name} {box}" if name else box
    dd = ff.find("ddList")
    if dd is not None:
        entries = [e.get("val", "") for e in dd.findall("listEntry")]
        res = dd.find("result") if dd.find("result") is not None else dd.find("default")
        try:
            idx = int(res.get("val", "0")) if res is not None else 0
        except ValueError:
            idx = 0
        val = one_line(entries[idx]) if 0 <= idx < len(entries) else "-"
        return f"[{name}: {val}]" if name else f"[{val}]"
    return ""



def _runs_text(el, ctx: _Ctx, mode: str = "") -> str:
    """Collect text in document order; mode is '', 'ins' or 'del'."""
    out: List[str] = []

    def emit(s: str, m: str) -> None:
        if not s:
            return
        if m == "ins":
            out.append("{++" + s + "++}")
        elif m == "del":
            out.append("{--" + s + "--}")
        else:
            out.append(s)

    def walk(node, m: str) -> None:
        for ch in node:
            tag = ch.tag
            if tag in ("t",):
                emit(ch.text or "", m)
            elif tag == "delText":
                emit(ch.text or "", "del")
            elif tag == "tab":
                emit("\t", m)
            elif tag in ("br", "cr"):
                emit("\u21b5", m)  # soft line break: shown, stays on one line
            elif tag == "noBreakHyphen":
                emit("-", m)
            elif tag == "AlternateContent":
                choice = ch.find("Choice")
                if choice is None:
                    choice = ch.find("Fallback")
                if choice is not None:
                    walk(choice, m)
            elif tag in ("ins", "moveTo"):
                walk(ch, "ins")
            elif tag in ("del", "moveFrom"):
                walk(ch, "del")
            elif tag == "hyperlink":
                before = len(out)
                walk(ch, m)
                rid = ch.get("r:id")
                if rid and rid in ctx.rels and ctx.rels[rid][2]:
                    url = one_line(ctx.rels[rid][1])
                    label = "".join(out[before:])
                    if url and url not in label:
                        out.append(f" <{url}>")
            elif tag in ("footnoteReference", "endnoteReference"):
                out.append(f"[^{ch.get('id', '?')}]")
            elif tag == "drawing" or tag == "pict":
                art = smartart_text(ctx.pkg, ctx.rels, ch)
                if art is not None:
                    out.append(f"[smartart: {one_line(art)}]")
                    continue
                desc = ""
                for dp in ch.iter("docPr"):
                    desc = dp.get("descr") or dp.get("title") or dp.get("name") or ""
                    break
                out.append(image_line(one_line(desc), image_tag(ctx.pkg, ctx.rels, ch)))  # OZ-060
                # text boxes inside drawings
                for tb in ch.iter("txbxContent"):
                    inner = " / ".join(p for p in (_runs_text(p, ctx) for p in tb.iter("p")) if p)
                    if inner:
                        out.append(f" [textbox: {inner}]")
            elif tag == "fldChar":
                ff = ch.find("ffData")
                if ff is not None:
                    out.append(_legacy_field(ff))  # OZ-050-forms
            elif tag == "sdt":
                before = len(out)
                content = ch.find("sdtContent")
                if content is not None:
                    walk(content, m)
                inner = "".join(out[before:])
                del out[before:]
                out.append(_sdt_inline(ch, inner))
            elif tag in ("instrText", "delInstrText", "rPr", "pPr", "commentReference",
                         "annotationRef", "footnoteRef", "endnoteRef", "proofErr", "bookmarkStart",
                         "bookmarkEnd", "lastRenderedPageBreak"):
                continue
            elif tag == "commentRangeStart":
                continue
            else:
                walk(ch, m)

    walk(el, mode)
    return "".join(out)


def _paragraph(p, ctx: _Ctx) -> str:
    text = _paragraph_raw(p, ctx)
    return text


def _paragraph_raw(p, ctx: _Ctx) -> str:
    ppr = p.find("pPr")
    prefix = ""
    if ppr is not None:
        ps = ppr.find("pStyle")
        sid = ps.get("val", "") if ps is not None else ""
        level = _heading_level(sid, ctx.styles) if sid else 0
        num = ppr.find("numPr")
        style = ctx.styles.get(sid) if sid else None
        num_id = None
        if num is not None:
            nid = num.find("numId")
            if nid is not None and nid.get("val") == "0":
                num = None
            elif nid is not None:
                num_id = nid.get("val")
            elif style is not None:
                num_id = style.num_id
        elif style is not None and style.is_list:
            num = ppr  # style-level numbering
            num_id = style.num_id
        if level:
            prefix = "#" * level + " "
        elif num is not None:
            ilvl = num.find("ilvl") if num is not ppr else None
            raw_lvl = ilvl.get("val", "0") if ilvl is not None else ((style.ilvl if style is not None else None) or "0")
            try:
                depth = int(raw_lvl)
            except ValueError:
                depth = 0
            prefix = "  " * depth + _list_marker(ctx, num_id, str(depth))
    text = one_line(_runs_text(p, ctx))  # content can never create a line of its own
    if not text.strip():
        return ""
    if not prefix and text.startswith("#"):
        text = "\\" + text  # a literal '#' paragraph must not look like a heading/section
    return prefix + text


WRAPPERS = ("sdt", "customXml", "smartTag")


def _unwrap(container, wanted: str):
    """Children named `wanted`, looking through content controls and custom XML."""
    for ch in container:
        if ch.tag == wanted:
            yield ch
        elif ch.tag in WRAPPERS:
            inner = ch.find("sdtContent") if ch.tag == "sdt" else ch
            if inner is not None:
                yield from _unwrap(inner, wanted)
        elif ch.tag in ("ins", "moveTo", "del", "moveFrom"):  # tracked row insert/delete
            yield from _unwrap(ch, wanted)


def _table(tbl, ctx: _Ctx) -> List[str]:
    rows = []
    for tr in _unwrap(tbl, "tr"):
        cells = []
        for tc in _unwrap(tr, "tc"):
            parts = []
            for child in tc:
                if child.tag == "p":
                    t = _paragraph(child, ctx)
                    if t:
                        parts.append(t)
                elif child.tag == "tbl":
                    parts.extend(_table(child, ctx))
                elif child.tag == "sdt":
                    content = child.find("sdtContent")
                    if content is not None:
                        parts.extend(_block(content, ctx))
            cells.append(" / ".join(parts).replace("|", "\\|").replace("\n", " "))
        rows.append("| " + " | ".join(cells) + " |")
    return rows


def _block(container, ctx: _Ctx) -> List[str]:
    lines: List[str] = []
    for child in container:
        tag = child.tag
        if tag == "p":
            t = _paragraph(child, ctx)
            if t:
                lines.append(t)
        elif tag == "tbl":
            lines.extend(_table(child, ctx))
        elif tag == "AlternateContent":
            choice = child.find("Choice")
            if choice is None:
                choice = child.find("Fallback")
            if choice is not None:
                lines.extend(_block(choice, ctx))
        elif tag in ("sdt", "customXml", "smartTag"):
            content = child.find("sdtContent") if tag == "sdt" else child
            if content is not None:
                sub = _block(content, ctx)
                if tag == "sdt":  # OZ-050-forms: control label / checkbox state on block-level controls
                    kind, label, checked = _sdt_info(child)
                    if kind == "checkbox":
                        pre = ("[x]" if checked else "[ ]") + (f" {label}" if label else "")
                        sub = [pre + " " + sub[0]] + sub[1:] if sub else [pre]
                    elif kind and label and sub:
                        sub[0] = f"[{label}] " + sub[0]
                lines.extend(sub)
        elif tag in ("ins", "moveTo"):
            for t in _block(child, ctx):
                lines.append("{++" + t + "++}")
        elif tag in ("del", "moveFrom"):
            for t in _block(child, ctx):
                lines.append("{--" + t + "--}")
    return lines


TRACK_TAGS = ("ins", "del", "moveFrom", "moveTo")
_HF_TYPE = {"default": "default", "first": "first page", "even": "even pages"}


def _header_footer_sections(root, parts: Dict[str, Tuple[str, List[str]]]) -> Tuple[List[Section], List[Section]]:
    """Name headers/footers by their role in the page setup (sectPr), never by part file name,
    so re-saving a file (header1.xml -> header2.xml) does not look like a change."""
    sects = list(root.iter("sectPr"))
    multi = len(sects) > 1
    out = {"header": [], "footer": []}
    used = set()
    for n, sp in enumerate(sects, 1):
        for kind in ("header", "footer"):
            for ref in sp.findall(kind + "Reference"):
                rid = ref.get("r:id")
                if rid not in parts or parts[rid][0] != kind:
                    continue
                used.add(rid)
                lines = parts[rid][1]
                if not lines:
                    continue
                label = _HF_TYPE.get(ref.get("type", "default"), one_line(ref.get("type", "default")))
                if multi:
                    label += f", section {n}"
                out[kind].append((f"{kind.capitalize()} ({label})", lines))
    for rid, (kind, lines) in parts.items():  # not referenced by any section
        if rid not in used and lines:
            out[kind].append((f"{kind.capitalize()} (unreferenced)", lines))
    return out["header"], out["footer"]


def load(pkg: Package, main: str) -> List[Section]:
    styles = _style_names(pkg, main)
    numbering = _numbering(pkg, main)
    sections: List[Section] = []
    root = pkg.xml(main)
    body = root.find("body")
    ctx = _Ctx(pkg, main, styles, numbering)
    sections.append(("Body", _block(body, ctx) if body is not None else []))

    hf_parts: Dict[str, Tuple[str, List[str]]] = {}  # rId -> (kind, lines)
    tracked = any(el.tag in TRACK_TAGS for el in root.iter())
    notes: Dict[str, List[str]] = {"footnotes": [], "endnotes": []}
    comments: List[str] = []
    for _rid, rtype, target, ext in pkg.rels(main):
        if ext:
            continue
        if rtype in ("header", "footer"):
            r = pkg.xml(target)
            if r is None:
                continue
            if not tracked and any(el.tag in TRACK_TAGS for el in r.iter()):
                tracked = True
            hf_parts[_rid] = (rtype, _block(r, _Ctx(pkg, target, styles, numbering)))
        elif rtype in ("footnotes", "endnotes"):
            r = pkg.xml(target)
            if r is None:
                continue
            if not tracked and any(el.tag in TRACK_TAGS for el in r.iter()):
                tracked = True
            nctx = _Ctx(pkg, target, styles, numbering)
            tag = rtype[:-1]
            for note in r.findall(tag):
                if note.get("type") in ("separator", "continuationSeparator", "continuationNotice"):
                    continue
                txt = " ".join(_block(note, nctx)).strip()
                if txt:
                    notes[rtype].append(f"[^{note.get('id', '?')}]: {txt}")
        elif rtype == "comments":
            r = pkg.xml(target)
            if r is None:
                continue
            cctx = _Ctx(pkg, target, styles, numbering)
            for cm in r.findall("comment"):
                who = cm.get("author", "")
                txt = " ".join(_block(cm, cctx)).strip()
                comments.append(f"comment {cm.get('id', '?')} ({one_line(who)}): {txt}")
    headers, footers = _header_footer_sections(root, hf_parts)
    sections.extend(headers)
    sections.extend(footers)
    if notes["footnotes"]:
        sections.append(("Footnotes", notes["footnotes"]))
    if notes["endnotes"]:
        sections.append(("Endnotes", notes["endnotes"]))
    if comments:
        sections.append(("Comments", comments))
    return sections, tracked


def dump(sections: List[Section], title: Optional[str] = "Document") -> str:
    out: List[str] = []
    for name, lines in sections:
        if out:
            out.append("")
        out.append(f"## {name}")
        out.extend(lines)
    return "\n".join(out) + "\n"
