"""Extra comparisons beyond cell values: formatting, rules, charts, macros.

Pure functions; nothing here touches diff.py/render.py. The integration step
calls the interface below and merges the returned meta lines and warnings.

PUBLIC INTERFACE (for the integration agent)
============================================

``diff_extras(old_wb, new_wb, formatting=False) -> ExtrasResult``
    ``old_wb``/``new_wb`` are ``xlsx.Workbook`` objects produced by
    ``xlsx.load`` (they keep a reference to their ``Package`` and, per sheet,
    the sheet part name, so no re-opening is needed). Returns ``ExtrasResult``:

    * ``.sheets``: ``{sheet name: [(op, text), ...]}``  - same ``(op, text)``
      shape as ``SheetDiff.meta`` in diff.py; ``op`` is ``"+"`` (added),
      ``"-"`` (removed) or ``"~"`` (changed). Only sheets that exist on both
      sides are compared; sheets with nothing to report are absent.
    * ``.workbook``: ``[(op, text)]`` for workbook-level items (macro project).
    * ``.warnings``: ``[(code, location)]`` - codes ``"validation-removed"``
      (location ``"Sheet!A1:A10"``) and ``"macros-changed"`` (location is the
      vbaProject.bin part name). Callers map them to their own Warning type.

    Text prefixes: ``format C3: ...`` (OZ-048), ``data validation A1:A9: ...``
    and ``conditional format A1:A9: ...`` (OZ-049), ``chart 'Title': ...``
    (OZ-050), ``macro project ...`` (OZ-051).
    ``formatting=False`` (default) never reads styles or cell style ids, so
    large workbooks pay nothing; rules, charts and macros are always compared.

``compare_workbook_extras(old_data, new_data, formatting=False) -> ExtrasResult``
    Convenience: takes raw ``bytes`` of two .xlsx files (``b""`` = missing).

``diff_macros(old_pkg, new_pkg) -> ([(op, text)], [(code, location)])``
    For ANY OOXML kind (xlsm/docm/pptm). Takes ``ooxml.Package`` objects
    (``None`` = no file). Macro code is never executed or decompressed; only
    size, sha256 and (best effort, from the OLE directory) module names.

``chart_summary(pkg, chart_part) -> ChartInfo``  (shared with pptx)
    Parse one ``/xl|ppt/charts/chartN.xml`` part into title, chart kind and
    series (name, value/category references, cached values).
``diff_charts(old_charts, new_charts) -> [(op, text)]``
    Compare two lists of ``ChartInfo`` (paired by title, then by position).
    pptx usage: for each slide, resolve ``pkg.rels(slide_part)`` entries whose
    type is ``"chart"`` -> ``chart_summary(pkg, target)``; collect per slide;
    call ``diff_charts`` and prefix the lines with the slide label.
``sheet_charts(pkg, sheet_part) -> [ChartInfo]``
    Charts placed on a worksheet/chartsheet (via its drawing parts).
"""

from __future__ import annotations

import hashlib
import re
import struct
from dataclasses import dataclass, field
from typing import Dict, List, Optional, Tuple

from .ooxml import DocDiffError, Package, iterparse_safe, local, xml_errors
from .formula import make_addr, split_addr
from .textsafe import one_line
from .xlsx import Workbook, _drop_finished

Meta = Tuple[str, str]
Warn = Tuple[str, str]

MAX_FORMAT_CHANGES = 500      # per sheet; the rest is summarised in one line
MAX_CACHE_POINTS = 200        # cached chart points kept per series
MAX_CHARTS_PER_SHEET = 200


@dataclass
class ExtrasResult:
    sheets: Dict[str, List[Meta]] = field(default_factory=dict)
    workbook: List[Meta] = field(default_factory=list)
    warnings: List[Warn] = field(default_factory=list)

    def __bool__(self) -> bool:
        return bool(self.sheets or self.workbook or self.warnings)


# ---------------------------------------------------------------------------
# OZ-048  cell formatting (number format, bold/italic, font colour, fill)
# ---------------------------------------------------------------------------
_BUILTIN_FMT = {
    0: "General", 1: "0", 2: "0.00", 3: "#,##0", 4: "#,##0.00", 9: "0%", 10: "0.00%",
    11: "0.00E+00", 12: "# ?/?", 13: "# ??/??", 14: "date (m/d/yyyy)", 15: "d-mmm-yy",
    16: "d-mmm", 17: "mmm-yy", 18: "h:mm AM/PM", 19: "h:mm:ss AM/PM", 20: "h:mm",
    21: "h:mm:ss", 22: "m/d/yyyy h:mm", 37: "#,##0 ;(#,##0)", 38: "#,##0 ;[Red](#,##0)",
    39: "#,##0.00;(#,##0.00)", 40: "#,##0.00;[Red](#,##0.00)", 45: "mm:ss", 46: "[h]:mm:ss",
    47: "mm:ss.0", 48: "##0.0E+0", 49: "@",
}

# (number format, bold, italic, font colour, fill)
StyleDesc = Tuple[str, bool, bool, str, str]
_DEFAULT_DESC: StyleDesc = ("General", False, False, "auto", "none")


def _color(el) -> str:
    if el is None:
        return "auto"
    rgb = el.get("rgb")
    if rgb:
        rgb = rgb.upper()
        return "#" + (rgb[2:] if len(rgb) == 8 and rgb.startswith("FF") else rgb)
    if el.get("theme") is not None:
        tint = el.get("tint")
        return f"theme:{el.get('theme')}" + (f"{'+' if not tint.startswith('-') else ''}{tint[:5]}" if tint and tint not in ("0", "0.0") else "")
    if el.get("indexed") is not None:
        return f"indexed:{el.get('indexed')}"
    return "auto"


def _flag(el) -> bool:
    return el is not None and el.get("val", "1") not in ("0", "false")


class StyleTable:
    """cellXfs index -> StyleDesc (OZ-048), built lazily from styles.xml."""

    def __init__(self, pkg: Optional[Package], styles_part: Optional[str]):
        self.descs: List[StyleDesc] = []
        if pkg is None or not styles_part:
            return
        root = pkg.xml(styles_part)
        if root is None:
            return
        codes: Dict[int, str] = {}
        nf = root.find("numFmts")
        if nf is not None:
            for f in nf.findall("numFmt"):
                try:
                    codes[int(f.get("numFmtId", "-1"))] = f.get("formatCode", "")
                except ValueError:
                    pass
        fonts = []
        fe = root.find("fonts")
        for f in (fe.findall("font") if fe is not None else []):
            fonts.append((_flag(f.find("b")), _flag(f.find("i")), _color(f.find("color"))))
        fills = []
        le = root.find("fills")
        for f in (le.findall("fill") if le is not None else []):
            pf = f.find("patternFill")
            if pf is None:
                fills.append("gradient" if f.find("gradientFill") is not None else "none")
                continue
            pt = pf.get("patternType", "none")
            if pt == "none":
                fills.append("none")
            elif pt == "solid":
                fills.append(_color(pf.find("fgColor")))
            else:
                fills.append(f"{pt} {_color(pf.find('fgColor'))}")
        xfs = root.find("cellXfs")
        for xf in (xfs.findall("xf") if xfs is not None else []):
            try:
                nid = int(xf.get("numFmtId", "0"))
            except ValueError:
                nid = 0
            code = codes.get(nid) or _BUILTIN_FMT.get(nid) or f"builtin #{nid}"
            try:
                b, i, fc = fonts[int(xf.get("fontId", "0"))]
            except (ValueError, IndexError):
                b, i, fc = False, False, "auto"
            try:
                fill = fills[int(xf.get("fillId", "0"))]
            except (ValueError, IndexError):
                fill = "none"
            self.descs.append((code, b, i, fc, fill))

    def desc(self, idx: int) -> StyleDesc:
        if 0 <= idx < len(self.descs):
            return self.descs[idx]
        return self.descs[0] if self.descs else _DEFAULT_DESC


def _cell_style_ids(pkg: Package, part: str) -> Dict[Tuple[int, int], int]:
    """Stream a sheet and return {(row, col): style index} for styled (s != 0) cells."""
    out: Dict[Tuple[int, int], int] = {}
    if not part or not pkg.has(part):
        return out
    data = pkg.read(part)
    row_no = col_no = 0
    sheet_data = None
    with xml_errors(part):
        for ev, el in iterparse_safe(data, part):
            tag = local(el.tag) if isinstance(el.tag, str) else ""
            if ev == "start":
                if tag == "sheetData":
                    sheet_data = el
                elif tag == "row":
                    try:
                        row_no = int(el.get("r") or row_no + 1)
                    except ValueError:
                        row_no += 1
                    col_no = 0
                continue
            if tag == "c":
                ref = el.get("r")
                if ref:
                    try:
                        row_no, col_no = split_addr(ref)
                    except ValueError:
                        col_no += 1
                else:
                    col_no += 1
                s = el.get("s")
                if s and s != "0":
                    try:
                        out[(row_no, col_no)] = int(s)
                    except ValueError:
                        pass
                el.clear()
            elif tag == "row":
                el.clear()
                _drop_finished(sheet_data, el)
    return out


def _fmt_changes(old_wb: Workbook, new_wb: Workbook, name: str) -> List[Meta]:  # OZ-048
    so, sn = old_wb.sheet(name), new_wb.sheet(name)
    if so is None or sn is None or not so.part or not sn.part or old_wb.pkg is None or new_wb.pkg is None:
        return []
    ids_o = _cell_style_ids(old_wb.pkg, so.part)
    ids_n = _cell_style_ids(new_wb.pkg, sn.part)
    if not ids_o and not ids_n:
        return []
    to = StyleTable(old_wb.pkg, old_wb.styles_part)
    tn = StyleTable(new_wb.pkg, new_wb.styles_part)
    d0o, d0n = to.desc(0), tn.desc(0)
    out: List[Meta] = []
    extra = 0
    for key in sorted(set(ids_o) | set(ids_n)):
        a = to.desc(ids_o[key]) if key in ids_o else d0o
        b = tn.desc(ids_n[key]) if key in ids_n else d0n
        if a == b:
            continue
        if len(out) >= MAX_FORMAT_CHANGES:
            extra += 1
            continue
        parts = []
        if a[0] != b[0]:
            parts.append(f"number format {a[0]!r} \u2192 {b[0]!r}".replace("'", '"'))
        if a[1] != b[1]:
            parts.append(f"bold {'on' if a[1] else 'off'} \u2192 {'on' if b[1] else 'off'}")
        if a[2] != b[2]:
            parts.append(f"italic {'on' if a[2] else 'off'} \u2192 {'on' if b[2] else 'off'}")
        if a[3] != b[3]:
            parts.append(f"font color {a[3]} \u2192 {b[3]}")
        if a[4] != b[4]:
            parts.append(f"fill {a[4]} \u2192 {b[4]}")
        out.append(("~", f"format {make_addr(*key)}: " + ", ".join(parts)))
    if extra:
        out.append(("~", f"format: ... and {extra} more cell(s) with format changes"))
    return out


# ---------------------------------------------------------------------------
# OZ-049  data validation + conditional formatting
# ---------------------------------------------------------------------------
def _dv_desc(r) -> str:
    _sq, typ, op, f1, f2 = r
    bits = [typ] + ([op] if op else []) + [f for f in (f1, f2) if f]
    return " ".join(bits)


def _cf_desc(r) -> str:
    _sq, typ, op, fs, extra = r
    bits = [typ or "?"] + ([op] if op else []) + ([fs] if fs else []) + ([extra] if extra else [])
    return " ".join(bits)


def _rule_diff(old, new, label: str, desc, sheet: str, warn_code: Optional[str], warns: List[Warn]) -> List[Meta]:
    def group(rules):
        g: Dict[str, List[str]] = {}
        for r in rules:
            g.setdefault(r[0].upper(), []).append(desc(r))
        return {k: sorted(v) for k, v in g.items()}

    go, gn = group(old), group(new)
    out: List[Meta] = []
    for sq in sorted(set(go) | set(gn)):
        a, b = go.get(sq, []), gn.get(sq, [])
        if a == b:
            continue
        if len(a) == 1 and len(b) == 1:
            out.append(("~", f"{label} {sq}: {a[0]} \u2192 {b[0]}"))
            continue
        rem, add = list(a), []
        for x in b:
            if x in rem:
                rem.remove(x)
            else:
                add.append(x)
        for x in rem:
            out.append(("-", f"{label} {sq}: {x}"))
            if warn_code:
                warns.append((warn_code, f"{sheet}!{sq}"))
        for x in add:
            out.append(("+", f"{label} {sq}: {x}"))
    return out


# ---------------------------------------------------------------------------
# OZ-050  charts (shared by xlsx and pptx)
# ---------------------------------------------------------------------------
@dataclass
class SeriesInfo:
    name: str = ""            # cached/literal name (or the reference when no cache)
    name_ref: str = ""
    val_ref: str = ""         # values (c:val) or Y values (scatter/bubble)
    cat_ref: str = ""         # categories (c:cat) or X values (scatter)
    val_cache: List[str] = field(default_factory=list)
    cat_cache: List[str] = field(default_factory=list)


@dataclass
class ChartInfo:
    title: str = ""
    kind: str = ""            # e.g. "bar", "line", "bar+line"
    series: List[SeriesInfo] = field(default_factory=list)
    part: str = ""


def _pts(cache) -> List[str]:
    if cache is None:
        return []
    out: Dict[int, str] = {}
    for pt in cache.findall("pt"):
        try:
            i = int(pt.get("idx", "-1"))
        except ValueError:
            continue
        v = pt.find("v")
        if 0 <= i < MAX_CACHE_POINTS:
            out[i] = (v.text or "") if v is not None else ""
    if not out:
        return []
    return [out.get(i, "") for i in range(max(out) + 1)]


_PLAIN_SHEET = re.compile(r"^[A-Za-z_][A-Za-z0-9_.]*$")
_CELLISH = re.compile(r"^(?:[A-Za-z]{1,3}\d+|[Rr]\d*[Cc]\d*|[Rr]|[Cc])$")


def _norm_ref(f: str) -> str:
    """OZ-050: drop needless quotes around a sheet name ('Data'!$B$1 == Data!$B$1)."""
    if f.startswith("'") and "'!" in f:
        i = f.index("'!")
        name = f[1:i]
        if "'" not in name and _PLAIN_SHEET.match(name) and not _CELLISH.match(name):
            return name + f[i + 1:]
    return f


def _ref_and_cache(el) -> Tuple[str, List[str]]:
    """(formula, cached points) of a c:cat / c:val / c:xVal / c:yVal / c:tx element."""
    if el is None:
        return "", []
    for kind in ("numRef", "strRef", "multiLvlStrRef"):
        r = el.find(kind)
        if r is not None:
            f = r.find("f")
            cache = r.find("numCache")
            if cache is None:
                cache = r.find("strCache")
            if cache is None:
                cache = r.find("multiLvlStrCache")
            return (_norm_ref((f.text or "").strip()) if f is not None else ""), _pts(cache)
    for kind in ("numLit", "strLit"):
        r = el.find(kind)
        if r is not None:
            return "", _pts(r)
    return "", []


def _title_text(chart_el) -> str:
    t = chart_el.find("title")
    if t is None:
        return ""
    tx = t.find("tx")
    if tx is not None:
        rich = tx.find("rich")
        if rich is not None:
            paras = []
            for p in rich.iter("p"):
                paras.append("".join((x.text or "") for x in p.iter("t")))
            return " ".join(s for s in (q.strip() for q in paras) if s)
        ref, cache = _ref_and_cache(tx)
        if cache:
            return " ".join(cache).strip()
        return ref
    return ""


def chart_summary(pkg: Package, chart_part: str) -> ChartInfo:
    """OZ-050: summarise one chart part (xlsx and pptx share this)."""
    root = pkg.xml(chart_part)
    info = ChartInfo(part=chart_part)
    if root is None:
        return info
    chart = root.find("chart")
    if chart is None:
        return info
    info.title = _title_text(chart)
    plot = chart.find("plotArea")
    if plot is None:
        return info
    kinds = []
    for ch in plot:
        if ch.tag.endswith("Chart"):
            kinds.append(ch.tag[: -len("Chart")] or ch.tag)
            for ser in ch.findall("ser"):
                s = SeriesInfo()
                tx = ser.find("tx")
                if tx is not None:
                    ref, cache = _ref_and_cache(tx)
                    v = tx.find("v")
                    s.name_ref = ref
                    s.name = (" ".join(cache).strip() if cache else (v.text or "").strip() if v is not None else ref)
                if ser.find("xVal") is not None or ser.find("yVal") is not None:
                    s.cat_ref, s.cat_cache = _ref_and_cache(ser.find("xVal"))
                    s.val_ref, s.val_cache = _ref_and_cache(ser.find("yVal"))
                else:
                    s.cat_ref, s.cat_cache = _ref_and_cache(ser.find("cat"))
                    s.val_ref, s.val_cache = _ref_and_cache(ser.find("val"))
                info.series.append(s)
                if len(info.series) >= 1000:
                    break
    info.kind = "+".join(dict.fromkeys(kinds))
    return info


def sheet_charts(pkg: Package, sheet_part: str) -> List[ChartInfo]:
    """OZ-050: charts drawn on a worksheet / chartsheet, in drawing order."""
    out: List[ChartInfo] = []
    if not sheet_part or not pkg.has(sheet_part):
        return out
    for _rid, rtype, dpart, ext in pkg.rels(sheet_part):
        if ext or rtype != "drawing" or not pkg.has(dpart):
            continue
        droot = pkg.xml(dpart)
        if droot is None:
            continue
        rmap = pkg.rel_map(dpart)
        for el in droot.iter("chart"):
            rid = el.get("r:id")
            if rid and rid in rmap and rmap[rid][0] == "chart" and not rmap[rid][2] and pkg.has(rmap[rid][1]):
                out.append(chart_summary(pkg, rmap[rid][1]))
                if len(out) >= MAX_CHARTS_PER_SHEET:
                    return out
    return out


def sheet_images(pkg: Package, sheet_part: str) -> List[Tuple[str, str]]:
    """OZ-060: pictures drawn on a worksheet as (name, '#hash' | 'linked' | '') in drawing order."""
    from .media import rel_tag

    out: List[Tuple[str, str]] = []
    if not sheet_part or not pkg.has(sheet_part):
        return out
    for _rid, rtype, dpart, ext in pkg.rels(sheet_part):
        if ext or rtype != "drawing" or not pkg.has(dpart):
            continue
        droot = pkg.xml(dpart)
        if droot is None:
            continue
        rmap = pkg.rel_map(dpart)
        for pic in droot.iter("pic"):
            name = ""
            for c in pic.iter("cNvPr"):
                name = one_line(c.get("name") or "")
                break
            tag = ""
            for blip in pic.iter("blip"):
                tag = rel_tag(pkg, rmap, blip.get("r:embed"), blip.get("r:link"))
                break
            out.append((name, tag))
            if len(out) >= MAX_CHARTS_PER_SHEET * 20:
                return out
    return out


def diff_images(old: List[Tuple[str, str]], new: List[Tuple[str, str]]) -> List[Meta]:
    """OZ-060: meta lines for picture changes (always on, independent of --formatting)."""
    out: List[Meta] = []

    def lbl(p: Tuple[str, str], i: int) -> str:
        return f"image '{p[0]}'" if p[0] else f"image #{i + 1}"

    for i, j in _pair(old, new, lambda p: p[0]):
        if i is None:
            out.append(("+", f"{lbl(new[j], j)} added {new[j][1]}".rstrip()))
        elif j is None:
            out.append(("-", f"{lbl(old[i], i)} removed {old[i][1]}".rstrip()))
        elif old[i][1] != new[j][1]:
            out.append(("~", f"{lbl(new[j], j)} changed {old[i][1] or '?'} \u2192 {new[j][1] or '?'}"))
        elif old[i][0] != new[j][0] and old[i][0] and new[j][0]:
            out.append(("~", f"image '{old[i][0]}' renamed \u2192 '{new[j][0]}'"))
    return out


def _lbl(c: ChartInfo, idx: int) -> str:
    return f"chart '{one_line(c.title)}'" if c.title else f"chart #{idx + 1}"


def _short(old: str, new: str) -> str:
    """Drop the sheet prefix from ``new`` when it equals ``old``'s."""
    if "!" in old and "!" in new and old.split("!", 1)[0] == new.split("!", 1)[0]:
        return new.split("!", 1)[1]
    return new


def _cache_txt(vals: List[str]) -> str:
    shown = ", ".join(vals[:8]) + (", ..." if len(vals) > 8 else "")
    return f"[{shown}]"


def _pair(old: List, new: List, key) -> List[Tuple[Optional[int], Optional[int]]]:
    """Pair by non-empty key (nth occurrence), then leftovers by position."""
    pairs: List[Tuple[Optional[int], Optional[int]]] = []
    used_n = set()
    left_o: List[int] = []
    seen: Dict[str, List[int]] = {}
    for j, n in enumerate(new):
        k = key(n)
        if k:
            seen.setdefault(k, []).append(j)
    for i, o in enumerate(old):
        k = key(o)
        if k and seen.get(k):
            j = seen[k].pop(0)
            used_n.add(j)
            pairs.append((i, j))
        else:
            left_o.append(i)
    left_n = [j for j in range(len(new)) if j not in used_n]
    for i, j in zip(left_o, left_n):
        pairs.append((i, j))
    for i in left_o[len(left_n):]:
        pairs.append((i, None))
    for j in left_n[len(left_o):]:
        pairs.append((None, j))
    pairs.sort(key=lambda p: (p[1] if p[1] is not None else 10**9, p[0] if p[0] is not None else 10**9))
    return pairs


def _series_label(s: SeriesInfo, idx: int) -> str:
    return f"series '{one_line(s.name)}'" if s.name else f"series #{idx + 1}"


def diff_charts(old_charts: List[ChartInfo], new_charts: List[ChartInfo]) -> List[Meta]:
    """OZ-050: meta lines for chart changes ("chart 'Gelir': series 'Q1' range A -> B")."""
    out: List[Meta] = []
    for i, j in _pair(old_charts, new_charts, lambda c: c.title):
        if i is None:
            c = new_charts[j]
            out.append(("+", f"{_lbl(c, j)} added ({c.kind or 'unknown'}, {len(c.series)} series)"))
            continue
        if j is None:
            c = old_charts[i]
            out.append(("-", f"{_lbl(c, i)} removed ({c.kind or 'unknown'}, {len(c.series)} series)"))
            continue
        o, n = old_charts[i], new_charts[j]
        lbl = _lbl(n, j)
        if o.title != n.title:
            out.append(("~", f"{lbl}: title '{one_line(o.title)}' \u2192 '{one_line(n.title)}'"))
        if o.kind != n.kind:
            out.append(("~", f"{lbl}: type {o.kind or '?'} \u2192 {n.kind or '?'}"))
        for a, b in _pair(o.series, n.series, lambda s: s.name):
            if a is None:
                s = n.series[b]
                out.append(("+", f"{lbl}: {_series_label(s, b)} added (range {s.val_ref or 'literal'})"))
                continue
            if b is None:
                s = o.series[a]
                out.append(("-", f"{lbl}: {_series_label(s, a)} removed (range {s.val_ref or 'literal'})"))
                continue
            so, sn = o.series[a], n.series[b]
            sl = _series_label(sn, b)
            if so.name != sn.name:
                out.append(("~", f"{lbl}: series '{one_line(so.name)}' name \u2192 '{one_line(sn.name)}'"))
            if so.val_ref != sn.val_ref:
                out.append(("~", f"{lbl}: {sl} range {so.val_ref or 'literal'} \u2192 {_short(so.val_ref, sn.val_ref) or 'literal'}"))
            if so.cat_ref != sn.cat_ref:
                out.append(("~", f"{lbl}: {sl} categories {so.cat_ref or 'literal'} \u2192 {_short(so.cat_ref, sn.cat_ref) or 'literal'}"))
            if so.val_cache != sn.val_cache and (so.val_cache and sn.val_cache):  # OZ-050: compare caches only when both sides have one
                out.append(("~", f"{lbl}: {sl} cached values {_cache_txt(so.val_cache)} \u2192 {_cache_txt(sn.val_cache)}"))
            if so.cat_cache != sn.cat_cache and (so.cat_cache and sn.cat_cache):
                out.append(("~", f"{lbl}: {sl} cached categories {_cache_txt(so.cat_cache)} \u2192 {_cache_txt(sn.cat_cache)}"))
    return out


# ---------------------------------------------------------------------------
# OZ-051  macro detection (all OOXML kinds). Never executes or decodes code.
# ---------------------------------------------------------------------------
@dataclass
class MacroInfo:
    part: str
    size: int
    sha256: str
    modules: Optional[List[str]] = None   # None = could not be listed


_NOSTREAM = 0xFFFFFFFF
_MAX_DIR_ENTRIES = 10_000


def _vba_module_names(data: bytes) -> Optional[List[str]]:
    """Module (stream) names under the 'VBA' storage of an OLE file; None if unparsable.

    Reads only the compound-file directory (a table of names). The compressed
    source streams are never opened. Everything is bounds-checked.
    """
    try:
        if len(data) < 512 or data[:8] != b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1":
            return None
        shift = struct.unpack_from("<H", data, 0x1E)[0]
        if shift not in (9, 12):
            return None
        ss = 1 << shift
        first_dir = struct.unpack_from("<I", data, 0x30)[0]
        difat_start, n_difat = struct.unpack_from("<II", data, 0x44)
        fat_secs = [x for x in struct.unpack_from("<109I", data, 0x4C) if x != _NOSTREAM and x != 0xFFFFFFFE]

        def sector(sid: int) -> bytes:
            off = (sid + 1) * ss
            if off + ss > len(data):
                raise ValueError
            return data[off : off + ss]

        sid, count = difat_start, 0
        while n_difat and sid not in (_NOSTREAM, 0xFFFFFFFE) and count < min(n_difat, 4096):
            blk = sector(sid)
            ents = struct.unpack(f"<{ss // 4}I", blk)
            fat_secs += [x for x in ents[:-1] if x != _NOSTREAM and x != 0xFFFFFFFE]
            sid, count = ents[-1], count + 1
        fat: List[int] = []
        for fs in fat_secs[:16384]:
            fat += struct.unpack(f"<{ss // 4}I", sector(fs))
        chain: List[bytes] = []
        sid, hops = first_dir, 0
        while sid not in (_NOSTREAM, 0xFFFFFFFE) and hops <= _MAX_DIR_ENTRIES // (ss // 128) + 1:
            chain.append(sector(sid))
            sid = fat[sid]
            hops += 1
        dirdata = b"".join(chain)
        n = min(len(dirdata) // 128, _MAX_DIR_ENTRIES)
        ents = []
        for i in range(n):
            e = dirdata[i * 128 : (i + 1) * 128]
            nl = struct.unpack_from("<H", e, 64)[0]
            name = e[: max(nl - 2, 0)].decode("utf-16-le", "replace") if nl <= 64 else ""
            typ = e[66]
            left, right, child = struct.unpack_from("<III", e, 68)
            ents.append((name, typ, left, right, child))

        def walk(root: int) -> List[int]:
            seen, stack, res = set(), [root], []
            while stack:
                k = stack.pop()
                if k == _NOSTREAM or k >= n or k in seen:
                    continue
                seen.add(k)
                res.append(k)
                stack.append(ents[k][2])
                stack.append(ents[k][3])
            return res

        if not ents:
            return None
        for k in walk(ents[0][4]):
            if ents[k][0].upper() == "VBA" and ents[k][1] == 1:
                names = [
                    ents[m][0]
                    for m in walk(ents[k][4])
                    if ents[m][1] == 2 and ents[m][0] not in ("_VBA_PROJECT", "dir") and not ents[m][0].startswith("__SRP_")
                ]
                return sorted(set(names), key=str.lower)
        return []
    except (ValueError, IndexError, struct.error, DocDiffError):
        return None


def macro_info(pkg: Optional[Package]) -> Optional[MacroInfo]:
    """OZ-051: vbaProject.bin presence, size, sha256 and module names (or None)."""
    if pkg is None:
        return None
    part = None
    try:
        main = pkg.main_part()
        for _rid, rtype, target, ext in pkg.rels(main):
            if rtype == "vbaProject" and not ext and pkg.has(target):
                part = target
                break
    except DocDiffError:
        pass
    if part is None:
        for key in getattr(pkg, "_infos", {}):
            if key.endswith("vbaproject.bin"):
                part = key
                break
    if part is None:
        return None
    info = getattr(pkg, "_infos", {}).get(part.lstrip("/").lower())
    if info is not None:
        part = info.filename.lstrip("/")
    data = pkg.read(part)
    return MacroInfo(part=part, size=len(data), sha256=hashlib.sha256(data).hexdigest(), modules=_vba_module_names(data))


def _mods(m: MacroInfo) -> str:
    return ", ".join(one_line(x) for x in m.modules) if m.modules else "modules not listed" if m.modules is None else "no modules"


def diff_macros(old_pkg: Optional[Package], new_pkg: Optional[Package]) -> Tuple[List[Meta], List[Warn]]:
    """OZ-051: macro project added/changed/removed; added or changed -> 'macros-changed'."""
    a, b = macro_info(old_pkg), macro_info(new_pkg)
    metas: List[Meta] = []
    warns: List[Warn] = []
    if a is None and b is None:
        return metas, warns
    if a is None:
        metas.append(("+", f"macro project added ({b.part}, {b.size} bytes, sha256 {b.sha256[:16]}, modules: {_mods(b)})"))
        warns.append(("macros-changed", b.part))
    elif b is None:
        metas.append(("-", f"macro project removed ({a.part}, {a.size} bytes, sha256 {a.sha256[:16]})"))
    elif a.sha256 != b.sha256:
        line = f"macro project changed ({b.part}, {a.size} \u2192 {b.size} bytes, sha256 {a.sha256[:16]} \u2192 {b.sha256[:16]}"
        if a.modules is not None and b.modules is not None:
            add = [m for m in b.modules if m not in a.modules]
            rem = [m for m in a.modules if m not in b.modules]
            if add:
                line += f"; modules added: {', '.join(one_line(x) for x in add)}"
            if rem:
                line += f"; modules removed: {', '.join(one_line(x) for x in rem)}"
        metas.append(("~", line + ")"))
        warns.append(("macros-changed", b.part))
    return metas, warns


# ---------------------------------------------------------------------------
# Workbook entry points
# ---------------------------------------------------------------------------
def diff_extras(old_wb: Workbook, new_wb: Workbook, formatting: bool = False) -> ExtrasResult:
    """Compare formatting (opt-in), rules, charts and macros of two workbooks."""
    res = ExtrasResult()
    for sh in old_wb.sheets:
        other = new_wb.sheet(sh.name)
        if other is None:
            continue
        metas: List[Meta] = []
        # OZ-049
        metas += _rule_diff(sh.validations, other.validations, "data validation", _dv_desc, sh.name, "validation-removed", res.warnings)
        metas += _rule_diff(sh.cond_formats, other.cond_formats, "conditional format", _cf_desc, sh.name, None, res.warnings)
        # OZ-050
        if old_wb.pkg is not None and new_wb.pkg is not None:
            metas += diff_charts(sheet_charts(old_wb.pkg, sh.part), sheet_charts(new_wb.pkg, other.part))
        # OZ-060 (always on)
        if old_wb.pkg is not None and new_wb.pkg is not None:
            metas += diff_images(sheet_images(old_wb.pkg, sh.part), sheet_images(new_wb.pkg, other.part))
        # OZ-048 (only on request: it needs an extra pass over every sheet)
        if formatting:
            metas += _fmt_changes(old_wb, new_wb, sh.name)
        if metas:
            res.sheets[sh.name] = metas
    # OZ-051
    wm, ww = diff_macros(old_wb.pkg, new_wb.pkg)
    res.workbook += wm
    res.warnings += ww
    return res


def compare_workbook_extras(old_data: bytes, new_data: bytes, formatting: bool = False) -> ExtrasResult:
    """Same as diff_extras, from raw .xlsx bytes (``b""`` = file missing on that side)."""
    from . import xlsx as _x
    from .ooxml import detect_kind

    def wb(data: bytes, name: str) -> Workbook:
        if not data:
            return Workbook()
        pkg = Package(data, name)
        kind, main = detect_kind(pkg)
        if kind != "xlsx":
            raise DocDiffError(f"{name}: not a workbook")
        return _x.load(pkg, main)

    return diff_extras(wb(old_data, "old"), wb(new_data, "new"), formatting)
