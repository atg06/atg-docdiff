"""Excel workbook (.xlsx/.xlsm/.xltx/.xltm) model.

We read values *and* formulas (Excel caches the last calculated value next to
each formula), expand shared formulas, convert date serials using the cell's
number format, and collect the workbook structure an AI or a reviewer needs:
sheet order and visibility, defined names, tables, merged ranges, comments.
"""

from __future__ import annotations

import datetime as _dt
import posixpath
import xml.etree.ElementTree as ET
import re
from dataclasses import dataclass, field
from typing import Dict, List, Optional, Tuple

from .formula import make_addr, split_addr, translate
from .ooxml import MAX_TREE_ELEMENTS, DocDiffError, Package, iterparse_safe, local, text_of, xml_errors
from .textsafe import one_line

BUILTIN_DATE_FMTS = set(range(14, 23)) | set(range(27, 37)) | set(range(45, 48)) | set(range(50, 59))


@dataclass
class Cell:
    row: int
    col: int
    value: str                 # display form, e.g. '"text"', '42', 'TRUE', '#DIV/0!'
    formula: Optional[str] = None  # without leading '='

    @property
    def addr(self) -> str:
        return make_addr(self.row, self.col)

    def render(self) -> str:
        if self.formula is not None:
            return f"={self.formula}  \u2192 {self.value}" if self.value != "" else f"={self.formula}"
        return self.value


@dataclass
class Sheet:
    name: str
    state: str = "visible"   # visible | hidden | veryHidden
    kind: str = "worksheet"  # worksheet | chartsheet | dialogsheet | macrosheet
    cells: Dict[Tuple[int, int], Cell] = field(default_factory=dict)
    merged: List[str] = field(default_factory=list)
    comments: Dict[str, str] = field(default_factory=dict)
    tables: Dict[str, str] = field(default_factory=dict)  # name -> ref
    hidden_rows: set = field(default_factory=set)   # OZ-043: row numbers with hidden="1"
    hidden_cols: set = field(default_factory=set)   # OZ-043: column numbers with hidden="1"
    part: str = ""          # OZ-048/050: package part of the sheet XML (for lazy extras)
    # OZ-049: (sqref, type, operator, formula1, formula2)
    validations: List[Tuple[str, str, str, str, str]] = field(default_factory=list)
    # OZ-049: (sqref, type, operator, formulas joined by '; ', other attributes)
    cond_formats: List[Tuple[str, str, str, str, str]] = field(default_factory=list)


@dataclass
class Workbook:
    sheets: List[Sheet] = field(default_factory=list)
    names: Dict[str, str] = field(default_factory=dict)
    date1904: bool = False
    # OZ-048/050: kept so extras.py can lazily read styles/drawings (never used by plain diffs)
    pkg: Optional[Package] = field(default=None, repr=False, compare=False)
    styles_part: Optional[str] = field(default=None, repr=False, compare=False)

    def sheet(self, name: str) -> Optional[Sheet]:
        idx = self.__dict__.get("_index")
        if idx is None or idx[0] != len(self.sheets):
            idx = (len(self.sheets), {})
            for s in self.sheets:
                idx[1].setdefault(s.name, s)
            self.__dict__["_index"] = idx
        return idx[1].get(name)


_XESC = re.compile(r"_x([0-9A-Fa-f]{4})_")


def unescape_xstring(s: str) -> str:
    """Decode Excel's ST_Xstring escapes: '_x000D_' -> '\\r', '_x005F_x' -> '_x'."""
    if "_x" not in s:
        return s
    return _XESC.sub(lambda m: chr(int(m.group(1), 16)), s)


def quote(s: str) -> str:
    return '"' + s.replace("\\", "\\\\").replace('"', '\\"').replace("\n", "\\n").replace("\r", "\\r").replace("\t", "\\t") + '"'


def _is_date_format(code: str) -> bool:
    if not code or code.lower() == "general":
        return False
    s = re.sub(r'"[^"]*"', "", code)
    s = re.sub(r"\\.", "", s)
    s = re.sub(r"_.|\*.", "", s)
    elapsed = re.findall(r"\[([hms]+)\]", s, flags=re.I)
    s = re.sub(r"\[[^\]]*\]", "", s)
    section = s.split(";")[0]
    return bool(elapsed) or bool(re.search(r"[dmyhs]", section, flags=re.I))


def _has_time(code: str) -> bool:
    s = re.sub(r'"[^"]*"', "", code or "")
    s = re.sub(r"\\.", "", s)
    s = re.sub(r"\[(?![hms]+\])[^\]]*\]", "", s, flags=re.I)  # [$-en-US], [Red]... but keep [h]
    return bool(re.search(r"[hs]", s, flags=re.I))


def _elapsed(serial: float, code: str) -> Optional[str]:
    """[h]:mm:ss style formats show durations, not clock times."""
    m = re.search(r"\[(h+|m+|s+)\]", re.sub(r'"[^"]*"', "", code or ""), flags=re.I)
    if not m:
        return None
    total = round(abs(serial) * 86400)
    sign = "-" if serial < 0 else ""
    unit = m.group(1)[0].lower()
    if unit == "h":
        return f"{sign}{total // 3600}:{total % 3600 // 60:02d}:{total % 60:02d}"
    if unit == "m":
        return f"{sign}{total // 60}:{total % 60:02d}"
    return f"{sign}{total}"


def _serial_to_iso(serial: float, date1904: bool, code: str, builtin_id: int) -> str:
    el = _elapsed(serial, code) if code else None
    if el is None and builtin_id == 46:
        el = _elapsed(serial, "[h]:mm:ss")
    if el is not None:
        return el
    if not date1904 and 0 <= serial < 1 and not (_has_time(code) or builtin_id in (18, 19, 20, 21, 22, 45, 46, 47)):
        return "1900-01-00"  # what Excel shows for day zero
    if not date1904 and 60 <= serial < 61:
        # Excel's phantom 1900-02-29 (kept for Lotus compatibility)
        frac = serial - 60
        return "1900-02-29" + (f" {_dt.timedelta(seconds=round(frac * 86400))}" if frac else "")
    try:
        if date1904:
            base = _dt.datetime(1904, 1, 1)
        elif serial < 60:
            base = _dt.datetime(1899, 12, 31)  # before Excel's fake 1900-02-29
        else:
            base = _dt.datetime(1899, 12, 30)
        if serial < 0 or serial > 2_958_465:
            return _fmt_number(repr(serial))
        days = int(serial)
        frac = serial - days
        dt = base + _dt.timedelta(days=days, seconds=round(frac * 86400))
    except (OverflowError, ValueError):
        return _fmt_number(repr(serial))
    time_fmt = _has_time(code) or builtin_id in (18, 19, 20, 21, 22, 45, 46, 47)
    if serial < 1 and time_fmt:
        return dt.strftime("%H:%M:%S")
    if time_fmt or frac:
        return dt.strftime("%Y-%m-%d %H:%M:%S")
    return dt.strftime("%Y-%m-%d")


def _fmt_number(raw: str) -> str:
    """Canonical number text, so 1e+20 and 1E+020 (same value) compare equal."""
    raw = raw.strip()
    if raw.isdigit() and len(raw) < 16 and (raw[0] != "0" or raw == "0"):
        return raw  # fast path: plain integers are already canonical
    try:
        f = float(raw)
    except ValueError:
        return raw
    if f != f or f in (float("inf"), float("-inf")):
        return raw
    if f.is_integer() and abs(f) < 1e16:
        return str(int(f))
    return repr(f)


class _Styles:
    def __init__(self, pkg: Package, styles_part: Optional[str]):
        self.xf_fmt: List[int] = []
        self.codes: Dict[int, str] = {}
        if not styles_part:
            return
        root = pkg.xml(styles_part)
        if root is None:
            return
        nf = root.find("numFmts")
        if nf is not None:
            for f in nf.findall("numFmt"):
                try:
                    self.codes[int(f.get("numFmtId", "-1"))] = f.get("formatCode", "")
                except ValueError:
                    pass
        xfs = root.find("cellXfs")
        if xfs is not None:
            for xf in xfs.findall("xf"):
                try:
                    self.xf_fmt.append(int(xf.get("numFmtId", "0")))
                except ValueError:
                    self.xf_fmt.append(0)

    def date_format(self, style_idx: Optional[str]) -> Optional[Tuple[str, int]]:
        if style_idx is None:
            return None
        try:
            fid = self.xf_fmt[int(style_idx)]
        except (ValueError, IndexError):
            return None
        code = self.codes.get(fid, "")
        if fid in BUILTIN_DATE_FMTS and fid not in self.codes:
            return code, fid
        if code and _is_date_format(code):
            return code, fid
        return None


def _shared_strings(pkg: Package, part: Optional[str]) -> List[str]:
    """Streamed: workbooks can hold millions of unique strings."""
    if not part or not pkg.has(part):
        return []
    data = pkg.read(part)
    out: List[str] = []
    names: Dict[str, str] = {}

    def L(tag):
        n = names.get(tag)
        if n is None:
            n = names[tag] = local(tag) if isinstance(tag, str) else ""
        return n

    root = None
    with xml_errors(part):
        for ev, el in iterparse_safe(data, part, events=("start", "end")):
            if ev == "start":
                if root is None:
                    root = el
                continue
            if L(el.tag) != "si":
                continue
            out.append(unescape_xstring(_inline_text(el, L)))
            el.clear()
            if root is not None and len(root) and root[-1] is el:
                del root[-1]
    return out


def load(pkg: Package, main: str) -> Workbook:
    root = pkg.xml(main)
    wb = Workbook()
    wb.pkg = pkg
    pr = root.find("workbookPr")
    if pr is not None and pr.get("date1904", "").lower() in ("1", "true"):
        wb.date1904 = True

    rels = pkg.rel_map(main)
    sst_part = styles_part = None
    for _rid, (rtype, target, ext) in rels.items():
        if ext:
            continue
        if rtype == "sharedStrings":
            sst_part = target
        elif rtype == "styles":
            styles_part = target
    wb.styles_part = styles_part
    strings = _shared_strings(pkg, sst_part)
    styles = _Styles(pkg, styles_part)

    sheet_names: List[str] = []
    sheets_el = root.find("sheets")
    for s in (sheets_el.findall("sheet") if sheets_el is not None else []):
        name = s.get("name", "?")
        sheet_names.append(name)
        sh = Sheet(name=name, state=s.get("state", "visible"))
        rid = s.get("r:id")
        if rid and rid in rels and not rels[rid][2]:
            rtype, target, _ = rels[rid]
            sh.part = target
            if rtype in ("chartsheet", "dialogsheet", "xlMacrosheet", "xlIntlMacrosheet"):
                sh.kind = {"chartsheet": "chartsheet", "dialogsheet": "dialogsheet"}.get(rtype, "macrosheet")
            else:
                _load_sheet(pkg, target, sh, strings, styles, wb.date1904)
        wb.sheets.append(sh)

    dn = root.find("definedNames")
    if dn is not None:
        for d in dn.findall("definedName"):
            name = d.get("name", "")
            if name == "_xlnm._FilterDatabase":
                continue
            scope = d.get("localSheetId")
            if scope is not None:
                try:
                    name = f"{sheet_names[int(scope)]}!{name}"
                except (ValueError, IndexError):
                    name = f"[{scope}]!{name}"
            wb.names[name] = (d.text or "").strip()
    return wb


def _inline_text(is_el, L) -> str:
    parts: List[str] = []
    for ch in is_el:
        t = L(ch.tag)
        if t == "t":
            parts.append(ch.text or "")
        elif t == "r":
            parts.extend((x.text or "") for x in ch if L(x.tag) == "t")
        # rPh (phonetic guide) is skipped, as in shared strings
    return "".join(parts)


def _cell_value(t, style, v, inline, strings, styles, date1904) -> str:
    if t == "inlineStr":
        return quote(unescape_xstring(inline or ""))
    if v is None:
        return ""
    if t == "s":
        try:
            return quote(strings[int(v)])
        except (ValueError, IndexError):
            return quote(f"<missing shared string {v}>")
    if t == "str":
        return quote(unescape_xstring(v))
    if t == "b":
        return "TRUE" if v.strip() in ("1", "true") else "FALSE"
    if t == "e" or t == "d":
        return v
    df = styles.date_format(style)
    if df is not None:
        try:
            return _serial_to_iso(float(v), date1904, df[0], df[1])
        except ValueError:
            pass
    return _fmt_number(v)


_CELL_PARTS = frozenset(("v", "f", "is", "t", "r", "rPh", "rPr"))


def _drop_finished(parent, el) -> bool:
    """Remove ``el`` and every sibling before it from ``parent`` (they are all complete).

    iterparse feeds the parser in 16 KB chunks, so ``el`` is rarely the last child. # OZ-042
    """
    if parent is None:
        return False
    for k, ch in enumerate(parent):
        if ch is el:
            del parent[: k + 1]
            return True
        if k > 64:  # not a direct child (or not trimmed yet): never scan far
            break
    return False


def _load_sheet(pkg, part, sh: Sheet, strings, styles, date1904) -> None:
    """Stream the sheet XML (sheets can be hundreds of MB): no full tree, no namespace pass."""
    if not pkg.has(part):
        return
    data = pkg.read(part)
    names: Dict[str, str] = {}

    def L(tag):
        n = names.get(tag)
        if n is None:
            n = names[tag] = local(tag) if isinstance(tag, str) else ""
        return n

    shared: Dict[str, Tuple[str, int, int]] = {}  # si -> (formula, row, col)
    pending: List[Tuple[Cell, str]] = []           # shared children seen before master
    merged: List[str] = []
    row_no = 0
    col_no = 0
    in_data = False
    cells = sh.cells
    sheet_data = None      # rows are removed from it as soon as they are read
    outside = 0            # elements kept outside <sheetData> (bounded)
    with xml_errors(part):
        for ev, el in iterparse_safe(data, part):
            tag = L(el.tag)
            if ev == "start":
                if tag == "row" and in_data:
                    r = el.get("r")
                    try:
                        row_no = int(r) if r else row_no + 1
                    except ValueError:
                        row_no += 1
                    col_no = 0
                    if el.get("hidden") in ("1", "true"):  # OZ-043
                        sh.hidden_rows.add(row_no)
                elif tag == "sheetData":
                    in_data = True
                    sheet_data = el
                elif tag != "c" and (not in_data or tag not in ("v", "f", "is", "t", "r", "rPh", "rPr")):
                    outside += 1
                    if outside > MAX_TREE_ELEMENTS:
                        raise DocDiffError(f"part {part}: too many XML elements outside the cell data; refused")
                continue
            if tag == "c" and in_data:
                ref = el.get("r")
                if ref:
                    try:
                        row_no, col_no = split_addr(ref)
                    except ValueError:
                        col_no += 1
                else:
                    col_no += 1
                v = f_el = inline = None
                for ch in el:
                    ct = L(ch.tag)
                    if ct == "v":
                        v = ch.text
                    elif ct == "f":
                        f_el = ch
                    elif ct == "is":
                        inline = _inline_text(ch, L)
                value = _cell_value(el.get("t", "n"), el.get("s"), v, inline, strings, styles, date1904)
                formula = None
                if f_el is not None:
                    ftext = f_el.text
                    ftype = f_el.get("t")
                    if ftype == "shared" and f_el.get("si") is not None:
                        si = f_el.get("si")
                        if ftext:
                            shared[si] = (ftext, row_no, col_no)
                            formula = ftext
                        elif si in shared:
                            base, br, bc = shared[si]
                            formula = translate(base, row_no - br, col_no - bc)
                        else:
                            cell = Cell(row_no, col_no, value, "")
                            cells[(row_no, col_no)] = cell
                            pending.append((cell, si))
                            formula = None
                            value = ""
                    elif ftext is not None:
                        formula = "{" + ftext + "}" if ftype == "array" and f_el.get("ref") else ftext
                    elif ftype == "dataTable":
                        formula = "TABLE()"
                if formula is not None or value != "":
                    cells[(row_no, col_no)] = Cell(row_no, col_no, value, formula)
                el.clear()
            elif tag == "row":
                el.clear()
                _drop_finished(sheet_data, el)  # flat memory however many rows there are
            elif in_data and tag not in _CELL_PARTS and sheet_data is not None and el is not sheet_data and _drop_finished(sheet_data, el):
                pass  # junk directly inside <sheetData> (dropped)
            elif tag == "sheetData":
                in_data = False
            elif tag == "col":  # OZ-043
                if el.get("hidden") in ("1", "true"):
                    try:
                        lo, hi = int(el.get("min", "0")), int(el.get("max", "0"))
                    except ValueError:
                        lo = hi = 0
                    sh.hidden_cols.update(range(max(lo, 1), min(hi, 16384) + 1))
            elif tag == "mergeCell":
                merged.append(el.get("ref", ""))
            elif not in_data and (tag == "dataValidation" or tag == "conditionalFormatting"):  # OZ-049
                _collect_rule(sh, tag, el, L)
    for cell, si in pending:
        if si in shared:
            base, br, bc = shared[si]
            cell.formula = translate(base, cell.row - br, cell.col - bc)
        else:
            cell.formula = "<unresolved shared formula>"
    sh.merged = sorted(merged, key=_range_key)

    legacy: Dict[str, str] = {}
    threaded: Dict[str, str] = {}
    for _rid, rtype, target, ext in pkg.rels(part):
        if ext:
            continue
        if rtype == "comments":
            croot = pkg.xml(target)
            if croot is not None:
                authors = [a.text or "" for a in croot.iter("author")]
                for cm in croot.iter("comment"):
                    txt = text_of(cm.find("text")).strip()
                    try:
                        who = authors[int(cm.get("authorId", "-1"))]
                    except (ValueError, IndexError):
                        who = ""
                    # Excel prefixes legacy note text with "Author:\n"
                    if who and txt.startswith(who + ":"):
                        txt = txt[len(who) + 1 :].lstrip()
                    legacy[cm.get("ref", "?")] = unescape_xstring(txt)
        elif rtype == "threadedComment":
            troot = pkg.xml(target)
            if troot is not None:
                threads: Dict[str, List[str]] = {}
                for tc in troot.iter("threadedComment"):
                    threads.setdefault(tc.get("ref", "?"), []).append(text_of(tc, "text").strip() or "".join(tc.itertext()).strip())
                for ref, msgs in threads.items():
                    threaded[ref] = " | ".join(m for m in msgs if m)
        elif rtype == "table":
            troot = pkg.xml(target)
            if troot is not None:
                tname = troot.get("displayName") or troot.get("name") or posixpath.basename(target)
                sh.tables[tname] = troot.get("ref", "")
    sh.comments = {**legacy, **threaded}  # threaded text wins over Excel's legacy placeholder


_MAX_RULES = 10_000


def _collect_rule(sh: Sheet, tag: str, el, L) -> None:
    """OZ-049: record one <dataValidation> / <conditionalFormatting> element (bounded)."""
    if len(sh.validations) + len(sh.cond_formats) >= _MAX_RULES:
        return
    sq = " ".join((el.get("sqref") or "").split())
    if tag == "dataValidation":
        f1 = f2 = ""
        for ch in el:
            n = L(ch.tag)
            if n == "formula1":
                f1 = (ch.text or "").strip()
            elif n == "formula2":
                f2 = (ch.text or "").strip()
        # OZ-049: normalise writer defaults (LibreOffice writes operator="between" and formula2 "0"
        # on a plain re-save); a list/custom rule has no operator at all.
        typ = el.get("type", "none")
        op = el.get("operator", "")
        if typ in ("list", "custom", "none"):
            op, f2 = "", ""
        elif op == "between":
            op = ""
        if op not in ("", "notBetween"):
            f2 = ""
        sh.validations.append((sq, typ, op, f1, f2))
        return
    for rule in el:
        if L(rule.tag) != "cfRule":
            continue
        fs = "; ".join((f.text or "").strip() for f in rule if L(f.tag) == "formula")
        # OZ-049: attributes still at their schema default (text="", rank/percent/bottom=0,
        # aboveAverage=1 on an aboveAverage rule, =0 anywhere else) are not shown or compared.
        rtype = rule.get("type", "")
        extra_bits = []
        for k in ("text", "rank", "percent", "bottom", "timePeriod", "aboveAverage"):
            v = rule.get(k)
            if v is None or v in ("", "0", "false") and k != "aboveAverage":
                continue
            if k == "aboveAverage":
                on = v not in ("0", "false")
                if on == (rtype == "aboveAverage"):
                    continue
            extra_bits.append(f"{k}={v}")
        extra = " ".join(extra_bits)
        sh.cond_formats.append((sq, rule.get("type", ""), rule.get("operator", ""), fs, extra))


def _range_key(ref: str):
    first = ref.split(":")[0]
    try:
        return split_addr(first)
    except ValueError:
        return (0, 0)


def dump(wb: Workbook) -> str:
    lines: List[str] = [f"# Workbook ({len(wb.sheets)} sheet{'s' if len(wb.sheets) != 1 else ''})"]
    if wb.date1904:
        lines.append("date system: 1904")
    for sh in wb.sheets:
        lines.append("")
        extra = []
        if sh.state != "visible":
            extra.append(sh.state)
        if sh.kind != "worksheet":
            extra.append(sh.kind)
        lines.append(f"## Sheet: {one_line(sh.name)}" + (f"  [{', '.join(extra)}]" if extra else ""))
        for (r, c) in sorted(sh.cells):
            cell = sh.cells[(r, c)]
            lines.append(f"{cell.addr}: {one_line(cell.render())}")
        for ref in sh.merged:
            lines.append(f"merged {one_line(ref)}")
        for tname, ref in sorted(sh.tables.items()):
            lines.append(f"table {one_line(tname)} {one_line(ref)}")
        for ref in sorted(sh.comments, key=_range_key):
            lines.append(f"comment {one_line(ref)}: {one_line(quote(sh.comments[ref]))}")
    if wb.names:
        lines.append("")
        lines.append("## Defined names")
        for k in sorted(wb.names):
            lines.append(f"{one_line(k)} = {one_line(wb.names[k])}")
    return "\n".join(lines) + "\n"
