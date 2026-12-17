"""Semantic diff between two Documents.

Spreadsheets are compared cell by cell (not line by line) and changes are
classified, so a reviewer sees *what kind* of change happened:

    value             an input value was edited
    formula           a formula was rewritten
    formula->value    a formula was overwritten by a fixed value   (warning)
    value->formula    a fixed value became a formula
    added / removed   cell appeared / disappeared
    recalc            only the cached result moved (formula unchanged)

Runs of identical formula edits copied down a column collapse into one line
("D2:D500 formula ... (499 cells)").  Word and PowerPoint files are compared
as structured text with word-level highlighting.
"""

from __future__ import annotations

import difflib
import re
from collections import Counter
from dataclasses import dataclass, field
from typing import Dict, Iterable, List, Optional, Sequence, Tuple

from .formula import _op_point, _rewrite, col_to_num, make_addr, max_col_hint, num_to_col, shift_cols, shift_rows, to_r1c1
from .loader import Document
from .xlsx import Cell, Sheet, Workbook

ERROR_VALUES = ("#REF!", "#DIV/0!", "#NAME?", "#VALUE!", "#N/A", "#NUM!", "#NULL!",
                "#SPILL!", "#CALC!", "#GETTING_DATA", "#FIELD!", "#BLOCKED!", "#UNKNOWN!", "#BUSY!")

KIND_ORDER = ["formula->value", "formula", "value->formula", "value", "added", "removed", "recalc"]


# --------------------------------------------------------------------------
# result types
# --------------------------------------------------------------------------
@dataclass
class CellChange:
    kind: str
    ref: str                      # "B7" or "D2:D500"
    old: Optional[str]            # rendered old content (first cell of a group)
    new: Optional[str]            # rendered new content (first cell of a group)
    count: int = 1
    old_formula: Optional[str] = None
    old_value: Optional[str] = None
    new_formula: Optional[str] = None
    new_value: Optional[str] = None


@dataclass
class RowOp:
    """OZ-042: rows inserted into / deleted from a sheet."""

    op: str      # "insert" | "delete"
    at: int      # insert: first new row number; delete: first old row number
    count: int


@dataclass
class ColOp:
    """OZ-047: columns inserted into / deleted from a sheet."""

    op: str      # "insert" | "delete"
    at: int      # insert: first new column number; delete: first old column number
    count: int
    at_letter: str = ""   # column letter of ``at`` ("D")


@dataclass
class Impact:
    """OZ-055: formulas affected by a changed cell (or run of cells) in the new workbook."""

    sheet: str
    source: str                   # "B3" or "D2:D500" (the changed cell/range)
    kind: str                     # change kind of the source (value, formula, ...)
    direct: List[str] = field(default_factory=list)      # first 10 formula cells that read it, "Sheet!D3"
    direct_count: int = 0
    indirect: List[str] = field(default_factory=list)    # first 10 formula cells that read those (2nd level)
    indirect_count: int = 0


@dataclass
class SheetDiff:
    name: str
    status: str                   # added | removed | renamed | modified | unchanged
    old_name: Optional[str] = None
    changes: List[CellChange] = field(default_factory=list)
    meta: List[Tuple[str, str]] = field(default_factory=list)   # (op, text) op in + - ~
    recalc: int = 0
    row_ops: List[RowOp] = field(default_factory=list)   # OZ-042
    col_ops: List[ColOp] = field(default_factory=list)   # OZ-047

    @property
    def changed(self) -> bool:
        return (self.status != "unchanged" or bool(self.changes) or bool(self.meta)
                or self.recalc > 0 or bool(self.row_ops) or bool(self.col_ops))


@dataclass
class Hunk:
    section: str
    old_start: int
    new_start: int
    lines: List[Tuple[str, str]] = field(default_factory=list)          # (op, text)
    words: Dict[int, List[Tuple[str, str]]] = field(default_factory=dict)  # line idx -> segments


@dataclass
class Warning_:
    code: str
    message: str
    where: List[str] = field(default_factory=list)


@dataclass
class DiffResult:
    kind: str
    old_name: str
    new_name: str
    sheets: List[SheetDiff] = field(default_factory=list)
    names: List[Tuple[str, Optional[str], Optional[str]]] = field(default_factory=list)
    hunks: List[Hunk] = field(default_factory=list)
    warnings: List[Warning_] = field(default_factory=list)
    stats: Dict[str, int] = field(default_factory=dict)
    impacts: List[Impact] = field(default_factory=list)   # OZ-055
    workbook_meta: List[Tuple[str, str]] = field(default_factory=list)   # OZ-051: package-level lines (macro project)

    @property
    def col_ops(self) -> List[Tuple[str, ColOp]]:  # OZ-047: (sheet, op) over all sheets
        return [(sd.name, op) for sd in self.sheets for op in sd.col_ops]

    @property
    def row_ops(self) -> List[Tuple[str, RowOp]]:  # OZ-042: (sheet, op) over all sheets
        return [(sd.name, op) for sd in self.sheets for op in sd.row_ops]

    @property
    def identical(self) -> bool:
        if self.kind == "xlsx":
            return not any(s.changed for s in self.sheets) and not self.names and not self.workbook_meta
        return not self.hunks and not self.workbook_meta


# --------------------------------------------------------------------------
# helpers
# --------------------------------------------------------------------------
_NUM_RE = re.compile(r"(?<![\w.$\]\[§])(\d+(?:\.\d+)?(?:[eE][+-]?\d+)?)(?![\w.\[])")
_STR_RE = re.compile(r'"(?:[^"]|"")*"')
# [1]Sheet!A1 or '[1]My Sheet'!A1 or [Book.xlsx]Sheet!A1 - a link to another workbook
_EXT_RE = re.compile(r"'\[[^\]]+\][^']*'!|(?<![\w\]])\[[^\[\]]+\][^\s\[\]()!,;=+\-*/&<>^'\"]+!")


def links_external(formula: Optional[str]) -> bool:
    return bool(formula) and bool(_EXT_RE.search(_STR_RE.sub('""', formula)))


# a digit that is not part of a cell reference / name: the only place a literal can start
_MAYBE_LIT = re.compile(r"(?<![\w$§])[\d.]")


class _Literals(Counter):
    """Multiset of numeric literals; equal to a plain set when it has the same members."""

    def __eq__(self, other):
        if isinstance(other, (set, frozenset)):
            return set(self) == set(other)
        return Counter.__eq__(self, other)

    __hash__ = None  # type: ignore[assignment]


# K-014: arguments of these functions are dates/times, never fudge factors
_DATE_FUNCS = frozenset(("DATE", "TIME", "EDATE", "EOMONTH", "DATEVALUE"))
# K-014: structural small-integer arguments (0-based argument index), by function
_STRUCT_ARGS = {
    "VLOOKUP": (2,), "HLOOKUP": (2,), "XMATCH": (2, 3), "MATCH": (2,),
    "ROUND": (1,), "ROUNDUP": (1,), "ROUNDDOWN": (1,), "TRUNC": (1,), "FIXED": (1,),
    "INDEX": (1, 2, 3), "LEFT": (1,), "RIGHT": (1,), "MID": (1, 2),
}


def _norm_number(lit: str) -> str:
    try:
        f = float(lit)
    except ValueError:
        return lit
    if f != f or f in (float("inf"), float("-inf")):
        return lit
    if f.is_integer() and abs(f) < 1e16:
        return str(int(f))
    return repr(f)


def formula_literals(formula: Optional[str]) -> Counter:
    """Numeric literals written directly in a formula (refs/strings excluded), as a multiset.

    K-014: literals are compared by numeric value (1.50 == 1.5, 1E3 == 1000), counted with
    multiplicity (=A1*1.1 -> =A1*1.1*1.1 is a change), arguments of DATE/TIME/EDATE/EOMONTH/
    DATEVALUE are ignored, and small whole numbers are exempt only where a function expects
    a position/digit count (VLOOKUP column, ROUND digits, MATCH type, INDEX/LEFT/RIGHT/MID).
    """
    out = _Literals()
    if not formula or not _MAYBE_LIT.search(formula):
        return out
    masked = _rewrite(formula, lambda m: "§", lambda m: "§", lambda m: "§")
    masked = _STR_RE.sub('""', masked)
    masked = re.sub(r"'(?:[^']|'')*'!", "", masked)
    prev = None
    while prev != masked:  # structured refs: Table1[[#This Row],[Sales 2024]]
        prev = masked
        masked = re.sub(r"\[[^\[\]]*\]", "§", masked)
    stack: List[List] = []  # [function name or "", argument index]
    n = len(masked)
    i = 0
    while i < n:
        ch = masked[i]
        if ch == "(":
            j = i
            while j > 0 and (masked[j - 1].isalnum() or masked[j - 1] in "_."):
                j -= 1
            stack.append([masked[j:i].upper(), 0])
        elif ch in ",;":
            if stack:
                stack[-1][1] += 1
        elif ch == ")":
            if stack:
                stack.pop()
        else:
            m = _NUM_RE.match(masked, i)
            if m:
                i = m.end()
                lit = m.group(1)
                if any(fr[0] in _DATE_FUNCS for fr in stack):
                    continue
                val = _norm_number(lit)
                if val in ("0", "1"):
                    continue  # neutral values (x*1, A1>0, match type 0/1) are not fudge factors
                if (stack and val.isdigit() and int(val) <= 255
                        and stack[-1][1] in _STRUCT_ARGS.get(stack[-1][0], ())):
                    continue
                out[val] += 1
                continue
        i += 1
    return out


def is_error(value: Optional[str]) -> bool:
    return bool(value) and value.strip() in ERROR_VALUES


def _cell_key(c: Cell) -> Tuple[Optional[str], str]:
    return (c.formula, c.value)


def _sheet_sig(s: Sheet) -> frozenset:
    return frozenset((k, _cell_key(v)) for k, v in s.cells.items())


def _similarity(a: Sheet, b: Sheet) -> float:
    if not a.cells and not b.cells:
        return 1.0 if a.kind == b.kind else 0.0
    sa = {(k, _cell_key(v)) for k, v in a.cells.items()}
    sb = {(k, _cell_key(v)) for k, v in b.cells.items()}
    return len(sa & sb) / max(len(sa | sb), 1)


# --------------------------------------------------------------------------
# workbook diff
# --------------------------------------------------------------------------
def _classify(o: Optional[Cell], n: Optional[Cell]) -> Optional[str]:
    if o is None and n is None:
        return None
    if o is None:
        return "added"
    if n is None:
        return "removed"
    if o.formula is not None and n.formula is None:
        return "formula->value"
    if o.formula is None and n.formula is not None:
        return "value->formula"
    if o.formula is not None and n.formula is not None:
        if o.formula != n.formula:
            return "formula"
        return "recalc" if o.value != n.value else None
    return "value" if o.value != n.value else None


def _count_changes(old: Sheet, new: Sheet) -> int:
    """Number of changed cells (recalculated results excluded) without building the change list. # OZ-047 perf"""
    n_old, n_new = old.cells, new.cells
    total = 0
    for key, o in n_old.items():
        if _classify(o, n_new.get(key)) not in (None, "recalc"):
            total += 1
    for key, n in n_new.items():
        if key not in n_old:
            total += 1
    return total


def diff_sheet_cells(old: Sheet, new: Sheet, warn: Dict[str, List[str]]) -> Tuple[List[CellChange], int]:
    # OZ-047 perf: sort only the cells that differ (most cells of a big sheet are unchanged)
    oc, nc = old.cells, new.cells
    cand = [k for k, o in oc.items() if o is not nc.get(k) and (o.formula, o.value) != (getattr(nc.get(k), "formula", None), getattr(nc.get(k), "value", None))]
    cand += [k for k in nc if k not in oc]
    keys = sorted(cand, key=lambda rc: (rc[1], rc[0]))  # column-major
    raw: List[Tuple[int, int, str, Optional[Cell], Optional[Cell]]] = []
    recalc = 0
    for (r, c) in keys:
        o, n = old.cells.get((r, c)), new.cells.get((r, c))
        k = _classify(o, n)
        if k is None:
            continue
        addr = make_addr(r, c)
        where = f"{new.name}!{addr}"
        if k == "recalc":
            recalc += 1
        if k == "formula->value":
            warn.setdefault("formula-overwritten", []).append(where)
        if n is not None and is_error(n.value) and not (o is not None and is_error(o.value)):
            warn.setdefault("new-error", []).append(where)
        if n is not None and n.formula and "#REF!" in n.formula and not (o is not None and o.formula and "#REF!" in o.formula):
            warn.setdefault("broken-reference", []).append(where)
        if k in ("formula", "value->formula", "added") and n is not None and n.formula:
            new_lits = formula_literals(n.formula) - formula_literals(o.formula if o else None)
            if new_lits and k != "added":
                warn.setdefault("hardcoded-number", []).append(f"{where} ({', '.join(sorted(new_lits))})")
            if links_external(n.formula) and not (o is not None and links_external(o.formula)):
                warn.setdefault("external-link", []).append(where)
        if k == "recalc":
            continue
        raw.append((r, c, k, o, n))

    # collapse vertical runs of the "same" change (same kind and same R1C1 pattern)
    changes: List[CellChange] = []
    i = 0
    while i < len(raw):
        r, c, k, o, n = raw[i]
        sig = _signature(k, o, n, r, c)
        j = i + 1
        if sig is not None:
            while j < len(raw):
                r2, c2, k2, o2, n2 = raw[j]
                if c2 != c or r2 != raw[j - 1][0] + 1 or k2 != k or _signature(k2, o2, n2, r2, c2) != sig:
                    break
                j += 1
        count = j - i
        ref = make_addr(r, c) if count == 1 else f"{make_addr(r, c)}:{make_addr(raw[j - 1][0], c)}"
        changes.append(CellChange(
            k, ref, o.render() if o else None, n.render() if n else None, count,
            old_formula=o.formula if o else None, old_value=o.value if o else None,
            new_formula=n.formula if n else None, new_value=n.value if n else None,
        ))
        i = j
    # present in reading order: row-major by first cell
    changes.sort(key=_change_order)
    return changes, recalc


def _change_order(ch: CellChange):
    first = ch.ref.split(":")[0]
    m = re.match(r"([A-Z]+)(\d+)", first)
    return (int(m.group(2)), col_to_num(m.group(1))) if m else (0, 0)


def _signature(k, o, n, r, c):
    """Hashable pattern for grouping, or None if this change must stand alone."""
    of = to_r1c1(o.formula, r, c) if o is not None and o.formula is not None else None
    nf = to_r1c1(n.formula, r, c) if n is not None and n.formula is not None else None
    if k == "formula":
        return (k, of, nf)
    if k == "formula->value":
        return (k, of, n.value if n else None)
    if k == "value->formula":
        return (k, nf, o.value if o else None)  # never hide distinct old values
    if k == "added" and nf is not None:
        return (k, nf)
    if k == "removed" and of is not None:
        return (k, of)
    return None


def _meta_diff(old: Sheet, new: Sheet) -> List[Tuple[str, str]]:
    meta: List[Tuple[str, str]] = []
    if old.state != new.state:
        meta.append(("~", f"visibility: {old.state} \u2192 {new.state}"))
    if old.kind != new.kind:
        meta.append(("~", f"sheet type: {old.kind} \u2192 {new.kind}"))
    om, nm = set(old.merged), set(new.merged)
    for ref in sorted(om - nm):
        meta.append(("-", f"merged {ref}"))
    for ref in sorted(nm - om):
        meta.append(("+", f"merged {ref}"))
    for t in sorted(set(old.tables) | set(new.tables)):
        a, b = old.tables.get(t), new.tables.get(t)
        if a == b:
            continue
        if a is None:
            meta.append(("+", f"table {t} {b}"))
        elif b is None:
            meta.append(("-", f"table {t} {a}"))
        else:
            meta.append(("~", f"table {t}: {a} \u2192 {b}"))
    for ref in sorted(set(old.comments) | set(new.comments)):
        a, b = old.comments.get(ref), new.comments.get(ref)
        if a == b:
            continue
        if a is None:
            meta.append(("+", f"comment {ref}: {b}"))
        elif b is None:
            meta.append(("-", f"comment {ref}: {a}"))
        else:
            meta.append(("~", f"comment {ref}: {a} \u2192 {b}"))
    return meta


# --------------------------------------------------------------------------
# OZ-042: row alignment (inserted / deleted rows)
# --------------------------------------------------------------------------
_ALIGN_CAP = 4_000_000   # max len(old rows) * len(new rows) handed to SequenceMatcher


class _Align:
    """Result of matching the rows of two versions of a sheet."""

    def __init__(self, rowmap: Dict[int, int], ops: list, shown: list, unpaired_old: List[int]):
        self.rowmap = rowmap          # old row -> new row (paired rows only)
        self.ops = ops                # sequential ("insert"|"delete", at, n) for shift_rows
        self.shown = shown            # RowOp list for display
        self.unpaired_old = unpaired_old


def _rows_of(sheet: Sheet, axis: int = 0) -> Dict[int, list]:
    """Cells grouped by row (axis 0) or by column (axis 1, OZ-047): line number -> [(position in line, cell)]."""
    rows: Dict[int, list] = {}
    for (r, c), cell in sheet.cells.items():
        if axis:
            rows.setdefault(c, []).append((r, cell))
        else:
            rows.setdefault(r, []).append((c, cell))
    return rows


_SAMPLE_LINE = 4096   # OZ-047 perf: lines longer than this are signed on a position sample


def _sample_step(*sides: Dict[int, list]) -> int:
    longest = max((len(v) for rows in sides for v in rows.values()), default=0)
    return -(-longest // _SAMPLE_LINE) if longest > _SAMPLE_LINE else 1


def _sampled(rows: Dict[int, list], k: int) -> Dict[int, list]:
    """Very long lines (e.g. a 100k-row column) are reduced to every k-th position.

    The alignment is only a hint: the cell diff that follows validates it, so a sample is enough
    to pair lines. Short lines (and everything below the limit) are untouched.
    """
    if k <= 1:
        return rows
    return {n: ([(p, x) for p, x in v if p % k == 0] if len(v) > _SAMPLE_LINE else v) for n, v in rows.items()}


def _align_rows(old: Sheet, new: Sheet, axis: int = 0) -> Optional[_Align]:  # OZ-042 (rows), OZ-047 (axis=1: columns)
    if {k[axis] for k in old.cells} == {k[axis] for k in new.cells}:
        return None  # same rows/columns on both sides: nothing was inserted or deleted
    orows, nrows = _rows_of(old, axis), _rows_of(new, axis)
    k = _sample_step(orows, nrows)   # OZ-047 perf
    orows, nrows = _sampled(orows, k), _sampled(nrows, k)
    ro, rn = sorted(orows), sorted(nrows)
    if not ro or not rn:
        return None
    caches = ({}, {}, {}, {})   # (old, new) x (strict, loose)

    def sig(which: int, level: int, i: int):
        cache = caches[which * 2 + level]
        v = cache.get(i)
        if v is None:
            r = (rn if which else ro)[i]
            items = (nrows if which else orows)[r]
            if level == 0:
                v = tuple(sorted((c, None if x.formula is not None else x.value,
                                  (to_r1c1(x.formula, c, r) if axis else to_r1c1(x.formula, r, c))
                                  if x.formula is not None else None) for c, x in items))
            else:
                v = tuple(sorted((c, None if x.formula is not None else x.value,
                                  "=" if x.formula is not None else None) for c, x in items))
            cache[i] = v
        return v

    pairs: List[Tuple[int, int]] = []

    def match(alo: int, ahi: int, blo: int, bhi: int, level: int) -> None:
        while alo < ahi and blo < bhi and sig(0, level, alo) == sig(1, level, blo):
            pairs.append((ro[alo], rn[blo]))
            alo += 1
            blo += 1
        tail: List[Tuple[int, int]] = []
        while alo < ahi and blo < bhi and sig(0, level, ahi - 1) == sig(1, level, bhi - 1):
            ahi -= 1
            bhi -= 1
            tail.append((ro[ahi], rn[bhi]))
        if alo < ahi and blo < bhi:
            if (ahi - alo) * (bhi - blo) > _ALIGN_CAP:
                if level == 0:
                    match(alo, ahi, blo, bhi, 1)
            else:
                sa = [sig(0, level, i) for i in range(alo, ahi)]
                sb = [sig(1, level, j) for j in range(blo, bhi)]
                sm = difflib.SequenceMatcher(None, sa, sb, autojunk=False)
                for op, i1, i2, j1, j2 in sm.get_opcodes():
                    if op == "equal":
                        for k in range(i2 - i1):
                            pairs.append((ro[alo + i1 + k], rn[blo + j1 + k]))
                    elif op == "replace":
                        if level == 0:
                            match(alo + i1, alo + i2, blo + j1, blo + j2, 1)
                        else:
                            for k in range(min(i2 - i1, j2 - j1)):
                                pairs.append((ro[alo + i1 + k], rn[blo + j1 + k]))
        pairs.extend(reversed(tail))

    match(0, len(ro), 0, len(rn), 0)
    return _build_align(pairs, ro, axis)


def _build_align(pairs: List[Tuple[int, int]], lines_old: List[int], axis: int) -> Optional[_Align]:
    """(old line, new line) pairs -> insert/delete operations. # OZ-042 # OZ-047"""
    ops: list = []
    shown: list = []
    D = 0
    pr = pn = 0
    for o_r, n_r in pairs:
        d = (n_r - pn) - (o_r - pr)
        if d > 0:
            ops.append(("insert", n_r - d, d))
            shown.append(ColOp("insert", n_r - d, d, num_to_col(n_r - d)) if axis else RowOp("insert", n_r - d, d))
        elif d < 0:
            k = -d
            ops.append(("delete", o_r - k + D, k))
            shown.append(ColOp("delete", o_r - k, k, num_to_col(o_r - k)) if axis else RowOp("delete", o_r - k, k))
        D += d
        pr, pn = o_r, n_r
    if not ops:
        return None
    rowmap = dict(pairs)
    return _Align(rowmap, ops, shown, [r for r in lines_old if r not in rowmap])


_FUZZY_CAP = 250_000   # max old lines * new lines for the fuzzy fallback


def _fuzzy_align(old: Sheet, new: Sheet, axis: int) -> Optional[_Align]:  # OZ-047
    """Row/column alignment that tolerates cells added to or removed from the lines themselves.

    Used only when rows AND columns changed together (a row insert shifts every column's content
    and vice versa, so exact signatures never match).  Each line is a position-free bag of values;
    lines are paired by a longest-common-subsequence over their overlap (>= 50%).
    """
    orows, nrows = _rows_of(old, axis), _rows_of(new, axis)
    ro, rn = sorted(orows), sorted(nrows)
    if not ro or not rn or len(ro) * len(rn) > _FUZZY_CAP:
        return None

    def bag(items) -> frozenset:
        seen: Dict[object, int] = {}
        out = set()
        for _p, x in items:
            v = "=" if x.formula is not None else x.value
            k = seen.get(v, 0)
            seen[v] = k + 1
            out.add((v, k))
        return frozenset(out)

    ba = [bag(orows[k]) for k in ro]
    bb = [bag(nrows[k]) for k in rn]
    n, m = len(ba), len(bb)
    score = [[0.0] * (m + 1) for _ in range(n + 1)]
    take = [[False] * (m + 1) for _ in range(n + 1)]
    for i in range(n - 1, -1, -1):
        a = ba[i]
        for j in range(m - 1, -1, -1):
            best = max(score[i + 1][j], score[i][j + 1])
            b = bb[j]
            inter = len(a & b)
            if inter:
                sim = inter / max(len(a), len(b))
                if sim >= 0.5 and score[i + 1][j + 1] + sim >= best:
                    best = score[i + 1][j + 1] + sim
                    take[i][j] = True
            score[i][j] = best
    pairs: List[Tuple[int, int]] = []
    i = j = 0
    while i < n and j < m:
        if take[i][j]:
            pairs.append((ro[i], rn[j]))
            i += 1
            j += 1
        elif score[i + 1][j] >= score[i][j + 1]:
            i += 1
        else:
            j += 1
    return _build_align(pairs, ro, axis)


def _shift_old(old: Sheet, align: Optional[_Align], xops: Dict[str, list],
               calign: Optional[_Align] = None, cxops: Optional[Dict[str, list]] = None):
    """Old sheet re-addressed to the new row/column numbers with Excel-style shifted formulas. # OZ-042 # OZ-047

    Returns (sheet, ref_cells) where ref_cells are cells whose shifted formula newly has #REF!.
    """
    cells: Dict[Tuple[int, int], Cell] = {}
    ref_cells = set()
    rowmap = align.rowmap if align is not None else None
    colmap = calign.rowmap if calign is not None else None
    cxops = cxops or {}
    cx_min = {k: min((o[1] for o in v), default=0) for k, v in cxops.items()}
    for (r, c), cell in old.cells.items():
        nr = r if rowmap is None else rowmap.get(r)
        if nr is None:
            continue
        nc = c if colmap is None else colmap.get(c)
        if nc is None:
            continue
        f = cell.formula
        if f and (cxops or any(ch.isdigit() for ch in f)):  # noqa
            nf = f
            for sname, sops in xops.items():
                nf = shift_rows(nf, sops, sheet=sname, home=old.name)
            if cxops:  # OZ-047
                hint = max_col_hint(nf)
                for sname, sops in cxops.items():
                    if hint < cx_min[sname]:   # OZ-047 perf: no reference reaches the changed columns
                        continue
                    nf = shift_cols(nf, sops, sheet=sname, home=old.name)
            if nf != f:
                if "#REF!" in nf and "#REF!" not in f:
                    ref_cells.add((nr, nc))
                f = nf
        same = nr == r and nc == c and f is cell.formula
        cells[(nr, nc)] = cell if same else Cell(nr, nc, cell.value, f)
    sh = Sheet(name=old.name, state=old.state, kind=old.kind, cells=cells)
    return sh, ref_cells


def _diff_aligned(old: Sheet, new: Sheet, align: Optional[_Align], xops: Dict[str, list],
                  calign: Optional[_Align] = None, cxops: Optional[Dict[str, list]] = None):
    warn: Dict[str, List[str]] = {}
    shifted, ref_cells = _shift_old(old, align, xops, calign, cxops)
    shifted.name = new.name
    changes, recalc = diff_sheet_cells(shifted, new, warn)
    ur = set(align.unpaired_old) if align is not None else set()
    uc = set(calign.unpaired_old) if calign is not None else set()
    if ur or uc:
        gone = {k: v for k, v in old.cells.items() if k[0] in ur or k[1] in uc}
        removed, _ = diff_sheet_cells(Sheet(name=new.name, cells=gone), Sheet(name=new.name), {})
        changes = sorted(changes + removed, key=_change_order)
    for (r, c) in sorted(ref_cells):
        n = new.cells.get((r, c))
        if n is not None and n.formula and "#REF!" in n.formula and not (r in ur or c in uc):
            warn.setdefault("broken-reference", []).append(f"{new.name}!{make_addr(r, c)}")
    return changes, recalc, warn


def _best_alignment(old: Sheet, new: Sheet, baseline: int):
    """Pick the row/column alignment with the fewest changes, or none if nothing beats ``baseline``. # OZ-042 # OZ-047

    Returns (row align, column align, (changes, recalc, warn)); the last is None when addresses win.
    Columns are aligned after rows: the old sheet is first re-addressed with the row mapping.
    """
    def rops(al):
        return {old.name: al.ops} if al is not None else {}

    def cops(al):
        return {old.name: al.ops} if al is not None else {}

    tried: List[Tuple[Optional[_Align], Optional[_Align]]] = []
    rs = _align_rows(old, new)
    base_old = _shift_old(old, rs, rops(rs))[0] if rs is not None else old
    cs = _align_rows(base_old, new, axis=1)
    if rs is not None:
        tried.append((rs, None))
        if cs is not None:
            tried.append((rs, cs))
    if cs is not None:
        tried.append((None, cs if rs is None else _align_rows(old, new, axis=1)))
    # rows and columns both moved: exact signatures cannot match, fall back to fuzzy line matching
    if {k[0] for k in old.cells} != {k[0] for k in new.cells} and {k[1] for k in old.cells} != {k[1] for k in new.cells}:
        rf, cf = _fuzzy_align(old, new, 0), _fuzzy_align(old, new, 1)
        tried += [(rf, None), (None, cf), (rf, cf)]
    best = None
    best_total = baseline
    seen = set()
    for ra, ca in tried:
        if (ra is None and ca is None) or (id(ra), id(ca)) in seen:
            continue
        seen.add((id(ra), id(ca)))
        got = _diff_aligned(old, new, ra, rops(ra), ca, cops(ca))
        t = _total(got[0])
        if t < best_total:   # only with a clear gain
            best, best_total = (ra, ca, got), t
    return best if best is not None else (None, None, None)


def _total(changes: List[CellChange]) -> int:
    return sum(ch.count for ch in changes)


def _ranges_text(nums, prefix_single: str, prefix_multi: str, fmt=str, limit: int = 12) -> List[str]:
    """[5,7,8,9] -> ['row 5', 'rows 7-9'] (OZ-043)"""
    out: List[str] = []
    nums = sorted(nums)
    i = 0
    while i < len(nums):
        j = i
        while j + 1 < len(nums) and nums[j + 1] == nums[j] + 1:
            j += 1
        out.append(f"{prefix_single} {fmt(nums[i])}" if i == j else f"{prefix_multi} {fmt(nums[i])}-{fmt(nums[j])}")
        i = j + 1
    if len(out) > limit:
        out = out[:limit] + [f"\u2026 (+{len(out) - limit} more)"]
    return out


def _hidden_diff(old: Sheet, new: Sheet, ops: list, warn: Dict[str, List[str]],
                 cops: Optional[list] = None) -> List[Tuple[str, str]]:  # OZ-043
    meta: List[Tuple[str, str]] = []
    old_rows = set()
    for r in old.hidden_rows:
        nr = _op_point(r, ops) if ops else r
        if nr is not None:
            old_rows.add(nr)
    old_cols = set()
    for c in old.hidden_cols:   # OZ-047: follow column inserts/deletes
        nc = _op_point(c, cops) if cops else c
        if nc is not None:
            old_cols.add(nc)
    for what, o_set, n_set, pre1, pre2, fmt in (
        ("row", old_rows, new.hidden_rows, "row", "rows", str),
        ("column", old_cols, new.hidden_cols, "column", "columns", num_to_col),
    ):
        hid, unh = n_set - o_set, o_set - n_set
        if hid:
            parts = _ranges_text(hid, pre1, pre2, fmt)
            meta.append(("~", f"{what}s hidden: " + ", ".join(p.split(" ", 1)[1] if p[0] != "\u2026" else p for p in parts)))
            warn.setdefault("hidden-rows", []).extend(f"{new.name}!{p}" for p in parts)
        if unh:
            parts = _ranges_text(unh, pre1, pre2, fmt)
            meta.append(("~", f"{what}s unhidden: " + ", ".join(p.split(" ", 1)[1] if p[0] != "\u2026" else p for p in parts)))
    return meta


def diff_workbooks(a: Workbook, b: Workbook, old_name: str, new_name: str, formatting: bool = False) -> DiffResult:
    res = DiffResult(kind="xlsx", old_name=old_name, new_name=new_name)
    warn: Dict[str, List[str]] = {}
    old_names = [s.name for s in a.sheets]
    new_names = [s.name for s in b.sheets]
    old_set, new_set = set(old_names), set(new_names)
    common = [n for n in new_names if n in old_set]
    removed = [n for n in old_names if n not in new_set]
    added = [n for n in new_names if n not in old_set]
    old_by = {s.name: s for s in a.sheets}
    new_by = {s.name: s for s in b.sheets}

    # rename detection: pair removed/added sheets with very similar content
    renames: Dict[str, str] = {}
    sig_a = {r: _sheet_sig(old_by[r]) for r in removed}
    sig_b = {n: _sheet_sig(new_by[n]) for n in added}
    index: Dict[tuple, List[str]] = {}
    for n in added:
        for item in sig_b[n]:
            index.setdefault(item, []).append(n)
    candidates = []
    for r in removed:
        if not sig_a[r]:
            continue
        counts: Dict[str, int] = {}
        for item in sig_a[r]:
            for n in index.get(item, ()):
                counts[n] = counts.get(n, 0) + 1
        sa = len(sig_a[r])
        for n, inter in counts.items():
            candidates.append((inter / (sa + len(sig_b[n]) - inter), r, n))
    # empty sheets: identical by definition when the sheet type matches; pair them without
    # building the removed x added cross product
    empties_a: Dict[str, List[str]] = {}
    empties_b: Dict[str, List[str]] = {}
    for r in removed:
        if not sig_a[r]:
            empties_a.setdefault(old_by[r].kind, []).append(r)
    for n in added:
        if not sig_b[n]:
            empties_b.setdefault(new_by[n].kind, []).append(n)
    for kind, rs in empties_a.items():
        for r, n in zip(sorted(rs, reverse=True), sorted(empties_b.get(kind, ()), reverse=True)):
            candidates.append((1.0, r, n))
    candidates.sort(reverse=True)
    renamed_to = set()
    for score, r, n in candidates:
        if score < 0.5:
            break
        if r in renames or n in renamed_to:
            continue
        renames[r] = n
        renamed_to.add(n)
    rename_src = {n: r for r, n in renames.items()}

    # OZ-042 pass A: per sheet pair, address diff vs row-aligned diff
    pair: Dict[str, dict] = {}
    xops: Dict[str, list] = {}
    cxops: Dict[str, list] = {}   # OZ-047
    for name in new_names:
        old_name_ = name if name in old_set else rename_src.get(name)
        if old_name_ is None:
            continue
        old_sheet, new_sheet = old_by[old_name_], new_by[name]
        w: Dict[str, List[str]] = {}
        align = calign = None
        got = None
        # OZ-047 perf: the address diff is only built once we know no alignment beats it
        base = _count_changes(old_sheet, new_sheet)
        if base and old_sheet.cells and new_sheet.cells:
            align, calign, got = _best_alignment(old_sheet, new_sheet, base)
        if got is not None:
            changes, recalc, w = got
            if align is not None:
                xops[old_sheet.name] = align.ops
            if calign is not None:   # OZ-047
                cxops[old_sheet.name] = calign.ops
        else:
            changes, recalc = diff_sheet_cells(old_sheet, new_sheet, w)
        pair[name] = {"old": old_name_, "changes": changes, "recalc": recalc, "warn": w, "align": align, "calign": calign}

    # OZ-042/OZ-047 pass B: formulas on other sheets that point into a sheet with row/column ops
    if xops or cxops:
        for name, d in pair.items():
            old_sheet, new_sheet = old_by[d["old"]], new_by[name]
            if (set(xops) | set(cxops)) <= {old_sheet.name} and (d["align"] is not None or d["calign"] is not None):
                continue   # OZ-047 perf: pass A already used exactly these ops for this sheet
            if d["align"] is not None or d["calign"] is not None or any(
                    c.formula and "!" in c.formula for c in old_sheet.cells.values()):
                d["changes"], d["recalc"], d["warn"] = _diff_aligned(
                    old_sheet, new_sheet, d["align"], xops, d["calign"], cxops)

    for name in new_names:
        new_sheet = new_by[name]
        if name not in pair:
            sd = SheetDiff(name=name, status="added")
            empty = Sheet(name=name)
            sd.changes, sd.recalc = diff_sheet_cells(empty, new_sheet, warn)
            sd.meta = _meta_diff(Sheet(name=name, state=new_sheet.state, kind=new_sheet.kind), new_sheet)
            if new_sheet.state != "visible":
                warn.setdefault("hidden-sheet", []).append(name + (" (very hidden)" if new_sheet.state == "veryHidden" else ""))
            res.sheets.append(sd)
            continue
        d = pair[name]
        old_name_, old_sheet = d["old"], old_by[d["old"]]
        for code, items in d["warn"].items():
            warn.setdefault(code, []).extend(items)
        sd = SheetDiff(name=name, status="renamed" if old_name_ != name else "modified", old_name=old_name_)
        sd.changes, sd.recalc = d["changes"], d["recalc"]
        align = d["align"]
        if align is not None:
            sd.row_ops = list(align.shown)
            for op in sd.row_ops:
                sd.meta.append(("+" if op.op == "insert" else "-",
                                f"{op.count} row(s) {'inserted' if op.op == 'insert' else 'deleted'} at {op.at}"))
        calign = d["calign"]
        if calign is not None:   # OZ-047
            sd.col_ops = list(calign.shown)
            for op in sd.col_ops:
                sd.meta.append(("+" if op.op == "insert" else "-",
                                f"{op.count} column(s) {'inserted' if op.op == 'insert' else 'deleted'} at {op.at_letter}"))
        sd.meta += _meta_diff(old_sheet, new_sheet)
        sd.meta += _hidden_diff(old_sheet, new_sheet, align.ops if align is not None else [], warn,
                                calign.ops if calign is not None else [])  # OZ-043
        if old_sheet.state == "visible" and new_sheet.state != "visible":
            warn.setdefault("hidden-sheet", []).append(name + (" (very hidden)" if new_sheet.state == "veryHidden" else ""))
        if sd.status == "modified" and not sd.changes and not sd.meta and not sd.recalc:
            sd.status = "unchanged"
        res.sheets.append(sd)

    for name in old_names:
        if name in new_set or name in renames:
            continue
        old_sheet = old_by[name]
        sd = SheetDiff(name=name, status="removed")
        sd.changes, _ = diff_sheet_cells(old_sheet, Sheet(name=name), {})
        res.sheets.append(sd)
        if old_sheet.cells:
            warn.setdefault("sheet-removed", []).append(name)

    # sheet order (ignoring adds/removes)
    old_order = [renames.get(n, n) for n in old_names if n in new_set or n in renames]
    new_order = [n for n in new_names if n in old_set or n in renamed_to]
    if old_order != new_order:
        res.names.append(("(sheet order)", " | ".join(old_order), " | ".join(new_order)))

    for k in sorted(set(a.names) | set(b.names)):
        old_val = a.names.get(k)
        if old_val and (xops or cxops):   # OZ-042/OZ-047: a name's range moves with inserted rows/columns
            for sname, sops in xops.items():
                old_val = shift_rows(old_val, sops, sheet=sname)
            for sname, sops in cxops.items():
                old_val = shift_cols(old_val, sops, sheet=sname)
        if old_val != b.names.get(k):
            res.names.append((k, a.names.get(k), b.names.get(k)))
            nv, ov = b.names.get(k), a.names.get(k)
            if nv and "#REF!" in nv and not (ov and "#REF!" in ov):
                warn.setdefault("broken-reference", []).append(f"defined name {k}")
    if a.date1904 != b.date1904:
        res.names.append(("(date system)", "1904" if a.date1904 else "1900", "1904" if b.date1904 else "1900"))

    _merge_extras(res, a, b, warn, formatting)   # OZ-048/049/050/051
    res.warnings = _build_warnings(warn)
    st: Dict[str, int] = {k: 0 for k in KIND_ORDER}
    for sd in res.sheets:
        for ch in sd.changes:
            st[ch.kind] += ch.count
        st["recalc"] += sd.recalc
    st["sheets_added"] = sum(1 for s in res.sheets if s.status == "added")
    st["sheets_removed"] = sum(1 for s in res.sheets if s.status == "removed")
    st["sheets_renamed"] = sum(1 for s in res.sheets if s.status == "renamed")
    st["sheets_modified"] = sum(1 for s in res.sheets if s.status in ("modified", "renamed") and s.changed)
    st["cells_changed"] = sum(st[k] for k in KIND_ORDER if k != "recalc")
    res.stats = st
    if st["cells_changed"]:   # OZ-055: the dependency graph is only built when something changed
        from .impact import compute_impacts
        res.impacts = compute_impacts(b, res.sheets)
    return res


def _merge_extras(res: DiffResult, a: Workbook, b: Workbook, warn: Dict[str, List[str]], formatting: bool) -> None:
    """OZ-048..051: formatting (opt-in), validation/conditional rules, charts and macros -> meta lines + warnings."""
    from .extras import diff_extras

    ex = diff_extras(a, b, formatting=formatting)
    by_name = {sd.name: sd for sd in res.sheets if sd.status != "removed"}
    for name, metas in ex.sheets.items():
        sd = by_name.get(name)
        if sd is None:
            continue
        sd.meta += metas
        if sd.status == "unchanged":
            sd.status = "modified"
    res.workbook_meta += ex.workbook
    for code, where in ex.warnings:
        warn.setdefault(code, []).append(where)


def _merge_macros(res: DiffResult, a, b) -> None:
    """OZ-051 for docx/pptx (docm/pptm): macro project added/changed/removed."""
    from .extras import diff_macros

    metas, warns = diff_macros(a.pkg, b.pkg)
    res.workbook_meta += metas
    for code, where in warns:
        res.warnings.append(Warning_(code, WARNING_TEXT.get(code, code), [where]))


WARNING_TEXT = {
    "formula-overwritten": "Formula overwritten with a fixed value",
    "new-error": "Cell now shows an error value",
    "broken-reference": "Formula contains #REF! (a referenced cell/sheet was deleted)",
    "hardcoded-number": "New hard-coded number inside a formula",
    "external-link": "Formula now links to another workbook",
    "hidden-sheet": "Sheet is hidden",
    "hidden-rows": "Rows or columns were hidden",
    "sheet-removed": "Sheet with data was removed",
    "tracked-changes": "Document contains tracked changes",
    "comments-changed": "Comments changed",
    "validation-removed": "Data validation rule was removed",   # OZ-049
    "macros-changed": "Macros were added or changed",           # OZ-051
}


_WHERE = re.compile(r"^(?P<sheet>.*)!(?P<col>[A-Z]{1,3})(?P<row>\d+)(?P<rest>(?: .*)?)$")


def compress_where(items: List[str]) -> List[str]:
    """['S!D2 (1.1)', 'S!D3 (1.1)', 'S!D4 (1.1)'] -> ['S!D2:D4 (1.1)']"""
    out: List[str] = []
    run = None  # (sheet, col, start, end, rest)

    def flush():
        if run:
            sh, col, a, b, rest = run
            out.append(f"{sh}!{col}{a}" + (f":{col}{b}" if b != a else "") + rest)

    for it in items:
        m = _WHERE.match(it)
        if not m:
            flush()
            run = None
            out.append(it)
            continue
        sh, col, row, rest = m.group("sheet"), m.group("col"), int(m.group("row")), m.group("rest")
        if run and run[0] == sh and run[1] == col and run[3] + 1 == row and run[4] == rest:
            run = (sh, col, run[2], row, rest)
        else:
            flush()
            run = (sh, col, row, row, rest)
    flush()
    return out


def _build_warnings(warn: Dict[str, List[str]]) -> List[Warning_]:
    order = list(WARNING_TEXT)
    out = []
    for code in sorted(warn, key=lambda c: order.index(c) if c in order else 99):
        out.append(Warning_(code, WARNING_TEXT.get(code, code), compress_where(warn[code])))
    return out


# --------------------------------------------------------------------------
# text diff (docx / pptx / mixed)
# --------------------------------------------------------------------------
_TOKEN = re.compile(r"\s+|\w+|[^\w\s]", re.UNICODE)


def word_diff(a: str, b: str) -> List[Tuple[str, str]]:
    ta, tb = _TOKEN.findall(a), _TOKEN.findall(b)
    sm = difflib.SequenceMatcher(None, ta, tb, autojunk=False)
    segs: List[Tuple[str, str]] = []
    for op, i1, i2, j1, j2 in sm.get_opcodes():
        if op == "equal":
            segs.append(("=", "".join(ta[i1:i2])))
        else:
            if i2 > i1:
                segs.append(("-", "".join(ta[i1:i2])))
            if j2 > j1:
                segs.append(("+", "".join(tb[j1:j2])))
    return segs


def _section_at(lines: Sequence[str], idx: int) -> str:
    for k in range(min(idx, len(lines) - 1), -1, -1):
        if lines[k].startswith("## "):
            return lines[k][3:]
    return ""


def _slide_label(lines: Sequence[str], idx: int, label: str) -> str:
    """OZ-024: the dump headings carry no slide number; add it back to the hunk label only."""
    if not label.startswith("Slide"):
        return label
    for k in range(min(idx, len(lines) - 1), -1, -1):
        if lines[k].startswith("## "):
            n = sum(1 for x in lines[:k + 1] if x.startswith("## Slide"))
            return f"Slide {n}" + label[len("Slide"):]
    return label


def _is_counter(line: str) -> bool:
    return line.startswith("# Presentation (") or line.startswith("# Workbook (")


def _hunk_label(la: Sequence[str], lb: Sequence[str], group, kind: str) -> str:
    """OZ-024/OZ-014: label of a hunk = heading of its first meaningful changed line.

    Changed lines are scanned in order (new side first for replaces); blank lines and the
    top counter line ("# Presentation (N slides)") are skipped unless nothing else changed.
    A changed "## " heading labels its own hunk; otherwise the nearest heading above it.
    """
    cands = []  # (lines, index) in hunk order
    for op, i1, i2, j1, j2 in group:
        if op == "equal":
            continue
        if op == "insert":  # an inserted block is ambiguous; label it at its latest position
            while j2 < len(lb) and lb[j2] == lb[j1]:
                j1, j2 = j1 + 1, j2 + 1
        elif op == "delete":
            while i2 < len(la) and la[i2] == la[i1]:
                i1, i2 = i1 + 1, i2 + 1
        cands += [(lb, j) for j in range(j1, j2)]
        cands += [(la, i) for i in range(i1, i2)]
    counter_only = False
    pick = None
    for lines, i in cands:
        text = lines[i]
        if not text.strip():
            continue
        if _is_counter(text) and i == 0:
            counter_only = True
            continue
        pick = (lines, i)
        break
    if pick is None:
        if counter_only and kind == "pptx":
            return "presentation"
        pick = cands[0] if cands else (la, 0)
        if counter_only:
            return ""
    lines, i = pick
    sect = _section_at(lines, i)
    if not sect and lines is lb:
        sect = _section_at(la, group[0][1])
    if kind == "pptx":
        sect = _slide_label(lines, i, sect)
    return sect


def diff_text(a: str, b: str, kind: str, old_name: str, new_name: str, context: int = 2) -> DiffResult:
    res = DiffResult(kind=kind, old_name=old_name, new_name=new_name)
    la, lb = a.splitlines(), b.splitlines()
    sm = difflib.SequenceMatcher(None, la, lb, autojunk=False)
    added = removed = changed = 0
    for group in sm.get_grouped_opcodes(context):
        first = group[0]
        sect = _hunk_label(la, lb, group, kind)
        h = Hunk(section=sect,
                 old_start=first[1] + 1, new_start=first[3] + 1)
        for op, i1, i2, j1, j2 in group:
            if op == "equal":
                h.lines.extend((" ", s) for s in la[i1:i2])
            elif op == "delete":
                h.lines.extend(("-", s) for s in la[i1:i2])
                removed += i2 - i1
            elif op == "insert":
                h.lines.extend(("+", s) for s in lb[j1:j2])
                added += j2 - j1
            else:
                old_block, new_block = la[i1:i2], lb[j1:j2]
                pairs = min(len(old_block), len(new_block))
                changed += pairs
                removed += len(old_block) - pairs
                added += len(new_block) - pairs
                base = len(h.lines)
                h.lines.extend(("-", s) for s in old_block)
                h.lines.extend(("+", s) for s in new_block)
                for p in range(pairs):
                    segs = word_diff(old_block[p], new_block[p])
                    h.words[base + p] = [s for s in segs if s[0] != "+"]
                    h.words[base + len(old_block) + p] = [s for s in segs if s[0] != "-"]
        res.hunks.append(h)
    res.stats = {"lines_added": added, "lines_removed": removed, "lines_changed": changed}
    return res


# --------------------------------------------------------------------------
# entry point
# --------------------------------------------------------------------------
def diff_documents(a: Document, b: Document, context: int = 2, formatting: bool = False) -> DiffResult:
    kinds = {a.kind, b.kind} - {"empty"}
    if len(kinds) > 1:
        from .ooxml import DocDiffError

        raise DocDiffError(f"cannot compare a {a.kind} file with a {b.kind} file "
                           f"({a.name} vs {b.name}); use `docdiff show` on each instead")
    if a.kind == b.kind == "xlsx" and a.workbook is not None and b.workbook is not None:
        return diff_workbooks(a.workbook, b.workbook, a.name, b.name, formatting=formatting)
    kind = b.kind if b.kind != "empty" else a.kind
    res = diff_text(a.text, b.text, kind, a.name, b.name, context=context)
    if res.hunks and b.tracked_changes and not a.tracked_changes:
        res.warnings.append(Warning_("tracked-changes", "Document now contains unaccepted tracked changes"))
    _merge_macros(res, a, b)   # OZ-051
    return res
