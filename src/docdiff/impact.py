"""OZ-055: impact analysis - which formulas read the cells that changed.

The dependency graph is built on the *new* workbook, and only when something changed.  Each
formula is read once (a regex fast path for plain A1 formulas, the full tokenizer in formula.py
for sheet-qualified / whole-column / quoted ones); the references are then matched against the
changed cells, first level and (through the first level's cells) second level.
"""

from __future__ import annotations

import re
from bisect import bisect_left, bisect_right
from typing import Dict, Iterable, List, Optional, Tuple

from .formula import MAX_COL, MAX_ROW, col_to_num, extract_refs, make_addr, num_to_col, split_addr

LIMIT = 10                  # cells listed per level
SOURCE_KINDS = ("value", "formula", "formula->value", "value->formula", "added")

# plain A1 cell or A1:B2 range, upper-case text, no sheet / quote / bracket in the formula
_FAST = re.compile(r"(?<![A-Z0-9_.\\$])(\$?[A-Z]{1,3}\$?\d{1,7})(?::(\$?[A-Z]{1,3}\$?\d{1,7}))?(?![A-Z0-9_.(\\])")
_SLOW_HINT = re.compile(
    r"[\"'\[!]|(?<![A-Z0-9$])\$?[A-Z]{1,3}:\$?[A-Z]{1,3}(?![A-Z0-9(])|(?<![A-Z0-9.])\$?\d{1,7}:\$?\d{1,7}(?![A-Z0-9.])")
_TOK = re.compile(r"(?<![A-Z0-9_.\\$])\$?[A-Z]{1,3}\$?\d{1,7}(?![A-Z0-9_.(\\])")   # single cells only (no ":" in the formula)
_PLAIN = re.compile(r"[\"'\[!:]")
_IDENT = re.compile(r"(?<![A-Z0-9_.\\$!'])[A-Z_\\][A-Z0-9_.\\]*(?![A-Z0-9_.(!\\])")


def _cells_of(ref: str) -> Iterable[Tuple[int, int]]:
    """Cells of a change reference ("B7" or the vertical run "D2:D500")."""
    first, _, last = ref.partition(":")
    r1, c1 = split_addr(first)
    if not last:
        return [(r1, c1)]
    r2, _c2 = split_addr(last)
    return [(r, c1) for r in range(r1, r2 + 1)]


def _compress(cells: Iterable[Tuple[int, int, int]], sheet_of: List[str]) -> List[str]:
    """[(sheet idx, row, col)] -> ["D2:D9", "Sheet2!E1"], vertical runs joined, sorted by sheet/row/col."""
    out: List[str] = []
    by_col: Dict[Tuple[int, int], List[int]] = {}
    for s, r, c in cells:
        by_col.setdefault((s, c), []).append(r)
    items = []
    for (s, c), rows in by_col.items():
        rows.sort()
        i = 0
        while i < len(rows):
            j = i
            while j + 1 < len(rows) and rows[j + 1] == rows[j] + 1:
                j += 1
            items.append((s, rows[i], c, rows[j]))
            i = j + 1
    items.sort(key=lambda t: (sheet_of[t[0]].casefold(), t[1], t[2]))
    for s, r1, c, r2 in items:
        pre = f"{sheet_of[s]}!"
        a = make_addr(r1, c)
        out.append(pre + (a if r1 == r2 else f"{a}:{make_addr(r2, c)}"))
    return out


_COLNAME: Dict[int, str] = {}


def _col(c: int) -> str:
    n = _COLNAME.get(c)
    if n is None:
        n = _COLNAME[c] = num_to_col(c)
    return n


class _Frontier:
    """Cells to look for: exact address lookup plus per-column sorted rows for range queries."""

    def __init__(self) -> None:
        self.exact: Dict[str, Dict[str, list]] = {}                # folded sheet -> "B3" -> [group ids]
        self._rows: Dict[str, Dict[int, List[int]]] = {}           # folded sheet -> column -> rows
        self._cols: Dict[str, List[int]] = {}

    def add(self, sheet: str, r: int, c: int, gid: int) -> None:
        key = sheet.casefold()
        d = self.exact.get(key)
        if d is None:
            d = self.exact[key] = {}
            self._rows[key] = {}
        addr = f"{_col(c)}{r}"
        g = d.get(addr)
        if g is None:
            d[addr] = [gid]
            self._rows[key].setdefault(c, []).append(r)
        else:
            g.append(gid)

    def seal(self) -> None:
        for sheet, cols in self._rows.items():
            for rows in cols.values():
                rows.sort()
            self._cols[sheet] = sorted(cols)

    def hits_range(self, sheet: str, r1: int, c1: int, r2: int, c2: int):
        cs = self._cols.get(sheet)
        if cs is None:
            return
        cols = self._rows[sheet]
        d = self.exact[sheet]
        for c in cs[bisect_left(cs, c1):bisect_right(cs, c2)]:
            rows = cols[c]
            name = _col(c)
            for r in rows[bisect_left(rows, r1):bisect_right(rows, r2)]:
                yield d[f"{name}{r}"]


class _Graph:
    """Formula references of the new workbook, parsed once and indexed by the cells they read."""

    def __init__(self, wb) -> None:
        self.names = {k.upper(): v for k, v in wb.names.items()}
        self._name_refs: Dict[tuple, list] = {}
        self.cells: List[tuple] = []                     # formula id -> (sheet, row, col)
        self.index: Dict[str, Dict[str, List[int]]] = {}  # folded sheet -> "B3" -> [formula ids reading that cell]
        self.ranges: List[tuple] = []                    # (formula id, folded sheet, r1, c1, r2, c2)
        cells = self.cells
        plain_ok = not self.names
        for sh in wb.sheets:
            home = sh.name.casefold()
            idx = self.index.setdefault(home, {})
            for (r, c), cell in sh.cells.items():
                f = cell.formula
                if not f:
                    continue
                up = f.upper()
                if plain_ok and not _PLAIN.search(up):   # hot path: only single-cell references
                    singles = _TOK.findall(up)
                    if not singles:
                        continue
                    if "$" in up:
                        singles = [a.replace("$", "") for a in singles]
                    ranges = ()
                else:
                    singles, ranges = self._parse(up, f, home)
                if singles or ranges:
                    fid = len(cells)
                    cells.append((sh.name, r, c))
                    for a in singles:
                        lst = idx.get(a)
                        if lst is None:
                            idx[a] = [fid]
                        else:
                            lst.append(fid)
                    for rs, r1, c1, r2, c2 in ranges:
                        self.ranges.append((fid, rs, r1, c1, r2, c2))

    def _name_ranges(self, key: str, home: str) -> list:
        ck = (home, key)
        got = self._name_refs.get(ck)
        if got is None:
            val = self.names.get(f"{home.upper()}!{key}") or self.names.get(key)
            got = [] if not val else [(t[0].casefold(),) + tuple(t[1:]) for t in extract_refs(val) if t[0] is not None]
            self._name_refs[ck] = got
        return got

    def _parse(self, up: str, f: str, home: str):
        singles: List[str] = []
        ranges: list = []
        if not _PLAIN.search(up):
            singles = _TOK.findall(up)
            if "$" in up:
                singles = [a.replace("$", "") for a in singles]
        elif not _SLOW_HINT.search(up):
            for m in _FAST.finditer(up):
                a, b = m.group(1), m.group(2)
                if b is None:
                    singles.append(a.replace("$", ""))
                else:
                    r1, c1 = split_addr(a)
                    r2, c2 = split_addr(b)
                    ranges.append((home, min(r1, r2), min(c1, c2), max(r1, r2), max(c1, c2)))
        else:
            for sheet, r1, c1, r2, c2 in extract_refs(f):
                if c1 > MAX_COL or r1 > MAX_ROW:
                    continue
                ranges.append((home if sheet is None else sheet.casefold(), r1, c1, r2, c2))
        if self.names:
            for m in _IDENT.finditer(up):
                tok = m.group(0)
                if f"{home.upper()}!{tok}" in self.names or tok in self.names:
                    ranges.extend(self._name_ranges(tok, home))
        return singles, ranges

    def find(self, front: _Frontier):
        """Yield ((sheet, row, col), group ids) for every formula that reads a frontier cell."""
        hit: Dict[int, set] = {}
        for sheet, d in front.exact.items():
            idx = self.index.get(sheet)
            if not idx:
                continue
            for addr, gids in d.items():
                ids = idx.get(addr)
                if ids:
                    for fid in ids:
                        h = hit.get(fid)
                        if h is None:
                            hit[fid] = set(gids)
                        else:
                            h.update(gids)
        ex = front.exact
        for fid, rs, r1, c1, r2, c2 in self.ranges:
            if rs in ex:
                for g in front.hits_range(rs, r1, c1, r2, c2):
                    h = hit.get(fid)
                    if h is None:
                        hit[fid] = set(g)
                    else:
                        h.update(g)
        for fid, gids in hit.items():
            yield self.cells[fid], gids


def compute_impacts(new_wb, sheets_diff) -> list:
    """Impact entries for the changed cells of ``sheets_diff`` (SheetDiff list), via the new workbook."""
    import gc

    was = gc.isenabled()
    gc.disable()   # hundreds of thousands of small containers: generational GC passes cost more than the work
    try:
        return _compute(new_wb, sheets_diff)
    finally:
        if was:
            gc.enable()


def _compute(new_wb, sheets_diff) -> list:
    from .diff import Impact

    groups: List[Tuple[str, str, str]] = []     # (sheet, source ref, kind)
    cells_of: List[list] = []
    for sd in sheets_diff:
        if sd.status in ("added", "removed"):
            continue
        if new_wb.sheet(sd.name) is None:
            continue
        for ch in sd.changes:
            if ch.kind in SOURCE_KINDS:
                groups.append((sd.name, ch.ref, ch.kind))
                cells_of.append(_cells_of(ch.ref))
    if not groups:
        return []

    graph = _Graph(new_wb)
    sheet_idx: Dict[str, int] = {}
    sheet_of: List[str] = []

    def sidx(name: str) -> int:
        i = sheet_idx.get(name)
        if i is None:
            i = sheet_idx[name] = len(sheet_of)
            sheet_of.append(name)
        return i

    front = _Frontier()
    own: List[set] = []
    for gid, (sheet, _ref, _kind) in enumerate(groups):
        cs = set()
        for r, c in cells_of[gid]:
            front.add(sheet, r, c, gid)
            cs.add((sheet, r, c))
        own.append(cs)
    front.seal()

    direct: List[set] = [set() for _ in groups]
    for cell, gids in graph.find(front):
        for g in gids:
            if cell not in own[g]:
                direct[g].add(cell)

    front2 = _Frontier()
    for gid, cs in enumerate(direct):
        for sheet, r, c in cs:
            front2.add(sheet, r, c, gid)
    front2.seal()
    indirect: List[set] = [set() for _ in groups]
    if front2.exact:
        for cell, gids in graph.find(front2):
            for g in gids:
                if cell not in own[g] and cell not in direct[g]:
                    indirect[g].add(cell)

    out = []
    for gid, (sheet, ref, kind) in enumerate(groups):
        if not direct[gid]:
            continue
        d = _compress(((sidx(s), r, c) for s, r, c in direct[gid]), sheet_of)
        i = _compress(((sidx(s), r, c) for s, r, c in indirect[gid]), sheet_of)
        out.append(Impact(sheet=sheet, source=ref, kind=kind,
                          direct=d[:LIMIT], direct_count=len(direct[gid]),
                          indirect=i[:LIMIT], indirect_count=len(indirect[gid])))
    return out
