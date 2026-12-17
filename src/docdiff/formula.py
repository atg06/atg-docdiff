"""Excel A1 reference handling inside formula text.

Two jobs:

* ``translate(formula, drow, dcol)`` - move relative references, exactly as
  Excel does when it fills a *shared formula* down/across. Needed because
  .xlsx files store one master formula and leave the copies empty.
* ``to_r1c1(formula, row, col)`` - a position-independent form, used to tell
  "the same formula copied down 500 rows" apart from a real change.

String literals, quoted sheet names and bracketed structured references are
never touched, and names like LOG10( are recognised as functions, not cells.
"""

from __future__ import annotations

import re
from typing import Callable, Dict, Optional, Tuple

MAX_ROW = 1_048_576
MAX_COL = 16_384

# A1 cell, optional $ anchors
_CELL = r"(\$?)([A-Za-z]{1,3})(\$?)(\d{1,7})"
_COLS = r"(\$?)([A-Za-z]{1,3}):(\$?)([A-Za-z]{1,3})"
_ROWS = r"(\$?)(\d{1,7}):(\$?)(\d{1,7})"

_RE_CELL = re.compile(_CELL)
_RE_COLS = re.compile(_COLS)
_RE_ROWS = re.compile(_ROWS)

_IDENT_CHARS = set("ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789_.\\")


def col_to_num(col: str) -> int:
    n = 0
    for ch in col.upper():
        n = n * 26 + (ord(ch) - 64)
    return n


def num_to_col(n: int) -> str:
    s = ""
    while n > 0:
        n, r = divmod(n - 1, 26)
        s = chr(65 + r) + s
    return s


_A1_FAST = re.compile(r"([A-Z]{1,3})([1-9][0-9]*)\Z")
_COL_CACHE: Dict[str, int] = {}


def split_addr(addr: str) -> Tuple[int, int]:
    """'BC12' -> (12, 55). Hot path (400k calls on big sheets): one regex + a per-letters column cache."""
    m = _A1_FAST.match(addr)   # K-023: plain upper-case A1 (the usual case in files); the rest takes the slow path below
    if m is not None:
        letters = m.group(1)
        col = _COL_CACHE.get(letters)
        if col is None:
            col = 0
            for ch in letters:
                col = col * 26 + ord(ch) - 64
            _COL_CACHE[letters] = col
        return int(m.group(2)), col
    col = 0
    i = 0
    n = len(addr)
    if i < n and addr[i] == "$":
        i += 1
    start = i
    while i < n:
        o = ord(addr[i])
        if 65 <= o <= 90:
            col = col * 26 + (o - 64)
        elif 97 <= o <= 122:
            col = col * 26 + (o - 96)
        else:
            break
        i += 1
    letters = i - start
    if i < n and addr[i] == "$":
        i += 1
    digits = addr[i:]
    if not (1 <= letters <= 3) or not digits.isdigit() or not digits.isascii():
        raise ValueError(addr)
    return int(digits), col


def make_addr(row: int, col: int) -> str:
    return f"{num_to_col(col)}{row}"


def _rewrite(formula: str, on_cell: Callable, on_cols: Callable, on_rows: Callable) -> str:
    """Walk formula text, calling handlers for references outside literals."""
    out = []
    i, n = 0, len(formula)
    while i < n:
        ch = formula[i]
        if ch == '"':  # string literal, "" is an escaped quote
            j = i + 1
            while j < n:
                if formula[j] == '"':
                    if j + 1 < n and formula[j + 1] == '"':
                        j += 2
                        continue
                    break
                j += 1
            out.append(formula[i : j + 1])
            i = j + 1
            continue
        if ch == "'":  # quoted sheet name, '' is an escaped quote
            j = i + 1
            while j < n:
                if formula[j] == "'":
                    if j + 1 < n and formula[j + 1] == "'":
                        j += 2
                        continue
                    break
                j += 1
            out.append(formula[i : j + 1])
            i = j + 1
            continue
        if ch == "[":  # structured ref / external book index: opaque
            depth, j = 0, i
            while j < n:
                if formula[j] == "[":
                    depth += 1
                elif formula[j] == "]":
                    depth -= 1
                    if depth == 0:
                        break
                j += 1
            out.append(formula[i : j + 1])
            i = j + 1
            continue
        prev = formula[i - 1] if i > 0 else ""
        if ch == "$" or ch.isalnum():
            if prev and _is_ident(prev):
                out.append(ch)
                i += 1
                continue
            m = _RE_COLS.match(formula, i)
            if m and not _followed_by_ident(formula, m.end()):
                out.append(on_cols(m))
                i = m.end()
                continue
            m = _RE_ROWS.match(formula, i)
            if m and not _followed_by_ident(formula, m.end()) and not _decimal_context(formula, i, m.end()):
                out.append(on_rows(m))
                i = m.end()
                continue
            m = _RE_CELL.match(formula, i)
            if m and not _followed_by_ident(formula, m.end()) and not _is_call(formula, m.end()):
                if col_to_num(m.group(2)) <= MAX_COL and 1 <= int(m.group(4)) <= MAX_ROW:
                    out.append(on_cell(m))
                    i = m.end()
                    continue
            # consume the whole identifier/number so we don't match inside it
            j = i
            while j < n and (_is_ident(formula[j]) or formula[j] == "$"):
                j += 1
            out.append(formula[i:j])
            i = j
            continue
        out.append(ch)
        i += 1
    return "".join(out)


def _is_ident(ch: str) -> bool:
    return ch.isalnum() or ch in "_.\\"


def _followed_by_ident(s: str, end: int) -> bool:
    # "Q1!A1": Q1 is a sheet name, not a cell
    return end < len(s) and (_is_ident(s[end]) or s[end] == "!")


def _is_call(s: str, end: int) -> bool:
    j = end
    while j < len(s) and s[j] == " ":
        j += 1
    return j < len(s) and s[j] == "("


def _decimal_context(s: str, start: int, end: int) -> bool:
    return (start > 0 and s[start - 1] == ".") or (end < len(s) and s[end] == ".")


def translate(formula: str, drow: int, dcol: int) -> str:
    """Shift relative references by (drow, dcol); out-of-range -> #REF!."""
    if not formula or (drow == 0 and dcol == 0):
        return formula

    def cell(m: re.Match) -> str:
        cabs, col, rabs, row = m.group(1), m.group(2), m.group(3), int(m.group(4))
        c = col_to_num(col) + (0 if cabs else dcol)
        r = row + (0 if rabs else drow)
        if not (1 <= c <= MAX_COL and 1 <= r <= MAX_ROW):
            return "#REF!"
        return f"{cabs}{num_to_col(c)}{rabs}{r}"

    def cols(m: re.Match) -> str:
        a1, c1, a2, c2 = m.groups()
        n1 = col_to_num(c1) + (0 if a1 else dcol)
        n2 = col_to_num(c2) + (0 if a2 else dcol)
        if not (1 <= n1 <= MAX_COL and 1 <= n2 <= MAX_COL):
            return "#REF!"
        return f"{a1}{num_to_col(n1)}:{a2}{num_to_col(n2)}"

    def rows(m: re.Match) -> str:
        a1, r1, a2, r2 = m.groups()
        n1 = int(r1) + (0 if a1 else drow)
        n2 = int(r2) + (0 if a2 else drow)
        if not (1 <= n1 <= MAX_ROW and 1 <= n2 <= MAX_ROW):
            return "#REF!"
        return f"{a1}{n1}:{a2}{n2}"

    return _rewrite(formula, cell, cols, rows)


def to_r1c1(formula: Optional[str], row: int, col: int) -> Optional[str]:
    """Position-independent form of a formula located at (row, col)."""
    if formula is None:
        return None

    def cell(m: re.Match) -> str:
        cabs, c, rabs, r = m.group(1), col_to_num(m.group(2)), m.group(3), int(m.group(4))
        rs = f"R{r}" if rabs else f"R[{r - row}]"
        cs = f"C{c}" if cabs else f"C[{c - col}]"
        return rs + cs

    def cols(m: re.Match) -> str:
        a1, c1, a2, c2 = m.groups()
        f = lambda a, c: f"C{col_to_num(c)}" if a else f"C[{col_to_num(c) - col}]"
        return f"{f(a1, c1)}:{f(a2, c2)}"

    def rows(m: re.Match) -> str:
        a1, r1, a2, r2 = m.groups()
        f = lambda a, r: f"R{r}" if a else f"R[{int(r) - row}]"
        return f"{f(a1, r1)}:{f(a2, r2)}"

    return _rewrite(formula, cell, cols, rows)


# --------------------------------------------------------------------------
# OZ-042: row insert/delete reference shifting
# --------------------------------------------------------------------------
def _qualifier(formula: str, pos: int) -> Optional[str]:
    """Sheet name written right before a reference at ``pos`` ("Sheet1!" / "'My Sheet'!"), else None."""
    if pos < 1 or formula[pos - 1] != "!":
        return None
    j = pos - 2
    if j >= 0 and formula[j] == "'":
        k = j - 1
        while k >= 0:
            if formula[k] == "'":
                if k > 0 and formula[k - 1] == "'":
                    k -= 2
                    continue
                break
            k -= 1
        return formula[k + 1 : j].replace("''", "'")
    k = j
    while k >= 0 and (_is_ident(formula[k])):
        k -= 1
    return formula[k + 1 : j + 1]


def _op_point(r: int, ops) -> Optional[int]:
    for kind, at, n in ops:
        if kind == "insert":
            if r >= at:
                r += n
        else:
            if at <= r < at + n:
                return None
            if r >= at + n:
                r -= n
    return r


def _op_range(s: int, e: int, ops) -> Optional[Tuple[int, int]]:
    for kind, at, n in ops:
        if kind == "insert":
            if s >= at:
                s += n
            if e >= at:
                e += n
        else:
            if at <= s < at + n:
                s = at
            elif s >= at + n:
                s -= n
            if at <= e < at + n:
                e = at - 1
            elif e >= at + n:
                e -= n
        if s > e or e < 1:
            return None
    return s, e


def _shift(formula: Optional[str], ops, sheet: Optional[str], home: Optional[str], axis: int) -> Optional[str]:
    """Shared engine of shift_rows (axis 0) and shift_cols (axis 1)."""
    if not formula or not ops:
        return formula
    want = sheet.casefold() if sheet is not None else None
    home_cf = home.casefold() if home is not None else None

    def targeted(pos: int) -> bool:
        if want is None:
            return True
        q = _qualifier(formula, pos)
        who = q.casefold() if q is not None else home_cf
        return who == want

    pending = {}  # end-of-range position -> replacement text

    def put(g, n: int) -> str:
        """Cell text with its row (axis 0) or column (axis 1) number replaced by n."""
        if axis == 0:
            return f"{g[0]}{g[1]}{g[2]}{n}"
        return f"{g[0]}{num_to_col(n)}{g[2]}{g[3]}"

    def num(g) -> int:
        return int(g[3]) if axis == 0 else col_to_num(g[1])

    def cell(m: re.Match) -> str:
        if m.start() in pending:
            return pending.pop(m.start())
        g = m.groups()
        orig = m.group(0)
        end = None
        if m.end() < len(m.string) and m.string[m.end()] == ":":
            end = _RE_CELL.match(m.string, m.end() + 1)
            if end is not None and (_followed_by_ident(m.string, end.end()) or _is_call(m.string, end.end())):
                end = None
        tgt = targeted(m.start())
        if end is None:
            if not tgt:
                return orig
            nr = _op_point(num(g), ops)
            return "#REF!" if nr is None else put(g, nr)
        eorig = end.group(0)
        if not tgt:
            pending[end.start()] = eorig
            return orig
        eg = end.groups()
        rng = _op_range(num(g), num(eg), ops)
        if rng is None:
            pending[end.start()] = ""
            return "#REF!"
        pending[end.start()] = put(eg, rng[1])
        return put(g, rng[0])

    def cols(m: re.Match) -> str:
        if axis == 0 or not targeted(m.start()):
            return m.group(0)
        a1, c1, a2, c2 = m.groups()
        rng = _op_range(col_to_num(c1), col_to_num(c2), ops)
        if rng is None:
            return "#REF!"
        return f"{a1}{num_to_col(rng[0])}:{a2}{num_to_col(rng[1])}"

    def rows(m: re.Match) -> str:
        if axis == 1 or not targeted(m.start()):
            return m.group(0)
        a1, r1, a2, r2 = m.groups()
        rng = _op_range(int(r1), int(r2), ops)
        if rng is None:
            return "#REF!"
        return f"{a1}{rng[0]}:{a2}{rng[1]}"

    out = _rewrite(formula, cell, cols, rows)
    if "#REF!" in out:
        out = out.replace("#REF!:", "#REF!")
        if "!#REF!" in out:   # Excel drops the sheet qualifier of a dead reference
            out = _RE_DEAD_QUAL.sub("#REF!", out)
    return out


_RE_DEAD_QUAL = re.compile(r"(?:'(?:[^']|'')+'|[A-Za-z0-9_.\\]+)!#REF!")


def shift_rows(formula: Optional[str], ops, sheet: Optional[str] = None, home: Optional[str] = None) -> Optional[str]:
    """Move row references the way Excel does after row inserts/deletes. # OZ-042

    ``ops`` is a list applied in order: ("insert", at, n) / ("delete", at, n), each ``at``
    being a row number in the sheet as it is *after* the previous ops.  References to a
    deleted row become #REF!; a range that contains the insertion point grows.
    Only references to ``sheet`` are touched (an unqualified reference belongs to ``home``);
    with ``sheet=None`` every reference is shifted.
    """
    return _shift(formula, ops, sheet, home, 0)


_RE_COLTOK = re.compile(r"(?<![A-Za-z0-9_.$])\$?([A-Za-z]{1,3})\$?\d|(?<![A-Za-z0-9_.$])\$?([A-Za-z]{1,3}):\$?([A-Za-z]{1,3})(?![A-Za-z0-9_(])")


def max_col_hint(formula: str) -> int:
    """Upper bound of the column numbers an A1-style formula can reference (OZ-047 perf).

    Conservative: anything cell-shaped counts (also inside strings / sheet names), so a result
    below an insert/delete position proves ``shift_cols`` would leave the formula unchanged.
    """
    m = 0
    for g in _RE_COLTOK.finditer(formula):
        for x in g.groups():
            if x:
                n = col_to_num(x)
                if n > m:
                    m = n
    return m


def shift_cols(formula: Optional[str], ops, sheet: Optional[str] = None, home: Optional[str] = None) -> Optional[str]:
    """Column twin of shift_rows (``at`` is a column number). # OZ-047"""
    return _shift(formula, ops, sheet, home, 1)


# --------------------------------------------------------------------------
# OZ-055: reference extraction (dependency graph)
# --------------------------------------------------------------------------
def extract_refs(formula: Optional[str]) -> list:
    """All references in a formula as (sheet|None, row1, col1, row2, col2); None = the formula's own sheet. # OZ-055

    Ranges, whole-column (A:C) and whole-row (2:5) references are included; single cells have
    row1 == row2 and col1 == col2.  Literals, quoted sheet names and structured references are skipped.
    """
    out: list = []
    if not formula:
        return out
    pending = set()

    def cell(m: re.Match) -> str:
        if m.start() in pending:
            return ""
        end = None
        if m.end() < len(m.string) and m.string[m.end()] == ":":
            end = _RE_CELL.match(m.string, m.end() + 1)
            if end is not None and (_followed_by_ident(m.string, end.end()) or _is_call(m.string, end.end())):
                end = None
        q = _qualifier(formula, m.start())
        r1, c1 = int(m.group(4)), col_to_num(m.group(2))
        if end is None:
            out.append((q, r1, c1, r1, c1))
        else:
            pending.add(end.start())
            r2, c2 = int(end.group(4)), col_to_num(end.group(2))
            out.append((q, min(r1, r2), min(c1, c2), max(r1, r2), max(c1, c2)))
        return ""

    def cols(m: re.Match) -> str:
        a, b = col_to_num(m.group(2)), col_to_num(m.group(4))
        out.append((_qualifier(formula, m.start()), 1, min(a, b), MAX_ROW, max(a, b)))
        return ""

    def rows(m: re.Match) -> str:
        a, b = int(m.group(2)), int(m.group(4))
        out.append((_qualifier(formula, m.start()), min(a, b), 1, max(a, b), MAX_COL))
        return ""

    _rewrite(formula, cell, cols, rows)
    return out
