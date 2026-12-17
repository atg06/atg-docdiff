"""Output formats: terminal text, Markdown (PR comments), JSON and HTML."""

from __future__ import annotations

import html
import json
import os
import re
import sys
from dataclasses import asdict, fields, is_dataclass, replace
from typing import Any, List, Optional

from . import __version__
from .textsafe import one_line, visible
from .i18n import t, get_lang, warning_text, meta_text, display_name  # OZ-046
from .diff import DiffResult, Hunk, KIND_ORDER
import base64
import hashlib

def kind_label(kind: str) -> str:  # OZ-046
    return t("kind." + kind) if kind in ("xlsx", "docx", "pptx", "empty") else kind


def change_label(kind: str) -> str:  # OZ-046
    return t("change." + kind)


def status_label(status: str) -> str:  # OZ-046
    return t("status." + status) if status in ("modified", "added", "removed", "renamed", "unchanged") else status


def _wmsg(w) -> str:  # OZ-046: translate by warning code; unknown code keeps the message
    return warning_text(w.code, w.message)


# --------------------------------------------------------------------------
# untrusted text -> safe to display
# --------------------------------------------------------------------------
# See textsafe.py: control/bidi characters are shown, never obeyed, and
# newlines inside content can never create fake lines in a report.
def _clean(obj: Any) -> Any:
    if isinstance(obj, str):
        return one_line(obj)
    if isinstance(obj, list):
        return [_clean(x) for x in obj]
    if isinstance(obj, tuple):
        return tuple(_clean(x) for x in obj)
    if isinstance(obj, dict):
        return {k: _clean(v) for k, v in obj.items()}
    if is_dataclass(obj) and not isinstance(obj, type):
        return replace(obj, **{f.name: _clean(getattr(obj, f.name)) for f in fields(obj) if f.init})
    return obj


def sanitized(res: DiffResult) -> DiffResult:
    return _clean(res)


# --------------------------------------------------------------------------
# color
# --------------------------------------------------------------------------
class Palette:
    def __init__(self, enabled: bool):
        e = enabled
        self.reset = "\033[0m" if e else ""
        self.bold = "\033[1m" if e else ""
        self.dim = "\033[2m" if e else ""
        self.red = "\033[31m" if e else ""
        self.green = "\033[32m" if e else ""
        self.yellow = "\033[33m" if e else ""
        self.cyan = "\033[36m" if e else ""
        self.magenta = "\033[35m" if e else ""
        self.red_hl = "\033[1;37;41m" if e else ""
        self.green_hl = "\033[1;30;42m" if e else ""


def want_color(mode: str, stream=None) -> bool:
    stream = stream or sys.stdout
    if mode == "always":
        return True
    if mode == "never":
        return False
    if os.environ.get("NO_COLOR"):
        return False
    if os.environ.get("FORCE_COLOR"):
        return True
    return hasattr(stream, "isatty") and stream.isatty() and os.environ.get("TERM") != "dumb"


def _clip(s: Optional[str], limit: int = 160) -> str:
    if s is None:
        return ""
    s = s.replace("\n", "\\n")
    return s if len(s) <= limit else s[: limit - 1] + "\u2026"


def _n(n: int, key: str) -> str:  # OZ-046
    return t("n." + key, n=n)


def summary_line(res: DiffResult) -> str:
    if res.identical:
        return t("no_changes")
    st = res.stats
    if res.kind == "xlsx":
        parts = []
        if st.get("cells_changed"):
            touched = sum(1 for s in res.sheets if s.changes)
            parts.append(t("sum.cells", cells=_n(st["cells_changed"], "cell"), sheets=_n(touched, "sheet")))
        for key, k2 in (("sheets_added", "sum.sheets_added"), ("sheets_removed", "sum.sheets_removed"),
                        ("sheets_renamed", "sum.sheets_renamed")):
            if st.get(key):
                parts.append(t(k2, x=_n(st[key], "sheet")))
        if st.get("recalc"):
            parts.append(t("sum.recalc", x=_n(st["recalc"], "result")))
        if res.names:
            parts.append(t("sum.names", x=_n(len(res.names), "setting")))
        if not parts:
            parts.append(t("sum.structure"))
    else:
        parts = []
        for key, k2 in (("lines_changed", "sum.lines_changed"), ("lines_added", "sum.lines_added"),
                        ("lines_removed", "sum.lines_removed")):
            if st.get(key):
                parts.append(t(k2, n=st[key]))
        if get_lang() == "tr":
            parts = parts or [t("sum.changed")]
        else:  # keep the exact English wording: "1 changed, 2 added line(s)"
            parts = [t("sum.lines", parts=", ".join(parts))] if parts else [t("sum.changed")]
    if res.warnings:
        parts.append(_n(len(res.warnings), "warning"))
    return " \u00b7 ".join(parts)


# --------------------------------------------------------------------------
# OZ-055 impact lines ("B3 -> D3, D10 (+4)"), shared by text / markdown / html
# --------------------------------------------------------------------------
IMPACT_SOURCES = 15        # impact lines shown in text/markdown (html shows more); --max-lines 0 shows all
IMPACT_DIRECT = 6          # listed cells/ranges per level before "(+N)"
IMPACT_INDIRECT = 4


def _item_cells(item: str) -> int:
    """Cells in one listed item: 'Sheet!D2:D9' -> 8, 'Sheet!E1' -> 1."""
    ref = item.rsplit("!", 1)[-1]
    first, _, last = ref.partition(":")
    if not last:
        return 1
    m1, m2 = re.search(r"\d+", first), re.search(r"\d+", last)
    return abs(int(m2.group()) - int(m1.group())) + 1 if m1 and m2 else 1


def _targets(items: List[str], count: int, shown: int, home: str) -> str:
    keep = items[:shown]
    rest = max(0, count - sum(_item_cells(x) for x in keep))
    names = [x[len(home) + 1:] if x.startswith(home + "!") else x for x in keep]
    return ", ".join(names) + (f" (+{rest})" if rest else "")


def impact_line(imp, multi_sheet: bool, direct_shown: int = IMPACT_DIRECT, indirect_shown: int = IMPACT_INDIRECT) -> str:
    """'B3 \u2192 D3, D10 (+4); then: F3 (+1)'  (sheet prefix only when the workbook has several sheets)."""
    src = f"{imp.sheet}!{imp.source}" if multi_sheet else imp.source
    line = f"{src} \u2192 {_targets(imp.direct, imp.direct_count, direct_shown, imp.sheet)}"
    if imp.indirect_count:
        line += f"; {t('impact.then')}: {_targets(imp.indirect, imp.indirect_count, indirect_shown, imp.sheet)}"
    return line


def _impact_lines(res: DiffResult, limit: int) -> List[str]:
    multi = len({i.sheet for i in res.impacts}) > 1 or len(res.sheets) > 1
    return [impact_line(i, multi) for i in res.impacts[:limit]]


def _wmeta_title(res: DiffResult) -> str:
    return t("workbook") if res.kind == "xlsx" else t("pkg")


# --------------------------------------------------------------------------
# terminal text
# --------------------------------------------------------------------------
def to_text(res: DiffResult, color: bool = False, max_lines: int = 200) -> str:
    res = sanitized(res)
    c = Palette(color)
    out: List[str] = []
    out.append(f"{c.bold}{display_name(res.old_name)}{c.reset} \u2192 {c.bold}{display_name(res.new_name)}{c.reset}  {c.dim}({kind_label(res.kind)}){c.reset}")
    if res.identical:
        out.append(f"{c.green}{t('no_changes')}{c.reset}")
        return "\n".join(out) + "\n"
    if res.warnings:
        out.append("")
        out.append(f"{c.yellow}{c.bold}{t('warnings')}{c.reset}")
        for w in res.warnings:
            where = ""
            if w.where:
                shown = w.where[:3]
                more = len(w.where) - len(shown)
                where = ": " + ", ".join(shown) + (" " + t("more_where", n=more) if more > 0 else "")
            out.append(f"  {c.yellow}\u26a0 {_wmsg(w)}{c.reset}{where}")
    if res.kind == "xlsx":
        _text_workbook(res, c, out, max_lines)
    else:
        _text_hunks(res, c, out, max_lines)
    if res.impacts:   # OZ-055
        n = len(res.impacts) if max_lines == 0 else IMPACT_SOURCES
        out.append("")
        out.append(f"{c.cyan}{c.bold}{t('impact.title')}{c.reset}")
        for ln in _impact_lines(res, n):
            out.append(f"  {ln}")  # OZ-046: the heading says "Impact"; no repeated prefix
        if len(res.impacts) > n:
            out.append(f"  {c.dim}{t('impact.more', n=len(res.impacts) - n)}{c.reset}")
    if res.workbook_meta:   # OZ-051 (macro project)
        out.append("")
        out.append(f"{c.cyan}{c.bold}{_wmeta_title(res)}{c.reset}")
        for op, tx in res.workbook_meta:
            col = {"+": c.green, "-": c.red}.get(op, c.yellow)
            out.append(f"  {col}{op} {meta_text(tx)}{c.reset}")
    out.append("")
    out.append(f"{c.bold}{t('summary')}{c.reset} {summary_line(res)}")
    return "\n".join(out) + "\n"


def _text_workbook(res: DiffResult, c: Palette, out: List[str], max_lines: int) -> None:
    budget = max_lines if max_lines > 0 else 10**9
    used = 0  # total across all sheets (not per sheet)
    for sd in res.sheets:
        if not sd.changed:
            continue
        out.append("")
        title = f'{t("sheet")} "{sd.name}"'
        if sd.status == "renamed":
            title = f'{t("sheet")} "{sd.old_name}" \u2192 "{sd.name}"'
        color = {"added": c.green, "removed": c.red, "renamed": c.magenta}.get(sd.status, c.cyan)
        out.append(f"{color}{c.bold}{title}{c.reset}  {c.dim}{status_label(sd.status)}{c.reset}")
        for op, text in sd.meta:
            col = {"+": c.green, "-": c.red}.get(op, c.yellow)
            out.append(f"  {col}{op} {meta_text(text)}{c.reset}")
        width = max((len(ch.ref) for ch in sd.changes), default=4)
        lw = max(15, max((len(change_label(ch.kind)) for ch in sd.changes), default=0))
        for n, ch in enumerate(sd.changes):
            if used >= budget:
                out.append(f"  {c.dim}{t('truncated_more', n=len(sd.changes) - n)}{c.reset}")
                break
            used += 1
            label = change_label(ch.kind)
            first = ch.ref.split(":")[0]
            cnt = f"  {c.dim}{t('cells_shown', n=ch.count, first=first)}{c.reset}" if ch.count > 1 else ""
            if ch.kind == "added":
                body = f"{c.green}{_clip(ch.new)}{c.reset}"
                sym = f"{c.green}+{c.reset}"
            elif ch.kind == "removed":
                body = f"{c.red}{_clip(ch.old)}{c.reset}"
                sym = f"{c.red}-{c.reset}"
            else:
                body = f"{c.red}{_clip(ch.old)}{c.reset}  \u27f6  {c.green}{_clip(ch.new)}{c.reset}"
                sym = f"{c.yellow}~{c.reset}"
            lab_col = c.yellow if ch.kind == "formula->value" else c.dim
            out.append(f"  {sym} {ch.ref.ljust(width)}  {lab_col}{label:<{lw}}{c.reset} {body}{cnt}")
        if sd.recalc:
            out.append(f"  {c.dim}\u00b7 {t('recalc_note', x=_n(sd.recalc, 'formula_result'))}{c.reset}")
    if res.names:
        out.append("")
        out.append(f"{c.cyan}{c.bold}{t('workbook')}{c.reset}")
        for k, a, b in res.names:
            if a is None:
                out.append(f"  {c.green}+ {k} = {b}{c.reset}")
            elif b is None:
                out.append(f"  {c.red}- {k} = {a}{c.reset}")
            else:
                out.append(f"  {c.yellow}~ {k}:{c.reset} {c.red}{a}{c.reset} \u27f6 {c.green}{b}{c.reset}")


def _text_hunks(res: DiffResult, c: Palette, out: List[str], max_lines: int) -> None:
    budget = max_lines if max_lines > 0 else 10**9
    used = 0
    for h in res.hunks:
        out.append("")
        out.append(f"{c.cyan}@@ {h.section or t('document')} @@{c.reset}")
        for idx, (op, text) in enumerate(h.lines):
            if used >= budget:
                out.append(f"{c.dim}{t('truncated')}{c.reset}")
                return
            used += 1
            if op == " ":
                out.append(f"{c.dim}  {text}{c.reset}")
                continue
            segs = h.words.get(idx)
            base = c.red if op == "-" else c.green
            hl = c.red_hl if op == "-" else c.green_hl
            if segs and c.reset:
                body = "".join(
                    (f"{hl}{t}{c.reset}{base}" if s != "=" else t) for s, t in segs
                )
            elif segs:
                body = "".join((("[-" + t + "-]") if s == "-" else ("{+" + t + "+}") if s == "+" else t) for s, t in segs)
            else:
                body = text
            out.append(f"{base}{op} {body}{c.reset}")


# --------------------------------------------------------------------------
# markdown (safe for GitHub comments)
# --------------------------------------------------------------------------
def md_escape(s: Optional[str], limit: int = 200) -> str:
    s = visible(_clip(s, limit))
    s = re.sub(r"([\\`*_{}\[\]#|~!$])", r"\\\1", s)   # markdown syntax ($ = GitHub math)
    s = html.escape(s, quote=False)          # neutralise raw HTML
    s = s.replace("@", "&#64;")              # never ping anyone
    return s


def _fence(body: str) -> str:
    longest = max((len(m) for m in re.findall(r"`+", body)), default=0)
    return "`" * max(3, longest + 1)


def to_markdown(res: DiffResult, max_lines: int = 200, title: Optional[str] = None) -> str:
    res = sanitized(res)
    title = visible(title) if title else title
    out: List[str] = []
    icon = {"xlsx": "\U0001F4CA", "docx": "\U0001F4DD", "pptx": "\U0001F4FD\ufe0f"}.get(res.kind, "\U0001F4C4")
    name = title or res.new_name
    out.append(f"### {icon} {md_escape(name)}  \u2014 {kind_label(res.kind)}")
    out.append("")
    out.append(f"**{md_escape(summary_line(res))}**")
    if res.identical:
        return "\n".join(out) + "\n"
    if res.warnings:
        out.append("")
        out.append("> [!WARNING]")
        for w in res.warnings:
            where = ""
            if w.where:
                shown = w.where[:8]
                more = len(w.where) - len(shown)
                where = ": " + ", ".join(md_escape(x, 60) for x in shown) + (" " + t("more_where", n=more) if more > 0 else "")
            out.append(f"> - {md_escape(_wmsg(w))}{where}")
    budget = max_lines if max_lines > 0 else 10**9
    if res.kind == "xlsx":
        used = 0
        for sd in res.sheets:
            if not sd.changed:
                continue
            out.append("")
            ttl = f"{t('sheet')} {md_escape(sd.name)}"
            if sd.status == "renamed":
                ttl = f"{t('sheet')} {md_escape(sd.old_name)} \u2192 {md_escape(sd.name)}"
            out.append(f"#### {ttl} _({status_label(sd.status)})_")
            for op, text in sd.meta:
                out.append(f"- `{op}` {md_escape(meta_text(text))}")
            if sd.changes:
                out.append("")
                out.append(f"| {t('md.cell')} | {t('md.change')} | {t('md.before')} | {t('md.after')} |")
                out.append("|---|---|---|---|")
                for ch in sd.changes:
                    if used >= budget:
                        out.append(f"| \u2026 | | | {t('md.total', n=len(sd.changes))} |")
                        break
                    used += 1
                    ref = md_escape(ch.ref) + (" " + t("md.cells_first", n=ch.count) if ch.count > 1 else "")
                    kind = ("\u26a0\ufe0f " if ch.kind == "formula->value" else "") + change_label(ch.kind)
                    out.append(f"| {ref} | {kind} | {md_escape(ch.old, 120)} | {md_escape(ch.new, 120)} |")
            if sd.recalc:
                out.append("\n_" + t("md.recalc", n=sd.recalc) + "_")
        if res.names:
            out.append("")
            out.append(f"#### {t('workbook')}")
            for k, a, b in res.names:
                out.append(f"- {md_escape(k)}: {md_escape(a) if a is not None else t('md.none')} \u2192 {md_escape(b) if b is not None else t('md.none')}")
    else:
        lines: List[str] = []
        for h in res.hunks:
            lines.append(f"@@ {h.section or t('document')} @@")
            for op, text in h.lines:
                lines.append(f"{op} {text}")
        truncated = len(lines) > budget
        lines = lines[:budget]
        body = "\n".join(lines)
        fence = _fence(body)
        out.append("")
        out.append(f"{fence}diff")
        out.append(body)
        out.append(fence)
        if truncated:
            out.append(t("md.truncated"))
    if res.impacts:   # OZ-055
        n = len(res.impacts) if max_lines == 0 else IMPACT_SOURCES
        out.append("")
        out.append(f"#### {t('impact.title')}")
        for ln in _impact_lines(res, n):
            out.append(f"- {md_escape(ln, 300)}")
        if len(res.impacts) > n:
            out.append(f"- _{md_escape(t('impact.more', n=len(res.impacts) - n), 200)}_")
    if res.workbook_meta:   # OZ-051
        out.append("")
        out.append(f"#### {_wmeta_title(res)}")
        for op, tx in res.workbook_meta:
            out.append(f"- `{op}` {md_escape(meta_text(tx), 400)}")
    return "\n".join(out) + "\n"


# --------------------------------------------------------------------------
# json
# --------------------------------------------------------------------------
def to_json_obj(res: DiffResult) -> dict:
    d = asdict(res)
    d["identical"] = res.identical
    d["summary"] = summary_line(res)
    d["lang"] = get_lang()  # OZ-046: keys stay English, summary is translated
    d["tool"] = {"name": "atg-docdiff", "version": __version__}
    for h in d.get("hunks", []):
        h["words"] = {str(k): v for k, v in h["words"].items()}
    return d


def to_json(res: DiffResult) -> str:
    text = json.dumps(to_json_obj(res), ensure_ascii=False, indent=2)
    return _JSON_INVISIBLE.sub(lambda m: "\\u%04x" % ord(m.group()), text) + "\n"


_JSON_INVISIBLE = re.compile("[\x7f-\x9f\u200b-\u200f\u202a-\u202e\u2060-\u2069\ufeff]")


# --------------------------------------------------------------------------
# html (self-contained; OZ-054 interactive: filter, collapse, search)
# --------------------------------------------------------------------------
# Progressive enhancement: the report is complete without JavaScript.  The toolbar is
# `hidden` until the one inline script (allowed by its sha256 in the CSP, nothing else is
# allowed to run, no external resource) switches it on.
_CSS = """
:root{--bg:#fbfaf7;--fg:#1d1d1b;--mut:#6b6962;--card:#fff;--line:#e7e3da;--add:#e3f4e6;--addfg:#17642a;--del:#fbe7e6;--delfg:#a12a22;--chg:#fff4d6;--chgfg:#7a5200;--acc:#3b5bdb}
@media (prefers-color-scheme:dark){:root{--bg:#141413;--fg:#ecebe6;--mut:#9b988f;--card:#1d1d1b;--line:#2e2d2a;--add:#16301d;--addfg:#8fd6a0;--del:#3a1a18;--delfg:#f2a39b;--chg:#352a10;--chgfg:#f0cd7a;--acc:#91a7ff}}
*{box-sizing:border-box}[hidden]{display:none!important}body{margin:0;background:var(--bg);color:var(--fg);font:15px/1.5 system-ui,-apple-system,Segoe UI,Roboto,sans-serif}
main{max-width:1100px;margin:0 auto;padding:32px 20px 60px}
header h1{font-size:22px;margin:0 0 4px}header p{margin:0;color:var(--mut)}
.files{font-family:ui-monospace,SFMono-Regular,Consolas,monospace;font-size:13px;word-break:break-all}
.cards{display:flex;gap:10px;flex-wrap:wrap;margin:20px 0}
.card{background:var(--card);border:1px solid var(--line);border-radius:10px;padding:10px 14px;min-width:120px}
.card b{display:block;font-size:22px}.card span{color:var(--mut);font-size:12px;text-transform:uppercase;letter-spacing:.04em}
.warn{background:var(--chg);color:var(--chgfg);border-radius:10px;padding:12px 16px;margin:16px 0}
.warn ul{margin:6px 0 0;padding-left:20px}
#bar{position:sticky;top:0;z-index:2;background:var(--bg);padding:8px 0;margin:8px 0;display:flex;gap:8px;flex-wrap:wrap;align-items:center}
#bar button,#bar input{font:inherit;font-size:13px;color:var(--fg);background:var(--card);border:1px solid var(--line);border-radius:99px;padding:4px 12px}
#bar button{cursor:pointer}#bar button[aria-pressed=true]{background:var(--acc);border-color:var(--acc);color:var(--bg)}
#bar input{border-radius:8px;min-width:200px;flex:1;max-width:320px}#cnt{color:var(--mut);font-size:12px}
section{background:var(--card);border:1px solid var(--line);border-radius:12px;margin:18px 0;overflow:hidden}
summary{font-size:15px;font-weight:700;margin:0;padding:12px 16px;display:flex;gap:10px;align-items:center;cursor:pointer;list-style:none}
summary::-webkit-details-marker{display:none}summary::before{content:"\\25B8";color:var(--mut);transition:transform .15s}
details[open]>summary{border-bottom:1px solid var(--line)}details[open]>summary::before{transform:rotate(90deg)}
.badge{font-size:11px;font-weight:600;padding:2px 8px;border-radius:99px;background:var(--line);color:var(--mut);text-transform:uppercase}
.badge.added{background:var(--add);color:var(--addfg)}.badge.removed{background:var(--del);color:var(--delfg)}.badge.renamed,.badge.modified{background:var(--chg);color:var(--chgfg)}
table{border-collapse:collapse;width:100%;font-size:13px}
th,td{text-align:left;padding:7px 12px;border-bottom:1px solid var(--line);vertical-align:top}
th{color:var(--mut);font-weight:600;font-size:12px}
td.mono,pre,.mono{font-family:ui-monospace,SFMono-Regular,Consolas,monospace;word-break:break-word;white-space:pre-wrap}
td.old{background:var(--del);color:var(--delfg)}td.new{background:var(--add);color:var(--addfg)}
tr.k-formula-value td.kind{color:var(--chgfg);font-weight:700}
.meta{padding:8px 16px;margin:0;list-style:none;font-size:13px}
.note{color:var(--mut);font-size:13px;padding:8px 16px}
.hunk{font-family:ui-monospace,SFMono-Regular,Consolas,monospace;font-size:13px}
.hunk div{padding:1px 16px;white-space:pre-wrap;word-break:break-word}
.hunk .ctx{color:var(--mut)}.hunk .add{background:var(--add)}.hunk .del{background:var(--del)}
.hunk ins{background:#2f9e44;color:#fff;text-decoration:none;border-radius:2px}.hunk del{background:#e03131;color:#fff;text-decoration:none;border-radius:2px}
footer{color:var(--mut);font-size:12px;margin-top:30px}
"""

# The only script of the report. Plain DOM calls (no innerHTML / eval / network).
_JS = """(function(){
var bar=document.getElementById('bar'),q=document.getElementById('q');
if(!bar||!q){return;}
var items=[].slice.call(document.querySelectorAll('[data-k]')),
secs=[].slice.call(document.querySelectorAll('section.sec')),
btns=[].slice.call(document.querySelectorAll('[data-f]')),
cnt=document.getElementById('cnt'),none=document.getElementById('none'),
txt=items.map(function(e){return e.textContent.toLowerCase();}),f='all';
function run(){
var s=q.value.trim().toLowerCase(),n=0,filtering=(f!=='all'||s!=='');
items.forEach(function(e,i){
var ok=(f==='all'||e.getAttribute('data-k')===f)&&(s===''||txt[i].indexOf(s)>-1);
e.hidden=!ok;if(ok){n++;}});
secs.forEach(function(x){
var all=x.querySelectorAll('[data-k]'),vis=x.querySelectorAll('[data-k]:not([hidden])');
x.hidden=all.length>0&&vis.length===0;
var d=x.querySelector('details');if(d&&filtering&&vis.length>0){d.open=true;}});
cnt.textContent=cnt.getAttribute('data-t').replace('{n}',n);
none.hidden=!(filtering&&n===0);}
btns.forEach(function(b){b.addEventListener('click',function(){
f=b.getAttribute('data-f');
btns.forEach(function(o){o.setAttribute('aria-pressed',o===b?'true':'false');});run();});});
q.addEventListener('input',run);
function all(open){[].slice.call(document.querySelectorAll('section.sec details')).forEach(function(d){d.open=open;});}
document.getElementById('xa').addEventListener('click',function(){all(true);});
document.getElementById('ca').addEventListener('click',function(){all(false);});
bar.hidden=false;run();
})();"""


def _csp_hash(script: str) -> str:
    return "sha256-" + base64.b64encode(hashlib.sha256(script.encode("utf-8")).digest()).decode("ascii")


def _e(s: Optional[str]) -> str:
    return html.escape(s if s is not None else "", quote=True)


def _kclass(kind: str) -> str:
    return kind.replace("->", "-")


def to_html(res: DiffResult, max_lines: int = 0) -> str:
    res = sanitized(res)
    body: List[str] = []
    kinds: List[str] = []   # filter buttons, in order of appearance: (data-k value, label)
    counts: dict = {}
    ctx_n = [0]   # context lines carry data-k='ctx' but have no button; they still count in "All"

    def mark(k: str, label: str) -> str:
        if k not in counts:
            kinds.append((k, label))
            counts[k] = 0
        counts[k] += 1
        return k

    p = body
    p.append(f"<header><h1>{_e(kind_label(res.kind))} {_e(t('html.title_suffix'))}</h1>")
    p.append(f"<p class='files'>{_e(display_name(res.old_name))} \u2192 {_e(display_name(res.new_name))}</p></header>")
    p.append("<div class='cards'>")
    if res.kind == "xlsx":
        cards = [(t("html.card.cells_changed"), res.stats.get("cells_changed", 0)),
                 (t("html.card.formulas"), res.stats.get("formula", 0)),
                 (t("html.card.values"), res.stats.get("value", 0)),
                 (t("html.card.recalc"), res.stats.get("recalc", 0)),
                 (t("html.card.warnings"), len(res.warnings))]
    else:
        cards = [(t("html.card.lines_changed"), res.stats.get("lines_changed", 0)),
                 (t("html.card.lines_added"), res.stats.get("lines_added", 0)),
                 (t("html.card.lines_removed"), res.stats.get("lines_removed", 0)),
                 (t("html.card.warnings"), len(res.warnings))]
    for label, val in cards:
        p.append(f"<div class='card'><b>{val}</b><span>{_e(label)}</span></div>")
    p.append("</div>")
    if res.identical:
        p.append(f"<p>{_e(t('no_changes'))}</p>")
    if res.warnings:
        p.append(f"<div class='warn'><b>\u26a0 {_e(t('html.review'))}</b><ul>")
        for w in res.warnings:
            where = ", ".join(w.where[:20]) + (" " + t("more_where", n=len(w.where) - 20) if len(w.where) > 20 else "")
            p.append(f"<li>{_e(_wmsg(w))}{': <span class=mono>' + _e(where) + '</span>' if where else ''}</li>")
        p.append("</ul></div>")
    bar_at = len(p)   # toolbar goes here once the kinds are known
    budget = max_lines if max_lines > 0 else 10**9
    if res.kind == "xlsx":
        used = 0  # total across all sheets
        for sd in res.sheets:
            if not sd.changed:
                continue
            name = _e(sd.name) if sd.status != "renamed" else f"{_e(sd.old_name)} \u2192 {_e(sd.name)}"
            p.append(f"<section class='sec'><details open><summary>{name} <span class='badge {_e(sd.status)}'>{_e(status_label(sd.status))}</span></summary>")
            if sd.meta:
                # OZ-054: one count per [data-k] item, so buttons match what the filter shows
                p.append("<ul class='meta mono'>" + "".join(
                    f"<li data-k='{mark('meta', t('html.filter.meta'))}'>{_e(op)} {_e(meta_text(tx))}</li>"
                    for op, tx in sd.meta) + "</ul>")
            if sd.changes:
                p.append(f"<table><thead><tr><th>{_e(t('md.cell'))}</th><th>{_e(t('md.change'))}</th><th>{_e(t('md.before'))}</th><th>{_e(t('md.after'))}</th></tr></thead><tbody>")
                for n, ch in enumerate(sd.changes):
                    if used >= budget:
                        p.append(f"<tr><td colspan=4 class='note'>{_e(t('html.more_truncated', n=len(sd.changes) - n))}</td></tr>")
                        break
                    used += 1
                    k = mark(_kclass(ch.kind), change_label(ch.kind))
                    cnt = (f" <span class='badge'>{_e(t('html.cells', n=ch.count))}</span><br><small>{_e(t('html.first_values'))}</small>"
                           if ch.count > 1 else "")
                    p.append(f"<tr class='k-{k}' data-k='{k}'><td class='mono'>{_e(ch.ref)}{cnt}</td><td class='kind'>{_e(change_label(ch.kind))}</td>"
                             f"<td class='mono{' old' if ch.old is not None else ''}'>{_e(ch.old)}</td>"
                             f"<td class='mono{' new' if ch.new is not None else ''}'>{_e(ch.new)}</td></tr>")
                p.append("</tbody></table>")
            if sd.recalc:
                p.append(f"<p class='note'>{_e(t('recalc_note', x=_n(sd.recalc, 'formula_result')))}</p>")
            p.append("</details></section>")
        if res.names:
            p.append(f"<section class='sec'><details open><summary>{_e(t('workbook'))}</summary><table><tbody>")
            for k, a, b in res.names:
                p.append(f"<tr><td class='mono'>{_e(k)}</td><td class='mono old'>{_e(a)}</td><td class='mono new'>{_e(b)}</td></tr>")
            p.append("</tbody></table></details></section>")
    else:
        used = 0
        cut = False
        for h in res.hunks:
            if used >= budget:
                cut = True
                break  # no empty <section> after the limit
            p.append(f"<section class='sec'><details open><summary>{_e(h.section or t('document'))}</summary><div class='hunk'>")
            for idx, (op, text) in enumerate(h.lines):
                if used >= budget:
                    cut = True
                    break
                used += 1
                cls = {" ": "ctx", "+": "add", "-": "del"}[op]
                if op == " ":
                    ctx_n[0] += 1
                dk = ("ctx" if op == " " else mark("add", t("html.filter.added_lines")) if op == "+"
                      else mark("del", t("html.filter.removed_lines")))
                segs = h.words.get(idx)
                if segs:
                    body_t = "".join(
                        f"<ins>{_e(t)}</ins>" if s == "+" else f"<del>{_e(t)}</del>" if s == "-" else _e(t)
                        for s, t in segs
                    )
                else:
                    body_t = _e(text)
                p.append(f"<div class='{cls}' data-k='{dk}'>{_e(op)} {body_t}</div>")
            p.append("</div></details></section>")
        if cut:
            p.append(f"<p class='note'>{_e(t('truncated'))}</p>")
    if res.impacts:   # OZ-055
        multi = len({i.sheet for i in res.impacts}) > 1 or len(res.sheets) > 1
        shown = res.impacts[:200] if max_lines == 0 or max_lines > 200 else res.impacts[:max(max_lines, IMPACT_SOURCES)]
        p.append(f"<section class='sec'><details open><summary>{_e(t('impact.title'))}</summary><ul class='meta mono'>")
        for imp in shown:
            p.append(f"<li data-k='{mark('impact', t('html.filter.impact'))}'>{_e(impact_line(imp, multi))}</li>")
        p.append("</ul>")
        if len(res.impacts) > len(shown):
            p.append(f"<p class='note'>{_e(t('impact.more', n=len(res.impacts) - len(shown)))}</p>")
        p.append("</details></section>")
    if res.workbook_meta:   # OZ-051
        p.append(f"<section class='sec'><details open><summary>{_e(_wmeta_title(res))}</summary><ul class='meta mono'>"
                 + "".join(f"<li data-k='{mark('meta', t('html.filter.meta'))}'>{_e(op)} {_e(meta_text(tx))}</li>"
                           for op, tx in res.workbook_meta)
                 + "</ul></details></section>")
    p.append(f"<footer>{_e(t('html.generated', v=__version__))} \u00b7 {_e(summary_line(res))}</footer>")

    interactive = bool(kinds)
    if interactive:
        total = sum(counts.values()) + ctx_n[0]   # == number of [data-k] elements
        bar = ["<div id='bar' role='toolbar' hidden>",
               f"<button type='button' data-f='all' aria-pressed='true'>{_e(t('html.filter.all'))} ({total})</button>"]
        for k, label in kinds:
            bar.append(f"<button type='button' data-f='{_e(k)}' aria-pressed='false'>{_e(label)} ({counts[k]})</button>")
        bar.append(f"<input id='q' type='search' placeholder='{_e(t('html.search'))}' aria-label='{_e(t('html.search.label'))}'>")
        bar.append(f"<button type='button' id='xa'>{_e(t('html.expand'))}</button><button type='button' id='ca'>{_e(t('html.collapse'))}</button>")
        bar.append(f"<span id='cnt' aria-live='polite' data-t='{_e(t('html.count', n='{n}'))}'></span></div>")
        bar.append(f"<p id='none' class='note' hidden>{_e(t('html.nomatch'))}</p>")
        body[bar_at:bar_at] = bar
    csp = "default-src 'none'; style-src 'unsafe-inline'"
    if interactive:   # OZ-054: only this report's own inline script may run
        csp += f"; script-src '{_csp_hash(_JS)}'"
    head = [f"<!DOCTYPE html><html lang='{get_lang()}'><head><meta charset='utf-8'>",
            "<meta name='viewport' content='width=device-width,initial-scale=1'>",
            f"<meta http-equiv='Content-Security-Policy' content=\"{csp}\">",
            f"<title>docdiff \u2014 {_e(res.new_name)}</title><style>{_CSS}</style></head><body><main>"]
    tail = ["</main>"]
    if interactive:
        tail.append(f"<script id='docdiff-js'>{_JS}</script>")
    tail.append("</body></html>")
    return "\n".join(head + body + tail) + "\n"
