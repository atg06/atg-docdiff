"""Render docdiff's colored terminal output as an SVG 'screenshot' for the README.

    FORCE_COLOR=1 docdiff examples/budget_v1.xlsx examples/budget_v2.xlsx | python scripts/ansi2svg.py > docs/demo.svg
"""

import html
import re
import sys

FG = {"31": "#ff6b6b", "32": "#69db7c", "33": "#ffd43b", "35": "#da77f2", "36": "#66d9e8", "37": "#ffffff", "30": "#141413"}
BG = {"41": "#c92a2a", "42": "#2f9e44"}
DEFAULT = "#e9ecef"
CW, LH, PAD, TOP = 8.7, 20, 20, 44


def parse(line):
    state = {"fg": None, "bg": None, "bold": False, "dim": False}
    out = []
    pos = 0
    for m in re.finditer(r"\x1b\[([\d;]*)m", line):
        if m.start() > pos:
            out.append((line[pos:m.start()], dict(state)))
        for code in (m.group(1) or "0").split(";"):
            if code in ("0", ""):
                state = {"fg": None, "bg": None, "bold": False, "dim": False}
            elif code == "1":
                state["bold"] = True
            elif code == "2":
                state["dim"] = True
            elif code in FG:
                state["fg"] = FG[code]
            elif code in BG:
                state["bg"] = BG[code]
        pos = m.end()
    if pos < len(line):
        out.append((line[pos:], dict(state)))
    return out


def width(s):
    return sum(2 if ord(c) > 0x2E80 else 1 for c in s)


def main():
    lines = sys.stdin.read().rstrip("\n").split("\n")
    cols = max(width(re.sub(r"\x1b\[[\d;]*m", "", ln)) for ln in lines)
    W = int(cols * CW + PAD * 2)
    H = TOP + len(lines) * LH + PAD
    p = [f'<svg xmlns="http://www.w3.org/2000/svg" width="{W}" height="{H}" viewBox="0 0 {W} {H}">',
         f'<rect width="{W}" height="{H}" rx="10" fill="#1e1e1e"/>',
         '<circle cx="20" cy="18" r="6" fill="#ff5f57"/><circle cx="40" cy="18" r="6" fill="#febc2e"/><circle cx="60" cy="18" r="6" fill="#28c840"/>',
         f'<text x="{W / 2}" y="22" fill="#8a8a8a" font-family="ui-monospace,SFMono-Regular,Menlo,Consolas,monospace" font-size="12" text-anchor="middle">docdiff budget_v1.xlsx budget_v2.xlsx</text>',
         '<g font-family="ui-monospace,SFMono-Regular,Menlo,Consolas,\'DejaVu Sans Mono\',monospace" font-size="14" xml:space="preserve">']
    for i, ln in enumerate(lines):
        y = TOP + i * LH + 14
        spans = []
        for text, st in parse(ln):
            fill = st["fg"] or DEFAULT
            if st["bg"]:  # highlighted words: show as bold colored text
                fill = "#ffffff"
            attrs = f'fill="{fill}"'
            if st["bold"] or st["bg"]:
                attrs += ' font-weight="bold"'
            if st["dim"]:
                attrs += ' fill-opacity="0.6"'
            spans.append(f"<tspan {attrs}>{html.escape(text)}</tspan>")
        # one <text> per line: the font's own advance widths keep columns aligned
        p.append(f'<text x="{PAD}" y="{y}">{"".join(spans)}</text>')
    p.append("</g></svg>")
    sys.stdout.write("\n".join(p) + "\n")


if __name__ == "__main__":
    main()
