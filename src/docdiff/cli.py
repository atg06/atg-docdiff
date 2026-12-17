"""Command line interface.

    docdiff old.xlsx new.xlsx                 # semantic diff in the terminal
    docdiff diff a.docx b.docx --format html -o report.html
    docdiff show deck.pptx                    # file as reviewable text
    docdiff git install [--global]            # make `git diff` understand Office files
    docdiff ci --base origin/main             # report all changed Office files
    docdiff mcp                               # MCP server for AI agents
"""

from __future__ import annotations

import argparse
import hashlib
import os
import sys
import tempfile
import webbrowser
from typing import List, Optional

from . import __version__
from . import gitsetup
from .i18n import t, set_lang, error_text, ap  # OZ-046
from .diff import diff_documents
from .loader import kind_from_name, empty, load, read_bytes
from .ooxml import DocDiffError
from .textsafe import atomic_write
from .render import to_html, to_json, to_markdown, to_text, want_color

EXIT_SAME, EXIT_DIFF, EXIT_ERROR = 0, 1, 2
SUBCOMMANDS = {"diff", "show", "git", "ci", "check", "mcp", "help"}


def _enable_windows_ansi() -> bool:
    if os.name != "nt":
        return True
    try:
        import ctypes

        k = ctypes.windll.kernel32
        h = k.GetStdHandle(-11)
        mode = ctypes.c_uint32()
        if not k.GetConsoleMode(h, ctypes.byref(mode)):
            return False
        return bool(k.SetConsoleMode(h, mode.value | 0x0004))
    except Exception:
        return False


def _utf8_streams() -> None:
    for s in (sys.stdout, sys.stderr):
        try:
            s.reconfigure(encoding="utf-8", errors="replace")
        except (AttributeError, ValueError):
            pass


def _write(text: str, output: Optional[str]) -> None:
    if output and output != "-":
        if os.path.isdir(output):
            raise DocDiffError(f"{output}: is a directory; give a file name for -o")
        try:
            atomic_write(output, text.encode("utf-8"))
        except OSError as e:
            raise DocDiffError(f"cannot write {output}: {e.strerror or e}") from None
    else:
        sys.stdout.write(text)
        sys.stdout.flush()


def _load_side(path: str, other: str):
    """Load a file; '/dev/null' or 'nul' stands for 'no file' (git style)."""
    if path in ("/dev/null", "nul", "NUL"):
        return empty("(none)", kind_from_name(other) or "empty")
    return load(path)


def _nonneg(v: str) -> int:
    try:
        n = int(v)
    except ValueError:
        raise argparse.ArgumentTypeError(ap("invalid integer: {v}").format(v=repr(v))) from None
    if n < 0:
        raise argparse.ArgumentTypeError(ap("must be >= 0 (got {n})").format(n=n))
    return n


def cmd_diff(a: argparse.Namespace) -> int:
    old = _load_side(a.old, a.new)
    new = _load_side(a.new, a.old)
    if a.old_label:
        old.name = a.old_label
    if a.new_label:
        new.name = a.new_label
    res = diff_documents(old, new, context=a.context, formatting=a.formatting)  # OZ-048
    # default: 200 for text/md, unlimited for html; an explicit value always wins
    html_limit = 0 if a.max_lines is None else a.max_lines
    text_limit = 200 if a.max_lines is None else a.max_lines
    if a.open and a.format not in ("text", "html"):
        print(t("err.open"), file=sys.stderr)
        a.open = False
    if a.quiet:
        pass
    elif a.format == "json":
        _write(to_json(res), a.output)
    elif a.format == "md":
        _write(to_markdown(res, max_lines=text_limit), a.output)
    elif a.format == "html" or a.open:
        page = to_html(res, max_lines=html_limit)
        if a.open and not a.output:
            fd, path = tempfile.mkstemp(prefix="docdiff-", suffix=".html")
            with os.fdopen(fd, "wb") as fh:
                fh.write(page.encode("utf-8"))
            webbrowser.open("file://" + path.replace("\\", "/") if os.name != "nt" else path)
            print(t("err.report", path=path), file=sys.stderr)
        else:
            _write(page, a.output)
            if a.open and a.output:
                webbrowser.open(os.path.abspath(a.output))
    else:
        color = want_color(a.color) and (not a.output or a.output == "-") and _enable_windows_ansi()
        _write(to_text(res, color=color, max_lines=text_limit), a.output)
    if a.fail_on_warning:  # gate mode: only risky changes fail
        return EXIT_DIFF if res.warnings else EXIT_SAME
    return EXIT_SAME if res.identical else EXIT_DIFF


def cmd_check(a: argparse.Namespace) -> int:
    """Compare files with their committed version; fail only on warnings (pre-commit)."""
    from .loader import kind_from_name, load_bytes
    from .mcp import _git_blob

    rev = a.rev
    from .ci import is_lock_file

    failed = False
    missing = False
    color = want_color(a.color) and _enable_windows_ansi()
    for path in a.paths:
        if kind_from_name(path) is None or is_lock_file(path):  # K-015
            continue
        try:
            if not os.path.exists(path):
                try:
                    gone = _git_blob(path, rev) is None
                except DocDiffError:
                    gone = True
                if gone:  # neither on disk nor in git
                    print(t("err.missing", path=path, rev=rev), file=sys.stderr)
                    missing = True
                    continue
            blob = _git_blob(path, rev)
            kind = kind_from_name(path) or "empty"
            old = load_bytes(blob, f"{path} ({rev})") if blob is not None else empty(f"{path} (new)", kind)
            new = load(path) if os.path.exists(path) else empty(f"{path} (deleted)", kind)
            res = diff_documents(old, new, formatting=a.formatting)  # OZ-048
        except DocDiffError as e:
            print(t("err.file", path=path, e=error_text(str(e))), file=sys.stderr)
            failed = True
            continue
        if res.warnings:
            failed = True
            sys.stdout.write(to_text(res, color=color, max_lines=a.max_lines))
        elif a.verbose and not res.identical:
            sys.stdout.write(to_text(res, color=color, max_lines=a.max_lines))
    if missing:
        return EXIT_ERROR
    return EXIT_DIFF if failed else EXIT_SAME


def cmd_show(a: argparse.Namespace) -> int:
    if a.git:
        # Called by git as a textconv filter: never fail, or `git diff` aborts.
        try:
            text = load(a.path).text
        except Exception as e:  # noqa: BLE001
            try:
                data = read_bytes(a.path)
                digest = hashlib.sha256(data).hexdigest()
                text = f"[docdiff could not read this file: {e}]\nsize: {len(data)} bytes\nsha256: {digest}\n"
            except Exception:
                text = f"[docdiff could not read this file: {e}]\n"
        sys.stdout.buffer.write(text.encode("utf-8"))
        sys.stdout.flush()
        return EXIT_SAME
    doc = load(a.path)
    text = doc.text
    if getattr(doc, "kind", "") == "pptx":
        # OZ-024: readable numbering for humans; the textconv (--git) output stays number-free
        n = 0
        out = []
        for ln in text.split("\n"):
            if ln.startswith("## Slide"):
                n += 1
                ln = f"## Slide {n}" + ln[len("## Slide"):]
            out.append(ln)
        text = "\n".join(out)
    _write(text, a.output)
    return EXIT_SAME


def cmd_git(a: argparse.Namespace) -> int:
    scope = "global" if a.glob else "local"
    if a.action == "install":
        lines = gitsetup.install(scope, private=a.private, cache=a.cache)
        lines.append(t("git.done1"))
        lines.append(t("git.done2"))
    elif a.action == "uninstall":
        lines = gitsetup.uninstall(scope)
    else:
        lines = gitsetup.status()
    print("\n".join(lines))
    return EXIT_SAME


def cmd_ci(a: argparse.Namespace) -> int:
    from . import ci

    cwd = gitsetup.repo_root(a.repo)
    report, results, errors = ci.build_report(a.base, a.head, cwd, fmt=a.format,
                                              merge_base=not a.no_merge_base, max_lines=a.max_lines,
                                              formatting=a.formatting)
    _write(report, a.output)
    summary = os.environ.get("GITHUB_STEP_SUMMARY")
    if a.summary and summary and a.format == "md":
        with open(summary, "a", encoding="utf-8") as fh:
            fh.write(report)
    if a.comment:
        repo = os.environ.get("GITHUB_REPOSITORY")
        token = os.environ.get("GITHUB_TOKEN") or os.environ.get("GH_TOKEN")
        pr = a.pr or ci.pr_from_event()
        if not (repo and token and pr):
            print(t("err.comment_needs"), file=sys.stderr)
        else:
            try:
                # with nothing to report, only refresh a comment we posted earlier
                what = ci.post_comment(report, repo, pr, token, create=bool(results or errors))
                print(t("err.comment_done", what=t("comment." + what)), file=sys.stderr)
            except Exception as e:  # forks get a read-only token: report, don't fail
                print(t("err.comment_failed", e=e), file=sys.stderr)
    if a.output and a.output != "-":
        for e in errors:
            print(f"docdiff: {error_text(e)}", file=sys.stderr)
    if a.fail_on_warning and (errors or any(r.warnings for r in results)):
        return EXIT_DIFF
    return EXIT_SAME


def cmd_mcp(_a: argparse.Namespace) -> int:
    from .mcp import serve

    return serve()


def _lang_parent(default) -> argparse.ArgumentParser:  # OZ-046
    lp = argparse.ArgumentParser(add_help=False)
    lp.add_argument("--lang", choices=["auto", "en", "tr"], default=default,
                    help="language of the report and messages (default: auto = DOCDIFF_LANG, then system language)")
    return lp


def build_parser() -> argparse.ArgumentParser:
    sp = _lang_parent(argparse.SUPPRESS)  # same option after the subcommand
    p = argparse.ArgumentParser(
        parents=[_lang_parent("auto")],
        prog="docdiff",
        description="Readable, semantic diffs for Excel, Word and PowerPoint files.",
        epilog="Shortcut: `docdiff OLD NEW` is the same as `docdiff diff OLD NEW`.\n"
               "Exit codes: 0 = no changes, 1 = changes found, 2 = error.",
        formatter_class=argparse.RawDescriptionHelpFormatter,
    )
    p.add_argument("--version", action="version", version=f"atg-docdiff {__version__}")
    sub = p.add_subparsers(dest="command", metavar="COMMAND")

    d = sub.add_parser("diff", parents=[sp], help="compare two files")
    d.add_argument("old")
    d.add_argument("new")
    d.add_argument("-f", "--format", choices=["text", "md", "json", "html"], default="text")
    d.add_argument("-o", "--output", help="write to this file instead of stdout")
    d.add_argument("--color", choices=["auto", "always", "never"], default="auto")
    d.add_argument("--max-lines", type=_nonneg, default=None,
                   help="limit shown changes in total (0 = no limit; default 200, html: unlimited)")
    d.add_argument("--context", type=_nonneg, default=2, help="context lines for Word/PowerPoint diffs")
    d.add_argument("--open", action="store_true", help="open an HTML report in the browser")
    d.add_argument("--fail-on-warning", action="store_true",
                   help="gate mode: exit 1 only if a warning is raised (changes alone exit 0)")
    d.add_argument("--old-label", help=argparse.SUPPRESS)
    d.add_argument("--new-label", help=argparse.SUPPRESS)
    d.add_argument("--formatting", action="store_true",
                   help="also report formatting changes: number format, bold/italic, font colour, fill (off by default: noisy)")  # OZ-048
    d.add_argument("-q", "--quiet", action="store_true", help="print nothing; only set the exit code")
    d.set_defaults(func=cmd_diff)

    s = sub.add_parser("show", parents=[sp], aliases=["textconv"], help="print a file as reviewable text")
    s.add_argument("path", help="file path, or - for stdin")
    s.add_argument("-o", "--output")
    s.add_argument("--git", action="store_true", help=argparse.SUPPRESS)
    s.set_defaults(func=cmd_show)

    g = sub.add_parser("git", parents=[sp], help="set up git integration")
    g.add_argument("action", choices=["install", "uninstall", "status"])
    g.add_argument("--global", dest="glob", action="store_true", help="for all repositories of this user")
    g.add_argument("--private", action="store_true",
                   help="write attributes to .git/info/attributes instead of the shared .gitattributes")
    g.add_argument("--cache", action="store_true", help="let git cache converted text (faster `git log -p`)")
    g.set_defaults(func=cmd_git)

    c = sub.add_parser("ci", parents=[sp], help="report all Office files changed between two revisions")
    c.add_argument("--base", required=True, help="base revision, e.g. origin/main")
    c.add_argument("--head", help="head revision (default: working tree)")
    c.add_argument("--repo", default=None, help="repository path (default: current directory)")
    c.add_argument("-f", "--format", choices=["md", "text"], default="md")
    c.add_argument("-o", "--output")
    c.add_argument("--max-lines", type=_nonneg, default=60)
    c.add_argument("--no-merge-base", action="store_true", help="compare with BASE directly, not the merge base")
    c.add_argument("--summary", action="store_true", help="append the report to $GITHUB_STEP_SUMMARY")
    c.add_argument("--comment", action="store_true", help="create/update one pull-request comment")
    c.add_argument("--pr", type=int, help="pull request number (default: from the GitHub event)")
    c.add_argument("--formatting", action="store_true",
                   help="also report formatting changes: number format, bold/italic, font colour, fill (off by default: noisy)")  # OZ-048
    c.add_argument("--fail-on-warning", action="store_true")
    c.set_defaults(func=cmd_ci)

    k = sub.add_parser("check", parents=[sp], help="check files against their committed version; fail only on warnings")
    k.add_argument("paths", nargs="+")
    k.add_argument("--rev", default="HEAD", help="revision to compare with (default HEAD)")
    k.add_argument("--color", choices=["auto", "always", "never"], default="auto")
    k.add_argument("--max-lines", type=_nonneg, default=60)
    k.add_argument("-v", "--verbose", action="store_true", help="also print changes without warnings")
    k.add_argument("--formatting", action="store_true",
                   help="also report formatting changes: number format, bold/italic, font colour, fill (off by default: noisy)")  # OZ-048
    k.set_defaults(func=cmd_check)

    m = sub.add_parser("mcp", parents=[sp], help="run as an MCP server (stdio) for AI agents")
    m.set_defaults(func=cmd_mcp)
    return p


# options of `diff` (and the global --lang) that take a separate value
_VALUE_OPTS = {"--lang", "-f", "--format", "-o", "--output", "--color", "--max-lines", "--context",
               "--old-label", "--new-label"}


def _shortcut(argv: List[str]) -> List[str]:
    """OZ-046: `docdiff OLD NEW` (also `docdiff -q OLD NEW`, `--lang tr OLD NEW`) means `docdiff diff ...`.

    The first positional argument decides: if it is not a subcommand, `diff` goes to the very front,
    so diff options given before the files still reach the diff parser."""
    if any(a in ("-h", "--help", "--version") for a in argv):
        return argv
    i = 0
    while i < len(argv):
        a = argv[i]
        if a == "--":
            i += 1
            break
        if a.startswith("-") and a != "-":
            i += 1 if ("=" in a or a not in _VALUE_OPTS) else 2
            continue
        break
    if i < len(argv) and argv[i] not in SUBCOMMANDS and argv[i] != "textconv":
        # keep a leading global --lang in front (also valid after `diff`, but keep the old shape)
        return ["diff"] + argv
    return argv


def _localize(parser: argparse.ArgumentParser) -> None:
    """OZ-046: translate help texts of a parser and of all its subparsers (no-op in English)."""
    parser.description = ap(parser.description) if parser.description else parser.description
    parser.epilog = ap(parser.epilog) if parser.epilog else parser.epilog
    for act in parser._actions:
        if isinstance(act.help, str):
            act.help = ap(act.help)
        if isinstance(act, argparse._SubParsersAction):
            for ca in act._choices_actions:
                if isinstance(ca.help, str):
                    ca.help = ap(ca.help)
            for sp_ in set(act.choices.values()):
                _localize(sp_)


class _argparse_i18n:
    """OZ-046: while active, argparse's own gettext hook (`argparse._`) speaks the UI language.

    Only our parser runs inside the `with` block; the original function is always restored."""

    def __enter__(self):
        self._old = getattr(argparse, "_", None)
        if self._old is not None:
            argparse._ = lambda s: ap(self._old(s))
        return self

    def __exit__(self, *exc):
        if self._old is not None:
            argparse._ = self._old
        return False


def _prescan_lang(argv: List[str]) -> Optional[str]:
    for i, a in enumerate(argv):
        if a == "--":
            break
        if a == "--lang" and i + 1 < len(argv):
            return argv[i + 1]
        if a.startswith("--lang="):
            return a.split("=", 1)[1]
    return None


def main(argv: Optional[List[str]] = None) -> int:
    _utf8_streams()
    argv = list(sys.argv[1:] if argv is None else argv)
    argv = _shortcut(argv)
    if argv and argv[0] == "help":
        argv = ["--help"]
    set_lang(_prescan_lang(argv))  # parser texts need the language before parsing
    with _argparse_i18n():
        parser = build_parser()
        _localize(parser)
        args = parser.parse_args(argv)
        if not getattr(args, "func", None):
            parser.print_help()
            return EXIT_SAME
    set_lang(getattr(args, "lang", None))
    try:
        return args.func(args)
    except DocDiffError as e:
        print(t("err.prefix", e=error_text(str(e))), file=sys.stderr)
        return EXIT_ERROR
    except KeyboardInterrupt:
        return 130
    except BrokenPipeError:
        try:
            sys.stdout = open(os.devnull, "w")
        except OSError:
            pass
        return EXIT_SAME
    except Exception as e:  # noqa: BLE001
        if os.environ.get("DOCDIFF_DEBUG"):
            raise
        print(t("err.internal", name=type(e).__name__, e=e), file=sys.stderr)
        return EXIT_ERROR


if __name__ == "__main__":  # pragma: no cover
    sys.exit(main())
