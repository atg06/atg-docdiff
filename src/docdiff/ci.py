"""Report every changed Office file between two git revisions.

Used by the GitHub Action (and handy locally):

    docdiff ci --base origin/main            # Markdown report to stdout
    docdiff ci --base main --format text     # same, for the terminal

With --comment it creates or updates ONE pull-request comment (found by a
hidden marker), so pushes do not spam the thread.
"""

from __future__ import annotations

import json
import os
import subprocess
import re
import urllib.error
import urllib.parse
import urllib.request
from dataclasses import dataclass
from typing import List, Optional, Tuple

from . import __version__
from .diff import DiffResult, diff_documents
from .loader import MAX_FILE_BYTES, empty, kind_from_name, load_bytes, read_bytes
from .ooxml import DocDiffError
from .render import md_escape, to_markdown, to_text
from .i18n import t, error_text  # OZ-046

MARKER = "<!-- atg-docdiff-report -->"
COMMENT_LIMIT = 60_000  # GitHub's hard limit is 65,536 characters


@dataclass
class FileChange:
    status: str            # A M D R C T
    old_path: Optional[str]
    new_path: Optional[str]

    @property
    def display(self) -> str:
        if self.status.startswith("R") and self.old_path != self.new_path:
            return f"{self.old_path} \u2192 {self.new_path}"
        return self.new_path or self.old_path or "?"


def is_lock_file(path: Optional[str]) -> bool:
    """K-015: Office owner/lock files (~$name.xlsx) are not documents."""
    return bool(path) and os.path.basename(path.replace("\\", "/")).startswith("~$")


def _git(args: List[str], cwd: str, check: bool = True) -> subprocess.CompletedProcess:
    try:
        p = subprocess.run(["git"] + args, cwd=cwd, stdout=subprocess.PIPE, stderr=subprocess.PIPE)
    except FileNotFoundError:
        raise DocDiffError("git is not installed or not on PATH") from None
    if check and p.returncode != 0:
        raise DocDiffError(f"git {' '.join(args)} failed: {p.stderr.decode('utf-8', 'replace').strip()}")
    return p


def _rev_exists(rev: str, cwd: str) -> bool:
    return _git(["cat-file", "-e", f"{rev}^{{commit}}"], cwd, check=False).returncode == 0


def ensure_rev(rev: str, cwd: str) -> None:
    if rev.startswith("-"):
        raise DocDiffError(f"invalid revision: {rev!r}")
    if _rev_exists(rev, cwd):
        return
    # shallow CI checkouts: try to fetch the missing commit once
    _git(["fetch", "--no-tags", "--quiet", "--depth=100", "origin", rev], cwd, check=False)
    if not _rev_exists(rev, cwd):
        raise DocDiffError(
            f"revision {rev!r} not found; in GitHub Actions use actions/checkout with fetch-depth: 0"
        )


def changed_files(base: str, head: Optional[str], cwd: str) -> List[FileChange]:
    args = ["diff", "--name-status", "-z", "-M", "--no-ext-diff", base]
    if head:
        args.append(head)
    args.append("--")
    raw = _git(args, cwd).stdout.decode("utf-8", "surrogateescape")
    parts = raw.split("\0")
    out: List[FileChange] = []
    i = 0
    while i < len(parts) and parts[i]:
        st = parts[i]
        if st[0] in "RC":
            old, new = parts[i + 1], parts[i + 2]
            i += 3
        else:
            old = new = parts[i + 1]
            i += 2
        if kind_from_name(new) is None and kind_from_name(old) is None:
            continue
        if is_lock_file(new) or is_lock_file(old):
            continue
        if st[0] == "A":
            out.append(FileChange("A", None, new))
        elif st[0] == "D":
            out.append(FileChange("D", old, None))
        else:
            out.append(FileChange(st[0], old, new))
    if not head:  # working tree: include new files that were never `git add`ed
        raw = _git(["ls-files", "--others", "--exclude-standard", "-z"], cwd).stdout.decode("utf-8", "surrogateescape")
        for path in raw.split("\0"):
            if path and kind_from_name(path) is not None and not is_lock_file(path):
                out.append(FileChange("A", None, path))
    return out


def read_blob(rev: Optional[str], path: str, cwd: str) -> bytes:
    if rev is None:  # working tree (size-capped, regular files only)
        return read_bytes(os.path.join(cwd, path))
    spec = f"{rev}:{path}"
    size = _git(["cat-file", "-s", spec], cwd).stdout.strip()
    if int(size or 0) > MAX_FILE_BYTES:
        raise DocDiffError(f"{path}: larger than 512 MiB; skipped")
    # OZ-044: --filters runs the smudge/LFS filter, so we get the real content
    # instead of a Git LFS pointer file.
    return _git(["cat-file", "--filters", spec], cwd).stdout


def build_report(base: str, head: Optional[str], cwd: str, fmt: str = "md",
                 merge_base: bool = True, max_lines: int = 60,
                 formatting: bool = False) -> Tuple[str, List[DiffResult], List[str]]:
    ensure_rev(base, cwd)
    if head:
        ensure_rev(head, cwd)
    old_rev = base
    if merge_base:  # without --head the other side is HEAD (working tree mode)
        p = _git(["merge-base", base, head or "HEAD"], cwd, check=False)
        if p.returncode == 0 and p.stdout.strip():
            old_rev = p.stdout.decode().strip()
    files = changed_files(old_rev, head, cwd)
    results: List[DiffResult] = []
    errors: List[str] = []
    chunks: List[str] = []
    for fc in files:
        try:
            kind = kind_from_name(fc.new_path or fc.old_path or "") or "empty"
            a = load_bytes(read_blob(old_rev, fc.old_path, cwd), fc.old_path) if fc.old_path else empty("(none)", kind)
            b = load_bytes(read_blob(head, fc.new_path, cwd), fc.new_path) if fc.new_path else empty("(deleted)", kind)
            res = diff_documents(a, b, formatting=formatting)  # OZ-048
            res.old_name = fc.old_path or "(new file)"  # shown translated by render (OZ-046)
            res.new_name = fc.new_path or "(deleted)"
            results.append(res)
            if fmt == "md":
                label = {"A": t("ci.new_file"), "D": t("ci.deleted")}.get(fc.status, "")
                chunks.append(to_markdown(res, max_lines=max_lines, title=fc.display + label))
            else:
                chunks.append(to_text(res, color=False, max_lines=max_lines))
        except DocDiffError as e:
            msg = error_text(str(e).replace(os.path.join(cwd, ""), ""))  # repo-relative, never absolute
            errors.append(msg if msg.startswith((fc.new_path or "\0", fc.old_path or "\0")) else f"{fc.display}: {msg}")
        except Exception as e:  # one broken file must never kill the whole report
            errors.append(f"{fc.display}: cannot read ({type(e).__name__}: {e})")
    if fmt == "md":
        warn_count = sum(len(r.warnings) for r in results)
        head_line = f"## \U0001F4CE {t('ci.title')} \u2014 {t('ci.files', n=len(files))}"
        if warn_count:
            head_line += f" \u00b7 \u26a0\ufe0f {t('ci.warnings', n=warn_count)}"
        parts = [MARKER, head_line, ""]
        if errors:
            parts.append("> [!CAUTION]")
            parts.append("> " + t("ci.caution"))
            for e in errors:
                parts.append(f"> - {md_escape(e)}")
            parts.append("")
        if not files:
            parts.append("\u2705 _" + t("ci.none") + "_")
        for ch in chunks:
            parts.append(ch)
            parts.append("---")
        parts.append("<sub>" + t("ci.generated", v=__version__) + "</sub>")
        report = "\n".join(parts) + "\n"
        if len(report) > COMMENT_LIMIT:
            cut = report[: COMMENT_LIMIT - 300]
            # never cut inside a code fence (fences may be longer than ```)
            open_fence = None
            for line in cut.split("\n"):
                m = re.match(r"(`{3,})", line)
                if not m:
                    continue
                if open_fence is None:
                    open_fence = m.group(1)
                elif line.strip() == open_fence:
                    open_fence = None
            if open_fence:
                cut += "\n" + open_fence
            report = cut + "\n\n_" + t("ci.report_truncated") + "_\n"
    else:
        report = "\n".join([t("ci.error", e=e) + "\n" for e in errors] + chunks) or t("ci.no_files") + "\n"
    return report, results, errors


# --------------------------------------------------------------------------
# GitHub pull-request comment (create once, then update in place)
# --------------------------------------------------------------------------
def _api(method: str, url: str, token: str, body: Optional[dict] = None):
    data = json.dumps(body).encode() if body is not None else None
    req = urllib.request.Request(url, data=data, method=method)
    req.add_header("Authorization", f"Bearer {token}")
    req.add_header("Accept", "application/vnd.github+json")
    req.add_header("X-GitHub-Api-Version", "2022-11-28")
    req.add_header("User-Agent", f"atg-docdiff/{__version__}")
    if data is not None:
        req.add_header("Content-Type", "application/json")
    with urllib.request.urlopen(req, timeout=30) as r:  # noqa: S310 (https API URL)
        raw = r.read()
        return json.loads(raw) if raw else None


def post_comment(report: str, repo: str, pr: int, token: str, api: Optional[str] = None, create: bool = True) -> str:
    api = (api or os.environ.get("GITHUB_API_URL") or "https://api.github.com").rstrip("/")
    u = urllib.parse.urlsplit(api)
    if not (u.scheme == "https" or (u.scheme == "http" and u.hostname in ("127.0.0.1", "localhost"))):
        raise DocDiffError("GitHub API URL must use https")
    base = f"{api}/repos/{repo}/issues/{int(pr)}/comments"
    me = None
    try:  # works for personal tokens; the Actions token is a bot and gets 403
        me = (_api("GET", f"{api}/user", token) or {}).get("login")
    except (urllib.error.URLError, ValueError, OSError):
        me = None
    existing = None
    page = 1
    while page <= 20:
        items = _api("GET", f"{base}?per_page=100&page={page}", token) or []
        for c in items:
            # only our own bot's comments count: a PR author pasting the marker
            # into their own comment must not get it overwritten
            user = (c.get("user") or {})
            if (c.get("body") or "").startswith(MARKER) and (user.get("login") == "github-actions[bot]" or (me and user.get("login") == me)):
                existing = c
        if len(items) < 100:
            break
        page += 1
    if existing:
        _api("PATCH", f"{api}/repos/{repo}/issues/comments/{int(existing['id'])}", token, {"body": report})
        return "updated"
    if not create:
        return "not needed"
    _api("POST", base, token, {"body": report})
    return "created"


def pr_from_event() -> Optional[int]:
    path = os.environ.get("GITHUB_EVENT_PATH")
    if not path or not os.path.exists(path):
        return None
    try:
        with open(path, encoding="utf-8") as fh:
            ev = json.load(fh)
    except (OSError, ValueError):
        return None
    pr = ev.get("pull_request") or {}
    n = pr.get("number") or ev.get("number")
    return int(n) if n else None
