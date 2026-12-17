"""Wire docdiff into git: `git diff`, `git log -p`, `git show`, `git difftool`.

Everything here is idempotent: running install twice leaves exactly one
managed block in the attributes file and the same config values; uninstall
removes only what install added.
"""

from __future__ import annotations

import os
import subprocess
import sys
from typing import List, Optional, Tuple

from .i18n import t  # OZ-046
from .loader import ALL_EXTENSIONS
from .ooxml import DocDiffError
from .textsafe import atomic_write

DRIVER = "docdiff"
BEGIN = "# >>> atg-docdiff (managed block, edit with `docdiff git install/uninstall`) >>>"
END = "# <<< atg-docdiff <<<"


def _git(args: List[str], cwd: Optional[str] = None, check: bool = True) -> Tuple[int, str]:
    try:
        p = subprocess.run(["git"] + args, cwd=cwd, stdout=subprocess.PIPE, stderr=subprocess.PIPE)
    except FileNotFoundError:
        raise DocDiffError("git is not installed or not on PATH") from None
    out = p.stdout.decode("utf-8", "replace").strip()
    if check and p.returncode != 0:
        raise DocDiffError(f"git {' '.join(args)} failed: {p.stderr.decode('utf-8', 'replace').strip()}")
    return p.returncode, out


def python_command() -> str:
    exe = sys.executable.replace("\\", "/")
    # single quotes: no $ or backtick expansion by git's shell
    quoted = "'" + exe + "'" if "'" not in exe else '"' + exe.replace('"', '\\"') + '"'
    if getattr(sys, "frozen", False):  # OZ-058: a PyInstaller exe is docdiff itself; `-m docdiff` would be an unknown argument
        return quoted
    return f"{quoted} -m docdiff"


def textconv_command() -> str:
    # `--` so a file named "-o.xlsx" or "--help.xlsx" is never taken as an option
    return f"{python_command()} show --git --"


def difftool_command() -> str:
    return (f'{python_command()} diff --old-label="a/$MERGED" --new-label="b/$MERGED" '
            '-- "$LOCAL" "$REMOTE"')


def attribute_lines() -> List[str]:
    return [f"*{ext} diff={DRIVER}" for ext in ALL_EXTENSIONS] + [
        f"*{ext.upper()} diff={DRIVER}" for ext in ALL_EXTENSIONS
    ]


def repo_root(cwd: Optional[str] = None) -> str:
    code, out = _git(["rev-parse", "--show-toplevel"], cwd=cwd, check=False)
    if code != 0 or not out:
        raise DocDiffError("not inside a git repository (use --global to install for all repositories)")
    return out


def global_attributes_file() -> str:
    code, out = _git(["config", "--global", "--get", "core.attributesFile"], check=False)
    if code == 0 and out:
        return os.path.expanduser(out)
    base = os.environ.get("XDG_CONFIG_HOME") or os.path.join(os.path.expanduser("~"), ".config")
    return os.path.join(base, "git", "attributes")


def attributes_file(scope: str, cwd: Optional[str] = None, private: bool = False) -> str:
    if scope == "global":
        return global_attributes_file()
    root = repo_root(cwd)
    if private:
        _, gitdir = _git(["rev-parse", "--git-common-dir"], cwd=root)
        gitdir = gitdir if os.path.isabs(gitdir) else os.path.join(root, gitdir)
        return os.path.join(gitdir, "info", "attributes")
    return os.path.join(root, ".gitattributes")


def _read(path: str) -> Tuple[str, str]:
    try:
        with open(path, "rb") as fh:
            raw = fh.read()
    except FileNotFoundError:
        return "", "\n"
    text = raw.decode("utf-8", "replace")
    nl = "\r\n" if "\r\n" in text else "\n"
    return text.replace("\r\n", "\n"), nl


def _block_span(lines: List[str]) -> Optional[Tuple[int, int]]:
    try:
        i = next(k for k, ln in enumerate(lines) if ln.strip() == BEGIN)
    except StopIteration:
        return None
    try:
        j = next(k for k in range(i + 1, len(lines)) if lines[k].strip() == END)
    except StopIteration:
        raise DocDiffError("the docdiff block in the attributes file has no end marker; "
                           f"fix it by hand (it starts with: {BEGIN})") from None
    return i, j


def _strip_block(text: str) -> str:
    lines = text.split("\n")
    span = _block_span(lines)
    if span is None:
        return text
    i, j = span
    del lines[i: j + 1]
    if i > 0 and i - 1 < len(lines) and lines[i - 1] == "" and (i >= len(lines) or lines[i] == ""):
        del lines[i - 1]  # the blank separator we added
    return "\n".join(lines)


def _write_text(path: str, text: str, nl: str) -> None:
    atomic_write(path, text.replace("\n", nl).encode("utf-8"))


def write_block(path: str) -> bool:
    """Insert/refresh the managed block. Returns True if the file changed."""
    text, nl = _read(path)
    base = _strip_block(text).rstrip("\n")
    block = "\n".join([BEGIN] + attribute_lines() + [END]) + "\n"
    new = (base + "\n\n" + block) if base.strip() else block
    if new == text:
        return False
    _write_text(path, new, nl)
    return True


def remove_block(path: str) -> bool:
    text, nl = _read(path)
    if BEGIN not in text:
        return False
    new = _strip_block(text)
    if not new.strip():
        os.remove(path)  # the file only ever held our block
    else:
        _write_text(path, new, nl)
    return True


def _config(scope: str, cwd: Optional[str]) -> List[str]:
    return ["config", "--global"] if scope == "global" else ["config", "--local"]


def _check_target(path: str, scope: str) -> None:
    if scope != "global" and os.path.islink(path):
        # git itself ignores a symlinked .gitattributes, and writing through it
        # could touch a file outside the repository
        raise DocDiffError(f"{path} is a symbolic link; refusing to write through it")
    text, _ = _read(path)
    _block_span(text.split("\n"))  # damaged block -> error before anything changes


def install(scope: str = "local", cwd: Optional[str] = None, private: bool = False, cache: bool = False) -> List[str]:
    root = None if scope == "global" else repo_root(cwd)
    _check_target(attributes_file(scope, cwd=root, private=private), scope)
    report = []
    cfg = _config(scope, root)
    settings = [
        (f"diff.{DRIVER}.textconv", textconv_command()),
        (f"diff.{DRIVER}.xfuncname", "^## .*$"),
        (f"difftool.{DRIVER}.cmd", difftool_command()),
    ]
    for key, value in settings:
        _git(cfg + [key, value], cwd=root)
        report.append(t("git.set", name=key))
    if cache:
        _git(cfg + [f"diff.{DRIVER}.cachetextconv", "true"], cwd=root)
        report.append(t("git.set", name=f"diff.{DRIVER}.cachetextconv"))
    else:
        _git(cfg + ["--unset", f"diff.{DRIVER}.cachetextconv"], cwd=root, check=False)
    path = attributes_file(scope, cwd=root, private=private)
    changed = write_block(path)
    report.append(t("git.updated" if changed else "git.uptodate", path=path))
    return report


def uninstall(scope: str = "local", cwd: Optional[str] = None) -> List[str]:
    root = None if scope == "global" else repo_root(cwd)
    report = []
    cfg = _config(scope, root)
    for section in (f"diff.{DRIVER}", f"difftool.{DRIVER}"):
        code, _ = _git(cfg + ["--remove-section", section], cwd=root, check=False)
        if code == 0:
            report.append(t("git.removed", section=section.replace(".", " ", 1)))
    paths = [attributes_file(scope, cwd=root)]
    if scope != "global":
        paths.append(attributes_file(scope, cwd=root, private=True))
    for path in paths:
        if scope != "global" and os.path.islink(path):
            report.append(t("git.skipped_link", path=path))
            continue
        if remove_block(path):
            report.append(t("git.cleaned", path=path))
    if not report:
        report.append(t("git.nothing"))
    return report


def status(cwd: Optional[str] = None) -> List[str]:
    lines = []
    code, val = _git(["config", "--get", f"diff.{DRIVER}.textconv"], cwd=cwd, check=False)
    lines.append(t("git.textconv", v=val if code == 0 else t("git.not_configured")))
    if code == 0 and val != textconv_command():
        lines.append(t("git.note_python"))
    for scope, private in (("local", False), ("local", True), ("global", False)):
        try:
            path = attributes_file(scope, cwd=cwd, private=private)
        except DocDiffError:
            continue
        text, _ = _read(path)
        label = t("git.scope." + ("private" if private else scope))
        state = t("git.block_present") if BEGIN in text else t("git.block_absent")
        if os.path.islink(path):  # K-012: the symlink is followed on purpose; just show it
            state += t("git.symlink", target=os.path.realpath(path))
        lines.append(t("git.attributes", label=label, path=path, state=state))
    return lines
