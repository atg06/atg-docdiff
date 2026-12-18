"""Helpers for showing untrusted text safely and writing files atomically."""

from __future__ import annotations

import os
import re
import tempfile

# Control characters could drive the terminal (ESC/OSC sequences, CSI U+009B);
# bidi overrides and zero-width characters (U+200B) can make text *look* different from
# what it is ("Trojan Source"). A review tool must show them, never obey them.
_INVISIBLE = re.compile("[\x00-\x08\x0b-\x1f\x7f-\x9f\u200b\u200e\u200f\u202a-\u202e\u2060-\u2069\ufeff]")


# K-013: U+200C/U+200D (ZWNJ/ZWJ) are legitimate in Persian, Indic scripts and emoji
# sequences, so they are not flagged. U+200B, bidi marks and overrides stay visible.


def visible(s: str) -> str:
    """Make control/bidi characters visible as <U+XXXX>; keeps \\n and \\t."""
    return _INVISIBLE.sub(lambda m: f"<U+{ord(m.group()):04X}>", s)


def one_line(s: str) -> str:
    """visible() and newlines shown as \\n, so content can never fake extra lines."""
    return visible(s.replace("\r\n", "\\n").replace("\n", "\\n").replace("\r", "\\r"))


def _umask() -> int:
    try:
        cur = os.umask(0)
        os.umask(cur)
        return cur
    except Exception:  # pragma: no cover
        return 0o022


def atomic_write(path: str, data: bytes) -> None:
    """Write via temp file + rename; keeps the existing file's mode and symlinks."""
    target = os.path.realpath(path)  # write *through* a symlink, don't replace it
    if os.path.exists(target) and not os.path.isfile(target):  # /dev/null, NUL, pipes
        with open(path, "wb") as fh:
            fh.write(data)
        return
    d = os.path.dirname(target) or "."
    os.makedirs(d, exist_ok=True)
    try:
        mode = os.stat(target).st_mode & 0o7777
    except FileNotFoundError:
        mode = 0o666 & ~_umask()
    fd, tmp = tempfile.mkstemp(prefix=".docdiff-", dir=d)
    try:
        with os.fdopen(fd, "wb") as fh:
            fh.write(data)
        try:
            os.chmod(tmp, mode)
        except OSError:  # pragma: no cover - e.g. some network filesystems
            pass
        os.replace(tmp, target)
    except BaseException:
        try:
            os.unlink(tmp)
        except OSError:
            pass
        raise
