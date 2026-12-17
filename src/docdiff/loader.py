"""Open any supported file and give back one uniform Document."""

from __future__ import annotations

import os
import stat
import sys
from dataclasses import dataclass, field
from typing import List, Optional, Tuple, Union

from . import docx as _docx
from . import pptx as _pptx
from . import xlsx as _xlsx
from .ooxml import DocDiffError, Package, detect_kind
from .textsafe import visible

MAX_FILE_BYTES = 512 * 1024 * 1024

EXTENSIONS = {
    "xlsx": (".xlsx", ".xlsm", ".xltx", ".xltm"),
    "docx": (".docx", ".docm", ".dotx", ".dotm"),
    "pptx": (".pptx", ".pptm", ".potx", ".potm", ".ppsx", ".ppsm"),
}
ALL_EXTENSIONS = tuple(e for v in EXTENSIONS.values() for e in v)


@dataclass
class Document:
    name: str
    kind: str                                  # xlsx | docx | pptx | empty
    workbook: Optional[_xlsx.Workbook] = None
    sections: List[Tuple[str, List[str]]] = field(default_factory=list)
    tracked_changes: bool = False
    pkg: Optional[Package] = field(default=None, repr=False, compare=False)   # OZ-051: macro detection
    _text: Optional[str] = None

    @property
    def text(self) -> str:
        if self._text is None:
            if self.kind == "xlsx" and self.workbook is not None:
                self._text = _xlsx.dump(self.workbook)
            elif self.kind == "docx":
                self._text = visible(_docx.dump(self.sections))
            elif self.kind == "pptx":
                self._text = visible(_pptx.dump(self.sections))
            else:
                self._text = ""
        return self._text


def kind_from_name(name: str) -> Optional[str]:
    low = name.lower()
    for k, exts in EXTENSIONS.items():
        if low.endswith(exts):
            return k
    return None


def empty(name: str, kind: str) -> Document:
    """A stand-in for a file that does not exist on one side of a diff."""
    if kind == "xlsx":
        return Document(name=name, kind="xlsx", workbook=_xlsx.Workbook())
    return Document(name=name, kind=kind if kind in ("docx", "pptx") else "empty")


def read_bytes(path: str) -> bytes:
    if path == "-":
        data = sys.stdin.buffer.read(MAX_FILE_BYTES + 1)
    else:
        try:
            st = os.stat(path)
        except OSError as e:
            raise DocDiffError(f"{path}: {e.strerror or e}") from None
        if not stat.S_ISREG(st.st_mode):
            raise DocDiffError(f"{path}: not a regular file; refused")
        size = st.st_size
        if size > MAX_FILE_BYTES:
            raise DocDiffError(f"{path}: file is larger than 512 MiB; refused")
        try:
            with open(path, "rb") as fh:
                data = fh.read(MAX_FILE_BYTES + 1)
        except OSError as e:
            raise DocDiffError(f"{path}: {e.strerror or e}") from None
    if len(data) > MAX_FILE_BYTES:
        raise DocDiffError(f"{path}: input is larger than 512 MiB; refused")
    return data


def load_bytes(data: bytes, name: str) -> Document:
    if not data:
        k = kind_from_name(name)
        return empty(name, k or "empty")
    pkg = Package(data, name)
    kind, main = detect_kind(pkg)
    if kind == "xlsx":
        return Document(name=name, kind=kind, workbook=_xlsx.load(pkg, main))
    if kind == "docx":
        sections, tracked = _docx.load(pkg, main)
        return Document(name=name, kind=kind, sections=sections, tracked_changes=tracked, pkg=pkg)
    return Document(name=name, kind=kind, sections=_pptx.load(pkg, main), pkg=pkg)


def load(path: Union[str, os.PathLike], name: Optional[str] = None) -> Document:
    p = os.fspath(path)
    return load_bytes(read_bytes(p), name or ("<stdin>" if p == "-" else p))
