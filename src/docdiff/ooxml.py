"""Safe reading of Office Open XML packages (.xlsx/.docx/.pptx and friends).

Everything here is defensive: Office files arrive from e-mail, the web and
AI agents, so we treat them as untrusted input.

* Zip bombs: member count, per-member size, total size and compression ratio
  are all capped, and sizes are enforced while reading (declared sizes can lie).
* XML attacks: DTDs/entities are refused outright (OOXML never uses them), so
  "billion laughs" and external-entity tricks cannot run.
* Nothing is ever written to disk and no macro or embedded object is executed.
"""

from __future__ import annotations

import io
import posixpath
import re
import zipfile
import zlib
from xml.parsers import expat
import xml.etree.ElementTree as ET
from typing import Dict, List, Optional, Tuple

MAX_MEMBERS = 20_000
MAX_MEMBER_BYTES = 256 * 1024 * 1024
MAX_TOTAL_BYTES = 1024 * 1024 * 1024
MAX_RATIO = 500            # uncompressed / compressed (deflate tops out near 1032)
RATIO_FLOOR = 8 * 1024 * 1024  # ratio rule only applies above this size

OLE_MAGIC = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"

REL_OFFICE_DOCUMENT = "officeDocument"


class DocDiffError(Exception):
    """A user-facing error: the message is shown as-is."""


def local(tag: str) -> str:
    """Strip an XML namespace: '{ns}name' -> 'name'."""
    return tag.rsplit("}", 1)[-1] if tag and tag[0] == "{" else tag


def strip_ns(root: ET.Element) -> ET.Element:
    """Remove namespaces from all tags and attribute names, in place.

    OOXML has 'transitional' and 'strict' namespace sets; matching on local
    names lets one parser handle both. Relationship attributes (r:id, r:embed)
    become 'r:id' etc. so they never collide with plain 'id' attributes.
    """
    tags: Dict[str, str] = {}
    keys: Dict[str, str] = {}
    for el in root.iter():
        t = el.tag
        if t.__class__ is str and t[:1] == "{":
            lt = tags.get(t)
            if lt is None:
                lt = tags[t] = local(t)
            el.tag = lt
        attrib = el.attrib
        if attrib:
            for k in attrib:
                if k[:1] == "{":
                    break
            else:
                continue
            new = {}
            for k, v in attrib.items():
                lk = keys.get(k)
                if lk is None:
                    lk = local(k)
                    if k[:1] == "{" and k[1:].split("}", 1)[0].endswith("/relationships"):
                        lk = "r:" + lk
                    keys[k] = lk
                new.setdefault(lk, v)
            attrib.clear()
            attrib.update(new)
    return root


_DTD_RE = re.compile(rb"<!\s*(DOCTYPE|ENTITY)", re.IGNORECASE)
MAX_TREE_BYTES = 64 * 1024 * 1024      # parts parsed into a full tree
MAX_TREE_ELEMENTS = 2_000_000          # bounds memory regardless of byte size


class _Refused(Exception):
    pass


def _refuse(*_args):
    raise _Refused()


def _expat_gate(data: bytes, part: str) -> None:
    """Run the *same* expat library over the bytes with only DTD hooks set.

    Whatever encoding trick is used, if the real parser would see a DOCTYPE
    or an entity declaration, this pass sees it first and refuses. Only C
    code runs for normal content, so it is cheap.
    """
    p = expat.ParserCreate()
    p.StartDoctypeDeclHandler = _refuse
    p.EntityDeclHandler = _refuse
    p.UnparsedEntityDeclHandler = _refuse
    p.ExternalEntityRefHandler = _refuse
    try:
        p.Parse(data, True)
    except _Refused:
        raise DocDiffError(
            f"part {part}: contains a DTD/entity declaration; refused for safety "
            "(real Office files never contain one)"
        ) from None
    except expat.ExpatError:
        pass  # malformed XML is reported by the real parse


def check_xml(data: bytes, part: str = "?") -> None:
    """Cheap pre-check; _expat_gate() is the real guarantee."""
    probe = data
    head = data[:4]
    try:
        if head[:2] in (b"\xff\xfe", b"\xfe\xff"):
            probe = data.decode("utf-16")
        elif head[:2] == b"<\x00":
            probe = data.decode("utf-16-le", "replace")
        elif head[:2] == b"\x00<":
            probe = data.decode("utf-16-be", "replace")
        if isinstance(probe, str):
            probe = probe.encode("utf-8", "replace")
    except UnicodeDecodeError as e:  # pragma: no cover - corrupt file
        raise DocDiffError(f"part {part}: bad UTF-16 XML ({e})") from None
    if _DTD_RE.search(probe):
        raise DocDiffError(
            f"part {part}: contains a DTD/entity declaration; refused for safety "
            "(real Office files never contain one)"
        )


def iterparse_safe(data: bytes, part: str, events=("start", "end")):
    """iterparse after both DTD gates. Callers wrap iteration in xml_errors()."""
    check_xml(data, part)
    _expat_gate(data, part)
    return ET.iterparse(io.BytesIO(data), events=events)


class xml_errors:
    """Context manager: turn parser failures into DocDiffError."""

    def __init__(self, part: str):
        self.part = part

    def __enter__(self):
        return self

    def __exit__(self, et, ev, tb):
        if et is None:
            return False
        if issubclass(et, ET.ParseError):
            raise DocDiffError(f"part {self.part}: malformed XML ({ev})") from None
        if issubclass(et, RecursionError):
            raise DocDiffError(f"part {self.part}: XML nested too deeply; refused") from None
        return False


def _count_elements(data: bytes, part: str) -> None:
    """Exact element count with expat (no tree); raises when over the limit."""
    n = 0

    def start(_name, _attrs):
        nonlocal n
        n += 1
        if n > MAX_TREE_ELEMENTS:
            raise _Refused()

    p = expat.ParserCreate()
    p.StartElementHandler = start
    p.buffer_text = True
    try:
        p.Parse(data, True)
    except _Refused:
        raise DocDiffError(f"part {part} has more than {MAX_TREE_ELEMENTS:,} XML elements; refused for safety") from None
    except expat.ExpatError:
        pass  # malformed: the real parse below reports it properly


def parse_xml(data: bytes, part: str = "?") -> ET.Element:
    if len(data) > MAX_TREE_BYTES:
        raise DocDiffError(f"part {part} is too large to load ({len(data) >> 20} MiB); refused for safety")
    # cheap upper bound of start tags first; only a suspicious count pays for an exact
    # expat count, so an oversized part is refused before a giant tree is built
    est = data.count(b"<") - data.count(b"</") - data.count(b"<?") - data.count(b"<!")
    if est > MAX_TREE_ELEMENTS:
        with xml_errors(part):
            check_xml(data, part)
            _expat_gate(data, part)  # DTD/entities refused before any counting parse
        _count_elements(data, part)
    root = None
    n = 0
    with xml_errors(part):
        for ev, el in iterparse_safe(data, part, events=("start",)):
            if root is None:
                root = el
            n += 1
            if n > MAX_TREE_ELEMENTS:
                raise DocDiffError(f"part {part} has more than {MAX_TREE_ELEMENTS:,} XML elements; refused for safety")
    if root is None:
        raise DocDiffError(f"part {part}: empty XML")
    return strip_ns(root)


class Package:
    """A read-only, size-limited view of an OPC (zip) package."""

    def __init__(self, data: bytes, name: str = "<file>"):
        self.name = name
        if data[:8] == OLE_MAGIC:
            raise DocDiffError(
                f"{name}: this is a legacy (.xls/.doc/.ppt) or password-protected "
                "Office file; only unencrypted OOXML (.xlsx/.docx/.pptx...) is supported"
            )
        if data[:4] != b"PK\x03\x04" and data[:4] != b"PK\x05\x06":
            raise DocDiffError(f"{name}: not an Office Open XML file (not a zip package)")
        try:
            self._zip = zipfile.ZipFile(io.BytesIO(data))
        except zipfile.BadZipFile as e:
            raise DocDiffError(f"{name}: corrupt zip package ({e})") from None
        infos = self._zip.infolist()
        if len(infos) > MAX_MEMBERS:
            raise DocDiffError(f"{name}: too many parts ({len(infos)}); refused for safety")
        self._infos: Dict[str, zipfile.ZipInfo] = {}
        for info in infos:
            if info.flag_bits & 0x1:
                raise DocDiffError(f"{name}: zip entries are encrypted; not supported")
            # OPC part names are case-insensitive; duplicates could make us show
            # different content than Office does, so refuse them
            key = info.filename.lstrip("/").lower()
            if key in self._infos:
                raise DocDiffError(f"{name}: duplicate part name {info.filename!r}; refused for safety")
            self._infos[key] = info
        self._read_total = 0
        self._xml_cache: Dict[str, ET.Element] = {}

    # -- raw access ---------------------------------------------------------
    def has(self, part: str) -> bool:
        return part.lstrip("/").lower() in self._infos

    def read(self, part: str) -> bytes:
        info = self._infos.get(part.lstrip("/").lower())
        if info is None:
            raise KeyError(part)
        if info.file_size > MAX_MEMBER_BYTES:
            raise DocDiffError(f"{self.name}: part {part} is too large; refused for safety")
        if (
            info.file_size > RATIO_FLOOR
            and info.compress_size > 0
            and info.file_size / info.compress_size > MAX_RATIO
        ):
            raise DocDiffError(f"{self.name}: part {part} looks like a zip bomb; refused")
        try:
            with self._zip.open(info) as fh:
                data = fh.read(MAX_MEMBER_BYTES + 1)
        except (zipfile.BadZipFile, OSError, EOFError, NotImplementedError, zlib.error, ValueError) as e:
            raise DocDiffError(f"{self.name}: cannot read part {part} ({e})") from None
        except RuntimeError as e:  # e.g. encrypted entry
            raise DocDiffError(f"{self.name}: cannot read part {part} ({e})") from None
        if len(data) > MAX_MEMBER_BYTES:
            raise DocDiffError(f"{self.name}: part {part} is too large; refused for safety")
        self._read_total += len(data)
        if self._read_total > MAX_TOTAL_BYTES:
            raise DocDiffError(f"{self.name}: package expands beyond 1 GiB; refused for safety")
        return data

    def xml(self, part: str) -> Optional[ET.Element]:
        key = part.lstrip("/").lower()
        if key in self._xml_cache:
            return self._xml_cache[key]
        if not self.has(part):
            return None
        root = parse_xml(self.read(part), part)
        self._xml_cache[key] = root
        return root

    # -- relationships ------------------------------------------------------
    @staticmethod
    def rels_path(part: str) -> str:
        part = part.lstrip("/")
        d, f = posixpath.split(part)
        return posixpath.join(d, "_rels", f + ".rels")

    def rels(self, part: str) -> List[Tuple[str, str, str, bool]]:
        """Return [(rId, type-suffix, target, external)] for a part ('' = package)."""
        path = "_rels/.rels" if part in ("", "/") else self.rels_path(part)
        root = self.xml(path)
        if root is None:
            return []
        base = posixpath.dirname(part.lstrip("/"))
        out = []
        for rel in root.iter("Relationship"):
            rid = rel.get("Id", "")
            rtype = rel.get("Type", "").rsplit("/", 1)[-1]
            target = rel.get("Target", "")
            external = rel.get("TargetMode", "") == "External"
            if not external:
                if target.startswith("/"):
                    target = target.lstrip("/")
                else:
                    target = posixpath.normpath(posixpath.join(base, target))
            out.append((rid, rtype, target, external))
        return out

    def rel_map(self, part: str) -> Dict[str, Tuple[str, str, bool]]:
        return {rid: (t, tgt, ext) for rid, t, tgt, ext in self.rels(part)}

    def main_part(self) -> str:
        for _rid, rtype, target, external in self.rels(""):
            if rtype == REL_OFFICE_DOCUMENT and not external:
                return target
        # Fall back to well-known locations (some generators skip .rels)
        for guess in ("xl/workbook.xml", "word/document.xml", "ppt/presentation.xml"):
            if self.has(guess):
                return guess
        raise DocDiffError(f"{self.name}: no main document part found")


def detect_kind(pkg: Package) -> Tuple[str, str]:
    main = pkg.main_part()
    root = pkg.xml(main)
    if root is None:
        raise DocDiffError(f"{pkg.name}: main part {main} is missing")
    tag = root.tag
    if tag == "workbook":
        return "xlsx", main
    if tag == "document":
        return "docx", main
    if tag == "presentation":
        return "pptx", main
    raise DocDiffError(f"{pkg.name}: unsupported document type <{tag}>")


def text_of(el: Optional[ET.Element], tag: str = "t") -> str:
    if el is None:
        return ""
    return "".join((t.text or "") for t in el.iter(tag))


def smartart_text(pkg: "Package", rels, el: ET.Element) -> Optional[str]:
    """Text of a SmartArt diagram referenced from a graphic frame, or None."""
    for ri in el.iter("relIds"):
        rid = ri.get("r:dm")
        if not rid or rid not in rels or rels[rid][2]:
            return None
        root = pkg.xml(rels[rid][1])
        if root is None:
            return None
        texts = []
        for pt in root.iter("pt"):
            if pt.get("type") in ("parTrans", "sibTrans", "pres"):
                continue
            t = text_of(pt).strip()
            if t:
                texts.append(t)
        return " / ".join(texts)
    return None
