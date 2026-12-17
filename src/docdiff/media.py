"""Media part fingerprints (OZ-060).

An image whose alt text and name stay the same but whose bytes change must still show up as a
change, so dumps append a short content hash to the image line: ``[image: Logo #a1b2c3d4]``.
Linked (external) pictures have no embedded bytes and get ``linked``. Works for any package
(docx, pptx, and xlsx drawings), reads go through ``Package.read`` so its size limits apply.
"""

from __future__ import annotations

import hashlib
from typing import Dict, Optional

from .ooxml import DocDiffError, Package

HASH_LEN = 8
_CACHE_ATTR = "_media_hash_cache"


def part_hash(pkg: Package, part: str) -> Optional[str]:
    """First 8 hex digits of the sha256 of a package part, or None if missing/refused."""
    cache: Dict[str, Optional[str]] = pkg.__dict__.setdefault(_CACHE_ATTR, {})
    key = part.lstrip("/").lower()
    if key in cache:
        return cache[key]
    h: Optional[str] = None
    if pkg.has(part):
        try:
            h = hashlib.sha256(pkg.read(part)).hexdigest()[:HASH_LEN]
        except (DocDiffError, KeyError):
            h = None
    cache[key] = h
    return h


def rel_tag(pkg: Package, rels, rid: Optional[str], linked_rid: Optional[str] = None) -> str:
    """Suffix for an image line: '#hash', 'linked' or '' (unknown). `rels` is Package.rel_map()."""
    for r in (rid, linked_rid):
        if not r or r not in rels:
            continue
        _t, target, external = rels[r]
        if external:
            return "linked"
        h = part_hash(pkg, target)
        if h:
            return "#" + h
    return ""


def image_tag(pkg: Package, rels, el) -> str:
    """Suffix for the first picture reference under `el` (DrawingML a:blip or VML v:imagedata)."""
    for blip in el.iter("blip"):
        t = rel_tag(pkg, rels, blip.get("r:embed"), blip.get("r:link"))
        if t:
            return t
    for im in el.iter("imagedata"):
        t = rel_tag(pkg, rels, im.get("r:id"))
        if t:
            return t
    return ""


def image_line(desc: str, tag: str) -> str:
    """'[image: desc #hash]' (desc and tag both optional)."""
    inner = " ".join(s for s in (desc, tag) if s)
    return f"[image{': ' + inner if inner else ''}]"
