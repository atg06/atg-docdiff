"""Minimal, dependency-free MCP server (stdio, JSON-RPC 2.0).

Lets AI agents (Claude Code, Claude Desktop, Cursor, ...) read Office files and
see exactly what they changed:

    docdiff mcp

Tools (all read-only):
    office_read        -> a file as structured text
    office_diff        -> semantic diff of two files
    office_git_diff    -> a file vs. its version at a git revision (default HEAD)
"""

from __future__ import annotations

import json
import os
import subprocess
import sys
from typing import Any, Dict, Optional

from . import __version__
from .diff import diff_documents
from .loader import empty, kind_from_name, load, load_bytes
from .ooxml import DocDiffError
from . import i18n  # OZ-046
from .render import to_json, to_markdown, to_text

PROTOCOL_VERSIONS = ("2025-11-25", "2025-06-18", "2025-03-26", "2024-11-05")
MAX_OUTPUT = 200_000

TOOLS = [
    {
        "name": "office_read",
        "title": "Read an Office file",
        "description": "Read an Excel (.xlsx), Word (.docx) or PowerPoint (.pptx) file as structured text: "
                       "every cell with its value and formula, document paragraphs/tables/tracked changes, "
                       "or slides with notes. Read-only.",
        "inputSchema": {
            "type": "object",
            "properties": {"path": {"type": "string", "description": "Path to the file"},
                           "lang": {"type": "string", "enum": ["en", "tr"], "default": "en",
                         "description": "Language of the tool output (default en; JSON keys stay English)"},},
            "required": ["path"],
            "additionalProperties": False,
        },
        "annotations": {"readOnlyHint": True, "openWorldHint": False},
    },
    {
        "name": "office_diff",
        "title": "Compare two Office files",
        "description": "Semantic diff of two Excel/Word/PowerPoint files. For spreadsheets it reports cell-level "
                       "changes classified as value/formula/formula->value (overwritten formula) and flags risks "
                       "such as new #REF! errors or hard-coded numbers in formulas. Read-only.",
        "inputSchema": {
            "type": "object",
            "properties": {
                "old": {"type": "string", "description": "Path to the original file"},
                "new": {"type": "string", "description": "Path to the changed file"},
                "format": {"type": "string", "enum": ["text", "markdown", "json"], "default": "text"},
                "formatting": {"type": "boolean", "default": False,
                               "description": "Also report formatting changes (number format, bold/italic, colours, fill); off by default (noisy)"},
                "lang": {"type": "string", "enum": ["en", "tr"], "default": "en",
                         "description": "Language of the tool output (default en; JSON keys stay English)"},
            },
            "required": ["old", "new"],
            "additionalProperties": False,
        },
        "annotations": {"readOnlyHint": True, "openWorldHint": False},
    },
    {
        "name": "office_git_diff",
        "title": "What changed in this Office file since a git revision",
        "description": "Compare the current Excel/Word/PowerPoint file on disk with its version at a git "
                       "revision (default HEAD). Use it to review your own edits before committing. Read-only.",
        "inputSchema": {
            "type": "object",
            "properties": {
                "path": {"type": "string", "description": "Path to the file inside a git repository"},
                "rev": {"type": "string", "default": "HEAD"},
                "format": {"type": "string", "enum": ["text", "markdown", "json"], "default": "text"},
                "formatting": {"type": "boolean", "default": False,
                               "description": "Also report formatting changes (number format, bold/italic, colours, fill); off by default (noisy)"},
                "lang": {"type": "string", "enum": ["en", "tr"], "default": "en",
                         "description": "Language of the tool output (default en; JSON keys stay English)"},
            },
            "required": ["path"],
            "additionalProperties": False,
        },
        "annotations": {"readOnlyHint": True, "openWorldHint": False},
    },
]


def _render(res, fmt: str) -> str:
    if fmt == "json":
        return to_json(res)
    if fmt == "markdown":
        return to_markdown(res, max_lines=0)
    return to_text(res, color=False, max_lines=0)


def _git_blob(path: str, rev: str) -> Optional[bytes]:
    if not rev or rev.startswith("-"):
        raise DocDiffError("invalid revision")
    full = os.path.abspath(path)
    d = os.path.dirname(full)
    tail = os.path.basename(full)
    while not os.path.isdir(d):  # folder deleted in the working tree: ask git from the nearest parent
        d, part = os.path.split(d)
        tail = part + "/" + tail
        if not part:
            raise DocDiffError(f"{path}: no existing folder to run git in")
    # Ask git for the path relative to the repository root instead of comparing
    # paths ourselves (Windows short names like RUNNER~1 would not match).
    p = subprocess.run(["git", "rev-parse", "--show-toplevel", "--show-prefix"], cwd=d,
                       stdout=subprocess.PIPE, stderr=subprocess.PIPE)
    if p.returncode != 0:
        raise DocDiffError(f"{path} is not inside a git repository")
    lines = p.stdout.decode("utf-8", "replace").splitlines()
    root = lines[0].strip()
    prefix = lines[1].strip() if len(lines) > 1 else ""
    rel = prefix + tail
    # OZ-044: --filters => real content for Git LFS / smudge-filtered files
    p = subprocess.run(["git", "cat-file", "--filters", f"{rev}:{rel}"], cwd=root, stdout=subprocess.PIPE, stderr=subprocess.PIPE)
    if p.returncode != 0:
        return None  # file did not exist at that revision
    return p.stdout


def call_tool(name: str, args: Dict[str, Any]) -> str:
    """Run one tool. Output language: the `lang` argument (default en); never the server's own locale."""
    lang = args.get("lang", "en")
    if lang not in ("en", "tr"):
        raise DocDiffError("lang must be en or tr")
    previous = i18n._lang
    i18n.set_lang(lang)
    try:
        return _call_tool(name, args)
    finally:
        i18n._lang = previous


def _call_tool(name: str, args: Dict[str, Any]) -> str:
    fmt = args.get("format", "text")
    if fmt not in ("text", "markdown", "json"):
        raise DocDiffError("format must be text, markdown or json")
    formatting = args.get("formatting", False)
    if not isinstance(formatting, bool):
        raise DocDiffError("formatting must be true or false")
    if name == "office_read":
        return load(_path(args, "path")).text
    if name == "office_diff":
        return _render(diff_documents(load(_path(args, "old")), load(_path(args, "new")), formatting=formatting), fmt)  # OZ-048
    if name == "office_git_diff":
        path = _path(args, "path")
        rev = str(args.get("rev") or "HEAD")
        blob = _git_blob(path, rev)
        kind = kind_from_name(path) or "empty"
        old = load_bytes(blob, f"{path}@{rev}") if blob is not None else empty(f"{path}@{rev} (absent)", kind)
        new = load(path) if os.path.exists(path) else empty(f"{path} (deleted)", kind)
        return _render(diff_documents(old, new, formatting=formatting), fmt)
    raise KeyError(name)


def _path(args: Dict[str, Any], key: str) -> str:
    v = args.get(key)
    if not isinstance(v, str) or not v:
        raise DocDiffError(f"'{key}' must be a non-empty string")
    return os.path.expanduser(v)


def handle(msg: Dict[str, Any]) -> Optional[Dict[str, Any]]:
    """Answer one JSON-RPC message; never raises."""
    mid = msg.get("id")
    try:
        return _handle(msg)
    except Exception as e:  # noqa: BLE001 - the server must survive anything
        if mid is None:
            return None
        return {"jsonrpc": "2.0", "id": mid, "error": {"code": -32603, "message": f"internal error: {type(e).__name__}"}}


def _handle(msg: Dict[str, Any]) -> Optional[Dict[str, Any]]:
    mid = msg.get("id")
    method = msg.get("method")
    if method is None:  # a response from the client (or junk): nothing to answer
        return None
    if mid is None:  # notification
        return None
    if not isinstance(mid, (str, int)) or isinstance(mid, bool):
        return {"jsonrpc": "2.0", "id": None, "error": {"code": -32600, "message": "invalid request id"}}

    def ok(result):
        return {"jsonrpc": "2.0", "id": mid, "result": result}

    def err(code, message):
        return {"jsonrpc": "2.0", "id": mid, "error": {"code": code, "message": message}}

    params = msg.get("params")
    if params is None:
        params = {}
    if not isinstance(method, str):
        return err(-32600, "method must be a string")
    if not isinstance(params, dict):
        return err(-32602, "params must be an object")
    if method == "initialize":
        requested = params.get("protocolVersion")
        version = requested if requested in PROTOCOL_VERSIONS else PROTOCOL_VERSIONS[0]
        return ok({
            "protocolVersion": version,
            "capabilities": {"tools": {"listChanged": False}},
            "serverInfo": {"name": "atg-docdiff", "title": "ATG DocDiff", "version": __version__},
            "instructions": "Read-only tools to inspect and diff Excel, Word and PowerPoint files. "
                            "After editing an Office file, call office_git_diff (or office_diff against a copy) "
                            "to verify exactly what changed.",
        })
    if method == "ping":
        return ok({})
    if method == "tools/list":
        return ok({"tools": TOOLS})
    if method == "tools/call":
        name = params.get("name")
        args = params.get("arguments") or {}
        if not isinstance(args, dict):
            return err(-32602, "arguments must be an object")
        if not isinstance(name, str) or name not in {t["name"] for t in TOOLS}:
            return err(-32602, f"unknown tool: {name}")
        try:
            text = call_tool(name, args)
            if len(text) > MAX_OUTPUT:
                if args.get("format") == "json":  # never hand out broken JSON
                    return ok({"content": [{"type": "text", "text":
                               f"Error: the JSON report is {len(text):,} characters (limit {MAX_OUTPUT:,}); "
                               "use format 'text' or 'markdown', which are truncated safely"}], "isError": True})
                text = text[:MAX_OUTPUT] + "\n\u2026 (truncated)"
            return ok({"content": [{"type": "text", "text": text}], "isError": False})
        except DocDiffError as e:
            lang = args.get("lang") if args.get("lang") in ("en", "tr") else "en"
            previous = i18n._lang
            i18n._lang = lang
            try:
                shown = i18n.error_text(str(e))
            finally:
                i18n._lang = previous
            return ok({"content": [{"type": "text", "text": f"{'Hata' if lang == 'tr' else 'Error'}: {shown}"}], "isError": True})
        except Exception as e:  # never kill the server on one bad file
            return ok({"content": [{"type": "text", "text": f"Error: {type(e).__name__}: {e}"}], "isError": True})
    return err(-32601, f"method not found: {method}")


def serve(stdin=None, stdout=None) -> int:
    stdin = stdin or sys.stdin.buffer
    stdout = stdout or sys.stdout.buffer
    for raw in stdin:
        line = raw.strip()
        if not line:
            continue
        try:
            msg = json.loads(line)
        except ValueError:
            resp = {"jsonrpc": "2.0", "id": None, "error": {"code": -32700, "message": "parse error"}}
        else:
            if isinstance(msg, list):  # JSON-RPC batches are not part of current MCP
                resp = {"jsonrpc": "2.0", "id": None, "error": {"code": -32600, "message": "batch requests are not supported"}}
            elif isinstance(msg, dict):
                resp = handle(msg)
            else:
                resp = {"jsonrpc": "2.0", "id": None, "error": {"code": -32600, "message": "invalid request"}}
        if resp is not None:
            stdout.write(json.dumps(resp, ensure_ascii=False).encode("utf-8") + b"\n")
            stdout.flush()
    return 0
