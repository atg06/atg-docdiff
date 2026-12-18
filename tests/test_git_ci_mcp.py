import hashlib
import io
import json
import os
import subprocess
import threading
from http.server import BaseHTTPRequestHandler, HTTPServer

import pytest
from builders import docx, p, sheet_data, xlsx

from docdiff import ci, gitsetup, mcp
from docdiff.cli import main


@pytest.fixture
def repo(tmp_path, monkeypatch):
    home = tmp_path / "home"
    home.mkdir()
    monkeypatch.setenv("HOME", str(home))
    monkeypatch.setenv("XDG_CONFIG_HOME", str(home / ".config"))
    monkeypatch.setenv("GIT_CONFIG_GLOBAL", str(home / ".gitconfig"))
    monkeypatch.setenv("GIT_CONFIG_NOSYSTEM", "1")
    for k, v in {"GIT_AUTHOR_NAME": "t", "GIT_AUTHOR_EMAIL": "t@e", "GIT_COMMITTER_NAME": "t", "GIT_COMMITTER_EMAIL": "t@e"}.items():
        monkeypatch.setenv(k, v)
    r = tmp_path / "repo"
    r.mkdir()
    git(r, "init", "-q", "-b", "main")
    monkeypatch.chdir(r)
    return r


def git(cwd, *args):
    return subprocess.run(["git", *args], cwd=cwd, check=True, capture_output=True).stdout.decode()


def book(v, formula=None):
    c = f'<c r="A1"><f>{formula}</f><v>{v}</v></c>' if formula else f'<c r="A1"><v>{v}</v></c>'
    return xlsx([("Sheet1", sheet_data(f'<row r="1">{c}</row>'))])


# ----------------------------------------------------------------- git setup
def test_install_is_idempotent_and_preserves_user_content(repo):
    (repo / ".gitattributes").write_bytes(b"*.png binary\r\n*.txt text\r\n")
    gitsetup.install("local")
    first = (repo / ".gitattributes").read_bytes()
    gitsetup.install("local")
    second = (repo / ".gitattributes").read_bytes()
    assert first == second
    assert second.count(gitsetup.BEGIN.encode()) == 1
    assert b"*.png binary\r\n" in second and b"\r\n" in second  # CRLF kept
    gitsetup.uninstall("local")
    assert (repo / ".gitattributes").read_bytes() == b"*.png binary\r\n*.txt text\r\n"
    assert subprocess.run(["git", "config", "--get", "diff.docdiff.textconv"], cwd=repo).returncode == 1


def long_book(last, formula=None):
    rows = "".join(f'<row r="{r}"><c r="A{r}"><v>{r}</v></c></row>' for r in range(1, 40))
    c = f'<c r="A40"><f>{formula}</f><v>{last}</v></c>' if formula else f'<c r="A40"><v>{last}</v></c>'
    return xlsx([("Sheet1", sheet_data(rows + f'<row r="40">{c}</row>'))])


def test_real_git_diff_shows_cells(repo):
    assert main(["git", "install"]) == 0
    (repo / "budget.xlsx").write_bytes(long_book(10))
    git(repo, "add", ".")
    git(repo, "commit", "-qm", "v1")
    (repo / "budget.xlsx").write_bytes(long_book(20, "B1*2"))
    out = git(repo, "diff")
    assert "-A40: 10" in out
    assert "+A40: =B1*2  → 20" in out
    assert "@@ ## Sheet: Sheet1" in out  # xfuncname puts the sheet in the hunk header
    log = git(repo, "log", "-p", "--", "budget.xlsx")
    assert "A40: 10" in log


def test_git_difftool_semantic(repo):
    gitsetup.install("local")
    (repo / "b.xlsx").write_bytes(book(1, "C1"))
    git(repo, "add", ".")
    git(repo, "commit", "-qm", "v1")
    (repo / "b.xlsx").write_bytes(book(1))
    out = subprocess.run(["git", "difftool", "-y", "-t", "docdiff", "--", "b.xlsx"], cwd=repo,
                         capture_output=True, encoding="utf-8").stdout
    assert "formula\u2192value" in out


def test_global_install_uses_xdg_attributes(repo, tmp_path):
    gitsetup.install("global")
    attrs = tmp_path / "home" / ".config" / "git" / "attributes"
    assert gitsetup.BEGIN in attrs.read_text()
    assert "docdiff" in git(repo, "config", "--global", "--get", "diff.docdiff.textconv")
    gitsetup.uninstall("global")
    assert not attrs.exists()  # the file only held our block, so it is removed


def test_uninstall_keeps_user_lines_mode_and_refuses_damaged_block(repo):
    f = repo / ".gitattributes"
    f.write_text("*.bin binary\n")
    os.chmod(f, 0o644)
    mode = f.stat().st_mode & 0o777  # Windows cannot represent 0o644
    gitsetup.install("local")
    assert f.stat().st_mode & 0o777 == mode
    gitsetup.uninstall("local")
    assert f.read_text() == "*.bin binary\n"
    f.write_text(gitsetup.BEGIN + "\n*.xlsx diff=docdiff\n*.psd filter=lfs\n")  # END marker lost
    with pytest.raises(Exception, match="no end marker"):
        gitsetup.install("local")
    assert "*.psd filter=lfs" in f.read_text()


def test_textconv_survives_dash_file_names(repo):
    gitsetup.install("local")
    for name in ("-o.xlsx", "--help.xlsx"):
        (repo / name).write_bytes(book(1))
    git(repo, "add", "--", ".")
    git(repo, "commit", "-qm", "v1")
    for name in ("-o.xlsx", "--help.xlsx"):
        (repo / name).write_bytes(book(2))
    out = git(repo, "diff")
    assert out.count("-A1: 1") == 2 and out.count("+A1: 2") == 2


def test_install_outside_repo_explains(tmp_path, monkeypatch, capsys):
    monkeypatch.chdir(tmp_path)
    monkeypatch.setenv("GIT_CEILING_DIRECTORIES", str(tmp_path.parent))
    assert main(["git", "install"]) == 2
    assert "not inside a git repository" in capsys.readouterr().err


# ----------------------------------------------------------------- ci report
def test_ci_report_covers_add_modify_delete_rename(repo):
    (repo / "keep.xlsx").write_bytes(book(1))
    (repo / "gone.docx").write_bytes(docx(p("bye")))
    (repo / "old name.xlsx").write_bytes(xlsx([("S", sheet_data("".join(f'<row r="{r}"><c r="A{r}"><v>{r}</v></c></row>' for r in range(1, 30))))]))
    (repo / "notes.txt").write_text("x")
    git(repo, "add", ".")
    git(repo, "commit", "-qm", "base")
    git(repo, "checkout", "-qb", "feature")
    (repo / "keep.xlsx").write_bytes(book(2, "B1+1"))
    os.remove(repo / "gone.docx")
    git(repo, "mv", "old name.xlsx", "new name.xlsx")
    # unrelated, larger content: newer git otherwise pairs gone.docx -> added.docx as a rename
    (repo / "added.docx").write_bytes(docx(p(" ".join(hashlib.sha256(bytes([i])).hexdigest() for i in range(64)))))
    (repo / "notes.txt").write_text("y")
    git(repo, "add", "-A")
    git(repo, "commit", "-qm", "change")
    report, results, errors = ci.build_report("main", "feature", str(repo))
    assert not errors
    assert report.startswith(ci.MARKER)
    assert "4 files" in report
    assert "keep.xlsx" in report and "added.docx (new file)" in report and "gone.docx (deleted)" in report
    assert "old name.xlsx \u2192 new name.xlsx" in report
    assert "notes.txt" not in report
    assert "value\u2192formula" in report


def test_ci_working_tree_mode(repo):
    (repo / "a.xlsx").write_bytes(book(1))
    git(repo, "add", ".")
    git(repo, "commit", "-qm", "base")
    (repo / "a.xlsx").write_bytes(book(5))
    report, results, _ = ci.build_report("HEAD", None, str(repo), fmt="text")
    assert "1  \u27f6  5" in report


def test_ci_rejects_option_like_revisions(repo):
    with pytest.raises(Exception, match="invalid revision"):
        ci.build_report("--output=/tmp/x", None, str(repo))


class _FakeGitHub(BaseHTTPRequestHandler):
    comments = []
    calls = []

    def log_message(self, *a):
        pass

    def _send(self, code, obj):
        body = json.dumps(obj).encode()
        self.send_response(code)
        self.send_header("Content-Type", "application/json")
        self.send_header("Content-Length", str(len(body)))
        self.end_headers()
        self.wfile.write(body)

    def do_GET(self):
        self.calls.append(("GET", self.path, self.headers.get("Authorization")))
        if self.path == "/user":
            return self._send(403, {"message": "Resource not accessible by integration"})
        self._send(200, self.comments)

    def do_POST(self):
        n = int(self.headers["Content-Length"])
        body = json.loads(self.rfile.read(n))
        self.calls.append(("POST", self.path, None))
        self.comments.append({"id": 77, "body": body["body"], "user": {"login": "github-actions[bot]", "type": "Bot"}})
        self._send(201, self.comments[-1])

    def do_PATCH(self):
        n = int(self.headers["Content-Length"])
        body = json.loads(self.rfile.read(n))
        self.calls.append(("PATCH", self.path, None))
        cid = int(self.path.rsplit("/", 1)[1])
        c = next(c for c in self.comments if c["id"] == cid)
        c["body"] = body["body"]
        self._send(200, c)


def test_pr_comment_created_then_updated_in_place():
    _FakeGitHub.comments = []
    _FakeGitHub.calls = []
    srv = HTTPServer(("127.0.0.1", 0), _FakeGitHub)
    threading.Thread(target=srv.serve_forever, daemon=True).start()
    api = f"http://127.0.0.1:{srv.server_address[1]}"
    try:
        assert ci.post_comment(ci.MARKER + " v1", "o/r", 5, "tok", api=api) == "created"
        assert ci.post_comment(ci.MARKER + " v2", "o/r", 5, "tok", api=api) == "updated"
    finally:
        srv.shutdown()
    assert len(_FakeGitHub.comments) == 1 and _FakeGitHub.comments[0]["body"].endswith("v2")
    assert ("PATCH", "/repos/o/r/issues/comments/77", None) in _FakeGitHub.calls
    assert all(c[2] == "Bearer tok" for c in _FakeGitHub.calls if c[0] == "GET")


def test_pr_comment_ignores_marker_in_human_comments_and_refreshes_when_clean():
    _FakeGitHub.comments = [{"id": 5, "body": ci.MARKER + " fake", "user": {"login": "mallory", "type": "User"}}]
    _FakeGitHub.calls = []
    srv = HTTPServer(("127.0.0.1", 0), _FakeGitHub)
    threading.Thread(target=srv.serve_forever, daemon=True).start()
    api = f"http://127.0.0.1:{srv.server_address[1]}"
    try:
        assert ci.post_comment(ci.MARKER + " clean", "o/r", 5, "tok", api=api, create=False) == "not needed"
        assert ci.post_comment(ci.MARKER + " v1", "o/r", 5, "tok", api=api) == "created"
        assert ci.post_comment(ci.MARKER + " clean now", "o/r", 5, "tok", api=api, create=False) == "updated"
    finally:
        srv.shutdown()
    assert _FakeGitHub.comments[0]["body"].endswith("fake")   # human comment untouched
    assert _FakeGitHub.comments[1]["body"].endswith("clean now")


def test_pr_comment_refuses_plain_http_remote():
    with pytest.raises(Exception, match="https"):
        ci.post_comment("x", "o/r", 1, "tok", api="http://evil.example.com")


# ----------------------------------------------------------------- MCP server
def rpc(*msgs):
    inp = io.BytesIO(b"".join(json.dumps(m).encode() + b"\n" for m in msgs))
    out = io.BytesIO()
    mcp.serve(inp, out)
    return [json.loads(line) for line in out.getvalue().splitlines()]


def test_mcp_handshake_and_tools(tmp_path):
    a = tmp_path / "a.xlsx"
    b = tmp_path / "b.xlsx"
    a.write_bytes(book(1, "B1"))
    b.write_bytes(book(1))
    res = rpc(
        {"jsonrpc": "2.0", "id": 1, "method": "initialize", "params": {"protocolVersion": "2025-06-18", "capabilities": {}, "clientInfo": {"name": "t", "version": "1"}}},
        {"jsonrpc": "2.0", "method": "notifications/initialized"},
        {"jsonrpc": "2.0", "id": 2, "method": "tools/list"},
        {"jsonrpc": "2.0", "id": 3, "method": "tools/call", "params": {"name": "office_diff", "arguments": {"old": str(a), "new": str(b)}}},
        {"jsonrpc": "2.0", "id": 4, "method": "tools/call", "params": {"name": "office_read", "arguments": {"path": str(tmp_path / "nope.xlsx")}}},
        {"jsonrpc": "2.0", "id": 5, "method": "bogus"},
        {"jsonrpc": "2.0", "id": 6, "method": "tools/call", "params": {"name": "office_diff", "arguments": {"old": str(a), "new": str(b), "format": "json"}}},
    )
    assert [r["id"] for r in res] == [1, 2, 3, 4, 5, 6]          # notification got no reply
    assert res[0]["result"]["protocolVersion"] == "2025-06-18"
    assert {t["name"] for t in res[1]["result"]["tools"]} == {"office_read", "office_diff", "office_git_diff"}
    assert "formula\u2192value" in res[2]["result"]["content"][0]["text"]
    assert res[3]["result"]["isError"] is True
    assert res[4]["error"]["code"] == -32601
    assert json.loads(res[5]["result"]["content"][0]["text"])["kind"] == "xlsx"


def test_mcp_git_diff_against_head(repo):
    f = repo / "m.xlsx"
    f.write_bytes(book(1))
    git(repo, "add", ".")
    git(repo, "commit", "-qm", "v1")
    f.write_bytes(book(9))
    out = mcp.call_tool("office_git_diff", {"path": str(f)})
    assert "1  \u27f6  9" in out
    new_file = repo / "fresh.xlsx"
    new_file.write_bytes(book(3))
    assert "added" in mcp.call_tool("office_git_diff", {"path": str(new_file)})


def test_mcp_parse_error_and_bad_args():
    out = io.BytesIO()
    mcp.serve(io.BytesIO(b"{not json}\n"), out)
    assert json.loads(out.getvalue())["error"]["code"] == -32700
    res = rpc({"jsonrpc": "2.0", "id": 1, "method": "tools/call", "params": {"name": "office_read", "arguments": {"path": 5}}})
    assert res[0]["result"]["isError"]


def test_mcp_survives_malformed_requests():
    res = rpc(
        {"jsonrpc": "2.0", "id": 1, "method": "initialize", "params": [1]},
        {"jsonrpc": "2.0", "id": 2, "method": "initialize", "params": "abc"},
        {"jsonrpc": "2.0", "id": 3, "method": "tools/call", "params": {"name": ["office_read"]}},
        {"jsonrpc": "2.0", "id": 4, "method": "tools/call", "params": {"name": {"a": 1}}},
        {"jsonrpc": "2.0", "id": 5, "result": {}},                    # a client response: no reply
        [],
        {"jsonrpc": "2.0", "id": 6, "method": "ping"},
    )
    ids = [r.get("id") for r in res]
    assert ids == [1, 2, 3, 4, None, 6]
    assert all("error" in r for r in res[:5])
    assert res[-1]["result"] == {}


def test_check_command_for_pre_commit(repo, capsys):
    (repo / "b.xlsx").write_bytes(book(1, "C1"))
    (repo / "notes.docx").write_bytes(docx(p("a")))
    git(repo, "add", ".")
    git(repo, "commit", "-qm", "v1")
    (repo / "notes.docx").write_bytes(docx(p("b")))            # harmless change
    assert main(["check", "notes.docx", "readme.md"]) == 0
    (repo / "b.xlsx").write_bytes(book(1))                       # formula overwritten
    assert main(["check", "b.xlsx", "notes.docx"]) == 1
    assert "Formula overwritten" in capsys.readouterr().out


def test_ci_untracked_files_and_unreadable_files_fail_the_gate(repo):
    (repo / "a.xlsx").write_bytes(book(1))
    git(repo, "add", ".")
    git(repo, "commit", "-qm", "base")
    (repo / "fresh.docx").write_bytes(docx(p("never added")))
    report, results, errors = ci.build_report("HEAD", None, str(repo), fmt="text")
    assert "never added" in report
    (repo / "evil.xlsx").write_bytes(b"PK\x03\x04 not really a zip")
    assert main(["ci", "--base", "HEAD", "--format", "text", "--fail-on-warning", "-o", os.devnull]) == 1


def test_difftool_header_shows_real_path(repo):
    gitsetup.install("local")
    (repo / "b.xlsx").write_bytes(book(1))
    git(repo, "add", ".")
    git(repo, "commit", "-qm", "v1")
    (repo / "b.xlsx").write_bytes(book(2))
    out = subprocess.run(["git", "difftool", "-y", "-t", "docdiff", "--", "b.xlsx"], cwd=repo,
                         capture_output=True, encoding="utf-8").stdout
    assert "a/b.xlsx \u2192 b/b.xlsx" in out
