import os
import re
import shutil
import subprocess
import sys

import pytest
from builders import sheet_data, xlsx
from test_git_ci_mcp import book, git, repo  # noqa: F401  (repo is a fixture)

from docdiff import ci, gitsetup, mcp
from docdiff.cli import main

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))


def commit(repo, msg="c"):
    git(repo, "add", "-A")
    git(repo, "commit", "-qm", msg)


# ------------------------------------------------------------------ OZ-044
def test_oz044_cat_file_filters_used_without_lfs(repo, tmp_path):
    """A clean/smudge filter proves `cat-file --filters` is used (no LFS needed)."""
    data = book(7)
    # clean: store a short placeholder; smudge: restore the real bytes from a side file
    store = tmp_path / "store.bin"
    store.write_bytes(data)
    clean = tmp_path / "clean.py"
    clean.write_text("import sys; sys.stdin.buffer.read(); sys.stdout.buffer.write(b'POINTER\\n')\n")
    smudge = tmp_path / "smudge.py"
    smudge.write_text(f"import sys; sys.stdin.buffer.read(); sys.stdout.buffer.write(open({str(store)!r},'rb').read())\n")
    py = sys.executable.replace("\\", "/")
    git(repo, "config", "filter.fake.clean", f'"{py}" "{clean.as_posix()}"')
    git(repo, "config", "filter.fake.smudge", f'"{py}" "{smudge.as_posix()}"')
    (repo / ".gitattributes").write_text("*.xlsx filter=fake\n")
    (repo / "a.xlsx").write_bytes(data)
    commit(repo)
    assert git(repo, "cat-file", "blob", "HEAD:a.xlsx").strip() == "POINTER"  # raw blob is the pointer
    assert ci.read_blob("HEAD", "a.xlsx", str(repo)) == data  # OZ-044: smudged content
    assert mcp._git_blob(str(repo / "a.xlsx"), "HEAD") == data


@pytest.mark.skipif(shutil.which("git-lfs") is None, reason="git-lfs not installed (OZ-044)")
def test_oz044_real_git_lfs(repo):
    if subprocess.run(["git", "lfs", "install", "--local"], cwd=repo, capture_output=True).returncode != 0:
        pytest.skip("git lfs install failed")
    git(repo, "lfs", "track", "*.xlsx")
    (repo / "a.xlsx").write_bytes(book(1))
    commit(repo, "v1")
    (repo / "a.xlsx").write_bytes(book(2))
    commit(repo, "v2")
    old = ci.read_blob("HEAD~1", "a.xlsx", str(repo))
    assert old.startswith(b"PK") and b"version https://git-lfs" not in old  # real file, not the pointer
    report, results, errors = ci.build_report("HEAD~1", "HEAD", str(repo), fmt="text")
    assert not errors and "A1" in report


# ------------------------------------------------------------- merge base
def test_working_tree_mode_uses_merge_base(repo, capsys):
    two = xlsx([("Sheet1", sheet_data('<row r="1"><c r="A1"><v>1</v></c></row>')),
                ("Hid", sheet_data('<row r="1"><c r="A1"><v>1</v></c></row>'))])
    (repo / "m.xlsx").write_bytes(two)
    (repo / "f.xlsx").write_bytes(book(1))
    commit(repo, "init")
    git(repo, "checkout", "-q", "-b", "feat")
    git(repo, "checkout", "-q", "main")
    (repo / "m.xlsx").write_bytes(book(1))  # main changes m.xlsx later
    commit(repo, "main change")
    git(repo, "checkout", "-q", "feat")
    (repo / "f.xlsx").write_bytes(book(5))  # feat changes only f.xlsx (uncommitted)
    assert main(["ci", "--base", "main", "--format", "text"]) == 0
    out = capsys.readouterr().out
    assert "f.xlsx" in out and "m.xlsx" not in out
    main(["ci", "--base", "main", "--format", "text", "--no-merge-base"])
    assert "m.xlsx" in capsys.readouterr().out


# ------------------------------------------------------------------ K-015
def test_k015_lock_files_skipped(repo, capsys):
    (repo / "a.xlsx").write_bytes(book(1))
    commit(repo)
    (repo / "~$a.xlsx").write_bytes(b"\x05Alice")  # Office lock file (not a zip)
    (repo / "a.xlsx").write_bytes(book(2))
    report, results, errors = ci.build_report("HEAD", None, str(repo), fmt="text")
    assert not errors and "~$" not in report
    assert main(["check", "~$a.xlsx"]) == 0
    assert capsys.readouterr().err == ""


# --------------------------------------------------------- check nonexistent
def test_check_nonexistent_file_is_error(repo, capsys):
    (repo / "a.xlsx").write_bytes(book(1))
    commit(repo)
    assert main(["check", "nonexist.xlsx"]) == 2
    assert "nonexist.xlsx" in capsys.readouterr().err
    os.remove(repo / "a.xlsx")  # deleted on disk only: old behaviour stays
    assert main(["check", "a.xlsx"]) in (0, 1)
    assert "no such file" not in capsys.readouterr().err


# ------------------------------------------------------- report layout
def test_ci_errors_first_relative_paths_and_blank_after_caution(repo):
    (repo / "ok.xlsx").write_bytes(book(1))
    (repo / "bad.xlsx").write_bytes(book(1))
    commit(repo)
    (repo / "ok.xlsx").write_bytes(book(2))
    (repo / "bad.xlsx").write_bytes(b"not a zip")
    txt, _, errs = ci.build_report("HEAD", None, str(repo), fmt="text")
    assert errs and txt.startswith("error: ")
    assert txt.index("error:") < txt.index("ok.xlsx")
    assert str(repo) not in txt and all(not os.path.isabs(e.split(":")[0]) for e in errs)
    md, _, _ = ci.build_report("HEAD", None, str(repo), fmt="md")
    assert str(repo) not in md
    lines = md.split("\n")
    last_err = max(i for i, l in enumerate(lines) if l.startswith("> "))
    assert lines[last_err + 1] == ""


# ------------------------------------------------------------ --max-lines
def many_sheets(n_sheets, v):
    rows = "".join(f'<row r="{r}"><c r="A{r}"><v>{v}{r}</v></c></row>' for r in range(1, 6))
    return xlsx([(f"S{i}", sheet_data(rows)) for i in range(n_sheets)])


def _diff(tmp_path, capsys, *extra):
    a, b = tmp_path / "a.xlsx", tmp_path / "b.xlsx"
    a.write_bytes(many_sheets(3, 1))
    b.write_bytes(many_sheets(3, 2))
    main(["diff", str(a), str(b), *extra])
    return capsys.readouterr().out


def test_max_lines_is_total_not_per_sheet(tmp_path, capsys):
    txt = _diff(tmp_path, capsys, "--max-lines", "4")
    assert len(re.findall(r"^\s+~ A\d", txt, re.M)) == 4
    md = _diff(tmp_path, capsys, "-f", "md", "--max-lines", "4")
    assert len(re.findall(r"^\| A\d", md, re.M)) == 4
    html = _diff(tmp_path, capsys, "-f", "html", "--max-lines", "4")
    assert html.count("class='k-") == 4 and "more" in html


def test_html_default_unlimited_but_explicit_200_applies(tmp_path, capsys):
    rows = "".join(f'<row r="{r}"><c r="A{r}"><v>{r}</v></c></row>' for r in range(1, 301))
    rows2 = rows.replace("<v>", "<v>9")
    a, b = tmp_path / "a.xlsx", tmp_path / "b.xlsx"
    a.write_bytes(xlsx([("S", sheet_data(rows))]))
    b.write_bytes(xlsx([("S", sheet_data(rows2))]))
    main(["diff", str(a), str(b), "-f", "html"])
    assert capsys.readouterr().out.count("class='k-") == 300
    main(["diff", str(a), str(b), "-f", "html", "--max-lines", "200"])
    assert capsys.readouterr().out.count("class='k-") == 200


def test_html_word_truncation_note_and_no_empty_section():
    from docdiff.diff import Hunk, DiffResult  # noqa: F401
    from docdiff.render import to_html
    from builders import docx, p
    from docdiff.diff import diff_documents
    from docdiff.loader import load_bytes
    a = load_bytes(docx([p(f"line {i}") for i in range(0, 30, 1)]), "a.docx")
    b = load_bytes(docx([p(f"LINE {i}") for i in range(0, 30, 1)]), "b.docx")
    page = to_html(diff_documents(a, b, context=0), max_lines=3)
    assert "truncated" in page
    assert not re.search(r"<div class='hunk'></div>", page)
    full = to_html(diff_documents(a, b, context=0), max_lines=0)
    assert "truncated" not in full


def test_negative_context_and_max_lines_rejected(tmp_path, capsys):
    for flag in ("--context", "--max-lines"):
        with pytest.raises(SystemExit) as e:
            main(["diff", "a.xlsx", "b.xlsx", flag, "-1"])
        assert e.value.code == 2
    capsys.readouterr()


# ------------------------------------------------------------------ K-012
def test_k012_status_shows_symlink(repo, tmp_path):
    cfg = tmp_path / "home" / ".config" / "git"
    cfg.mkdir(parents=True)
    target = tmp_path / "dotfiles_attributes"
    target.write_text("")
    try:
        os.symlink(target, cfg / "attributes")
    except (OSError, NotImplementedError):
        pytest.skip("symlinks not available")
    gitsetup.install("global")
    assert (cfg / "attributes").is_symlink()  # still followed, not replaced
    assert gitsetup.BEGIN in target.read_text()
    out = "\n".join(gitsetup.status())
    assert "symlink" in out and str(target) in out


# ------------------------------------------------------- OZ-031 git status
def test_oz031_git_status_output(repo, capsys):
    assert main(["git", "status"]) == 0
    out = capsys.readouterr().out
    assert "textconv: not configured" in out
    main(["git", "install"])
    capsys.readouterr()
    assert main(["git", "status"]) == 0
    out = capsys.readouterr().out
    assert "textconv:" in out and "not configured" not in out
    assert "local attributes:" in out and "managed block present" in out
    assert "global attributes:" in out


# ------------------------------------------------------------ OZ-034 hooks
def _hooks_text():
    return open(os.path.join(ROOT, ".pre-commit-hooks.yaml"), encoding="utf-8").read()


def test_oz034_pre_commit_hooks():
    from docdiff.loader import ALL_EXTENSIONS
    text = _hooks_text()
    assert re.search(r"^- id: docdiff-check$", text, re.M)
    assert re.search(r"^\s+entry: docdiff check$", text, re.M)
    assert re.search(r"^\s+language: python$", text, re.M)
    m = re.search(r"^\s+files: (.+)$", text, re.M)
    rx = re.compile(m.group(1).strip())
    for ext in ALL_EXTENSIONS:
        ext = ext if ext.startswith(".") else "." + ext
        assert rx.search("dir/file" + ext), ext
        assert rx.search("dir/FILE" + ext.upper()), ext
    assert not rx.search("notes.txt") and not rx.search("a.xlsx.bak")
    try:
        import yaml
    except ImportError:
        return
    doc = yaml.safe_load(text)
    assert doc[0]["id"] == "docdiff-check" and doc[0]["entry"] == "docdiff check"


# ------------------------------------------------------------- OZ-037 action
def test_oz037_action_yml_hardening():
    text = open(os.path.join(ROOT, "action.yml"), encoding="utf-8").read()
    try:
        import yaml
    except ImportError:
        yaml = None
    if yaml:
        doc = yaml.safe_load(text)
        steps = doc["runs"]["steps"]
        runs = [s["run"] for s in steps if "run" in s]
        envs = {k: v for s in steps if "run" in s for k, v in (s.get("env") or {}).items()}
        setup = [s for s in steps if str(s.get("uses", "")).startswith("actions/setup-python")][0]
        assert setup["with"]["update-environment"] is False
        for name in doc["inputs"]:
            if name != "github-token":
                assert any(f"inputs.{name}" in str(v) for v in envs.values()), name
        assert any("inputs.github-token" in str(v) for v in envs.values())
        assert runs and all("${{ inputs." not in r and "${{inputs." not in r for r in runs)
    else:
        assert re.search(r"update-environment:\s*false", text)
        for m in re.finditer(r"^\s+run: \|\n((?:\s{8,}.*\n|\n)+)", text, re.M):
            assert "${{ inputs." not in m.group(1)
        assert re.search(r"IN_BASE: \$\{\{ inputs\.base \}\}", text)
    # either way: no inputs expression inside any run block (text check)
    in_run = False
    for line in text.splitlines():
        if re.match(r"\s+run:", line):
            in_run = True
            assert "inputs." not in line
        elif in_run and re.match(r"\s{0,6}\S", line) and not line.startswith(" " * 10):
            in_run = False
        elif in_run:
            assert "${{ inputs." not in line
