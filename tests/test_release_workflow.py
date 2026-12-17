"""OZ-058: release.yml windows-exe job (single-file Windows build) and its entry script."""
from pathlib import Path

import pytest

yaml = pytest.importorskip("yaml")

ROOT = Path(__file__).resolve().parent.parent
WORKFLOW = ROOT / ".github" / "workflows" / "release.yml"


def _load():
    return yaml.safe_load(WORKFLOW.read_text(encoding="utf-8"))


def _job():
    return _load()["jobs"]["windows-exe"]


def _run_blocks(job):
    return [step["run"] for step in job["steps"] if "run" in step]


def test_windows_exe_job_exists_and_is_release_only():
    """OZ-058: windows-exe job runs on Windows and the workflow fires on published releases."""
    wf = _load()
    triggers = wf.get("on", wf.get(True))  # PyYAML reads bare `on` as True
    assert "published" in triggers["release"]["types"]
    job = wf["jobs"]["windows-exe"]
    assert job["runs-on"] == "windows-latest"
    assert job["permissions"]["contents"] == "write"


def test_existing_jobs_untouched():
    """OZ-058: major-tag and pypi jobs are still present."""
    jobs = _load()["jobs"]
    assert "major-tag" in jobs and "pypi" in jobs
    assert jobs["pypi"]["permissions"]["id-token"] == "write"


def test_build_uses_onefile_and_entry_script():
    """OZ-058: PyInstaller is called with --onefile and the entry script path exists in the repo."""
    runs = "\n".join(_run_blocks(_job()))
    assert "pyinstaller" in runs
    assert "--onefile" in runs
    assert "--name docdiff" in runs
    entry = "scripts/pyinstaller_entry.py"
    assert entry in runs
    assert (ROOT / entry).is_file()


def test_entry_script_calls_cli_main():
    """OZ-058: entry script delegates to docdiff.cli.main."""
    text = (ROOT / "scripts" / "pyinstaller_entry.py").read_text(encoding="utf-8")
    assert "from docdiff.cli import main" in text
    assert "sys.exit(main())" in text


def test_no_expression_interpolated_into_run():
    """OZ-058: ${{ }} is never expanded directly in run: scripts; values go through env."""
    for step in _job()["steps"]:
        if "run" in step:
            assert "${{" not in step["run"], step.get("name", step["run"])


def test_tag_passed_via_env():
    """OZ-058: release upload reads the tag from the TAG env var."""
    upload = [s for s in _job()["steps"] if s.get("name") == "Upload exe to release"][0]
    assert upload["env"]["TAG"] == "${{ github.event.release.tag_name }}"
    assert upload["env"]["GH_TOKEN"] == "${{ github.token }}"
    assert 'gh release upload "$TAG" dist/docdiff.exe --clobber' in upload["run"]


def test_workflow_comment_marks_oz058():
    """OZ-058: the workflow carries the task marker."""
    assert "OZ-058" in WORKFLOW.read_text(encoding="utf-8")
