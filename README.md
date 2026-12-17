<img src="https://raw.githubusercontent.com/atg06/atg-docdiff/main/docs/logo.svg" alt="ATG DocDiff" height="64">

<div align="center">

# ATG DocDiff

**`git diff` for Excel, Word and PowerPoint, built for reviewing changes, including changes made by AI agents.**

It compares workbooks cell by cell and understands formulas. Before you merge, it warns you about a formula overwritten with a typed number, a new `#REF!`, a hidden sheet or a hard-coded fudge factor.

[![CI](https://github.com/atg06/atg-docdiff/actions/workflows/ci.yml/badge.svg)](https://github.com/atg06/atg-docdiff/actions/workflows/ci.yml)
![Python](https://img.shields.io/badge/python-3.8%2B-blue)
![Dependencies](https://img.shields.io/badge/dependencies-0-brightgreen)
![License](https://img.shields.io/badge/license-Apache%202.0-green)

[English](README.md) · [Türkçe](README.tr.md)

<img src="https://raw.githubusercontent.com/atg06/atg-docdiff/main/docs/demo.svg" alt="docdiff comparing two versions of a budget workbook" width="100%">

</div>

## Why

Office files are zip archives, so `git diff` only says *"Binary files differ"*. Text converters exist (git-xlsx-textconv, pandoc, unzip + XML scripts), but on a spreadsheet they print every cell as a line, with no idea of formulas, cached values or copied ranges. A reviewer has to work out the important part alone: a formula in `D5` was replaced by the number `3375`. It looks the same today and is silently wrong tomorrow.

This matters more now that AI agents edit spreadsheets, contracts and decks for you. You need to see **exactly what changed**, in seconds, and to be warned about the changes that hurt.

## What you get

| | |
|---|---|
| 📊 **Excel** | Cell-level diff with values *and* formulas. Changes are labelled `value`, `formula`, `formula→value`, `value→formula`, `added`, `removed` or `recalculated`. A formula edit copied down 5,000 rows becomes **one line**. Inserted and deleted rows **and columns** are aligned and shown as `1 row(s) inserted at 5` or `1 column(s) inserted at D`, and formula references move as they do in Excel. Also tracks sheet renames (detected by content), hidden sheets, rows and columns, defined names, merged ranges, tables, comments, data validation, conditional formatting and chart titles, series names and ranges. `--formatting` adds number format, bold/italic, font colour and fill changes (off by default). |
| ⚠️ **Risk warnings** | Flags a formula overwritten by a fixed value, a new error value (`#DIV/0!`, `#N/A`…), a new `#REF!` (in a formula or a defined name), a new hard-coded number inside a formula (`=B2*C2*1.1`), a new link to another workbook, a hidden sheet or hidden row/column, a sheet with data that was removed, a removed data validation rule, Word documents that now carry unaccepted tracked changes, and a macro project that was **added or changed** (`.xlsm`, `.docm`, `.pptm`). |
| 📝 **Word** | Headings, lists (bullets and numbered lists are told apart), tables (including content controls), footnotes, comments, headers and footers (named by type, e.g. `Header (default)`), hyperlinks, SmartArt text, image alt text, and form fields (checkboxes, dropdowns). An image whose alt text stays the same but whose content changed is reported too. Changes are highlighted at **word level**. Tracked changes appear in CriticMarkup: `{++inserted++}` / `{--deleted--}`, including inside headers, footers and notes. |
| 📽️ **PowerPoint** | Slides in presentation order, with titles, bullets (with depth), tables, SmartArt text, chart changes, changed images and speaker notes. Hidden slides are flagged. Inserting or deleting a slide marks only that slide. |
| 🔗 **Impact** | For each changed input cell, lists the formulas that read it, including formulas on other sheets and the next level, e.g. `Impact: Budget!B3 → D3; then: D10`. Shown in every output format and as `impacts` in JSON. |
| 🌐 **Languages** | English and Turkish. Chosen automatically from the system language, or with `--lang tr` / `DOCDIFF_LANG=tr`. JSON keys stay in English. |
| 🔧 **git** | `git diff`, `git log -p` and `git show` show readable changes, with the sheet or slide name in each hunk header. `git difftool -t docdiff` gives the full semantic diff. |
| 🤖 **GitHub Action** | Posts one pull-request comment per PR (updated in place on each push) and writes a job summary. Can optionally fail the check on warnings. |
| 🧠 **MCP server** | AI agents (Claude Code, Claude Desktop, Cursor…) can read Office files and **check their own edits** before they commit. |
| 📤 **Output** | Colored terminal output, Markdown, JSON or a self-contained HTML report. The HTML report can be filtered by change type, collapsed by section and searched; it stays complete with JavaScript turned off. |
| 🔒 **Safe by design** | Pure Python standard library with **zero dependencies**. Defends against zip bombs, XML entity attacks and terminal-escape / bidi ("Trojan Source") tricks. Runs no macros, never modifies your files and works offline. |

Works on **Windows, macOS and Linux** and reads `.xlsx .xlsm .xltx .xltm .docx .docm .dotx .dotm .pptx .pptm .potx .potm .ppsx .ppsm`.

## Install

```bash
pipx install atg-docdiff          # or: pip install atg-docdiff
# latest from GitHub:
pip install git+https://github.com/atg06/atg-docdiff
```

Each GitHub release also attaches a Windows `docdiff.exe` built by the release workflow. It has not been verified on a Windows runner yet, so treat it as unverified until the first release confirms it.

## Use

```bash
docdiff old.xlsx new.xlsx                 # semantic diff in the terminal
docdiff old.xlsx new.xlsx --lang tr       # the same report in Turkish
docdiff old.xlsx new.xlsx --formatting    # also report number format, bold, font colour and fill changes
docdiff old.docx new.docx -f html --open  # visual report in your browser
docdiff old.pptx new.pptx -f md           # Markdown, e.g. for a PR or ticket
docdiff old.xlsx new.xlsx -f json         # for scripts and pipelines
docdiff show budget.xlsx                  # the whole file as reviewable text
```

The language comes from `--lang en|tr`, then the `DOCDIFF_LANG` environment variable, then the system language. `docdiff show` prints the file's own content and its labels stay in English.

Exit codes: `0` = no changes, `1` = changes found, `2` = error.
With `--fail-on-warning` the meaning becomes a **gate**: exit `1` only when a risk warning is raised, so ordinary edits pass and risky ones fail.

### Block risky edits before they are committed

```bash
docdiff check budget.xlsx contract.docx   # vs. HEAD; exits 1 only on warnings
```

or with [pre-commit](https://pre-commit.com):

```yaml
# .pre-commit-config.yaml
repos:
  - repo: https://github.com/atg06/atg-docdiff
    rev: v1.0.0
    hooks:
      - id: docdiff-check
```

<details>
<summary><b>HTML report</b> (<code>-f html</code>)</summary>
<br>
<img src="https://raw.githubusercontent.com/atg06/atg-docdiff/main/docs/html-report.png" alt="HTML report for a workbook" width="85%">
<br><br>
<img src="https://raw.githubusercontent.com/atg06/atg-docdiff/main/docs/html-report-docx.png" alt="HTML report for a Word document" width="85%">
</details>

## git integration

```bash
docdiff git install            # this repository (writes .gitattributes)
docdiff git install --global   # every repository on this machine
docdiff git install --private  # this repo, without touching .gitattributes
```

`git diff`, `git log -p` and `git show` then print readable text, with the sheet or slide name in every hunk header:

```diff
@@ -24,7 +24,7 @@ ## Sheet: Budget
-D5: =B5*C5  → 3375
+D5: 3375
```

For the cell-level view with warnings, run `git difftool -y -t docdiff -- budget.xlsx`.
`docdiff git status` shows what is configured, and `docdiff git uninstall [--global]` removes only what was added. Running install twice is safe.

Git LFS: `docdiff check`, `docdiff ci` and the MCP `office_git_diff` tool read the real content of LFS-stored Office files (git's clean/smudge filters apply), not the pointer file.

## GitHub Action

Put this in `.github/workflows/office-review.yml`:

```yaml
name: Office file review
on:
  pull_request:
    paths: ["**/*.xlsx", "**/*.xlsm", "**/*.docx", "**/*.pptx"]
permissions:
  contents: read
  pull-requests: write
jobs:
  docdiff:
    runs-on: ubuntu-latest
    steps:
      - uses: actions/checkout@v4
        with: { fetch-depth: 0 }
      - uses: atg06/atg-docdiff@v1
        with:
          fail-on-warning: "false"   # "true" blocks merging risky spreadsheet edits
```

The action posts **one** comment on the pull request and updates it on every push (if a later push removes the Office changes, the comment says so). The comment shows warnings first, then a table of cell changes for each workbook and a diff for each document. Files that cannot be read are listed, and count as a failure when `fail-on-warning` is on. On pull requests from forks the token is read-only, so the report goes to the job summary instead. The action installs itself into its own virtual environment and does not change the Python used by your other steps.

Set `lang: tr` to get the report in Turkish (default `en`).

You can run the same report locally:

```bash
docdiff ci --base origin/main --format text   # everything changed vs main, incl. uncommitted and new files
```

## For AI agents (MCP)

`docdiff mcp` starts a read-only [MCP](https://modelcontextprotocol.io) server with three tools:

| Tool | What it does |
|---|---|
| `office_read` | A file as structured text: cells with formulas, paragraphs and tables, slides and notes. Argument: `lang` (`en` or `tr`) |
| `office_diff` | Semantic diff of two files (text / markdown / json). Arguments: `formatting` (boolean, default `false`), `lang` (`en` or `tr`) |
| `office_git_diff` | The file on disk compared with its version at a git revision (default `HEAD`), so an agent can check its own edits. Arguments: `formatting`, `lang` (same as above) |

**Claude Code**

```bash
claude mcp add docdiff -- docdiff mcp
```

**Claude Desktop / Cursor**: add this to `claude_desktop_config.json` or `.cursor/mcp.json`:

```json
{ "mcpServers": { "docdiff": { "command": "docdiff", "args": ["mcp"] } } }
```

(If `docdiff` is not on the app's PATH, use `"command": "python", "args": ["-m", "docdiff", "mcp"]`.)

Tip: add *"After editing an Office file, call `office_git_diff` and review the warnings"* to your agent instructions.

## Python API

```python
import docdiff

old, new = docdiff.load("v1.xlsx"), docdiff.load("v2.xlsx")
result = docdiff.diff_documents(old, new)
for w in result.warnings:
    print(w.code, w.where)        # e.g. formula-overwritten ['Budget!D5']
```

`docdiff a.xlsx b.xlsx -f json` gives the same data, with `old_formula` / `old_value` / `new_formula` / `new_value` for every cell change.

## How it works

* Each `.xlsx/.docx/.pptx` is a zip of XML parts. docdiff reads them with the standard library only. Large sheets are parsed as a stream, and both *transitional* and *strict* OOXML are supported.
* **Shared formulas.** Excel stores a formula copied down a column only once. docdiff expands every copy by shifting its relative references the same way Excel does. 400 randomly generated formulas are cross-checked against openpyxl's independent translator in the test suite.
* **Grouping.** A formula is compared in a position-independent (R1C1) form, so `=B2*C2 … =B500*C500` count as "the same formula" and collapse into one line.
* Values shown next to formulas are the results Excel or LibreOffice cached when the file was saved. docdiff never executes formulas.

## Safety

Office files come from email, the web and AI agents, so they are treated as **untrusted input**:

* Any DTD or entity declaration is refused before the real parse, by a separate pass of the same expat library, so no encoding trick can hide one. This blocks "billion laughs" and XXE attacks; real Office files never contain them.
* Memory is limited but not constant: the XML is parsed as a stream and empty rows are released as they are read, and other parts are capped in size and element count. The cell model used for the comparison is kept in memory, so memory grows with the number of cells (see Performance). Duplicate part names are refused.
* Zip limits apply: number of parts, size per part, total size and compression ratio. Sizes are enforced **while reading**, because sizes declared in the zip headers can lie.
* No macros run, no external links are followed, nothing is written next to your files, and nothing touches the network. (The one exception is the optional `ci --comment`, which calls the GitHub API.)
* Macros are reported, not shown: an added or changed macro project raises a `macros-changed` warning, and the report lists only module names and a hash of the project. The VBA code itself is never displayed.
* Content is shown, never obeyed: control characters (terminal escape sequences) and bidi overrides are displayed as `<U+001B>`, `<U+202E>`, and a newline inside a cell can never create a fake line in a report or in `git diff`.
* Markdown output escapes HTML, `$` math and `@mentions`, so a cell containing `<script>` or `@everyone` cannot inject anything into a PR comment. The bot only ever updates its own comment. The HTML report has a strict Content-Security-Policy. Its only script is the filter and search code of the report itself, allowed by its SHA-256 hash, and nothing is loaded from outside.

## Performance

Measured with v1.1: diffing two workbooks of **200,000 cells each** (20,000 rows × 10 columns, 60,000 formulas) took **~3.0 s median** (range 2.96–3.28 s, 5 runs) and **~210 MB** of memory in total, on a 2-vCPU Linux VM with Python 3.13, all features and safety checks on (`docdiff big1.xlsx big2.xlsx -q`). Typical workbooks finish in well under a second. QA measurements: inserting a column into a 100,000-row sheet took **~14 s** and **~760 MB**; 1M cells took **~15 s** and **~900 MB**.

Memory use grows with the number of cells, because the comparison keeps a cell model in memory. A QA measurement of a workbook with **1 million cells** took about **900 MB** and about **15 s**.

## Limitations

* `.xls/.doc/.ppt` (legacy binary formats) and password-protected files are not supported. Convert them to the modern format first.
* **Pivot tables** are not compared; their internals are ignored.
* **VBA code** is never shown. Only the module names and a hash of the macro project are reported.
* Cell formatting differences are reported only with `--formatting` (off by default, to avoid noise on re-saved files).
* The chart comparison covers titles, series names, ranges and cached values, not how a chart looks.
* `docdiff show` output keeps its labels in English.
* git's own hunk header shows the nearest sheet/slide line *above* the hunk; when a hunk starts with a header line, git may name the previous one. `git difftool -t docdiff` always names the right one.
* Values of formula cells are the results cached by the last app that saved the file. If a tool wrote formulas without calculating them, no result is shown.

## Development

```bash
git clone https://github.com/atg06/atg-docdiff && cd atg-docdiff
pip install -e ".[test]"
pytest
python scripts/make_examples.py   # regenerate examples/ (needs LibreOffice)
```

Contributions are welcome. See [CONTRIBUTING.md](CONTRIBUTING.md).

## License

Apache-2.0 © atg06
