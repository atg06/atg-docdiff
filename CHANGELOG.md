# Changelog

## 1.1.0

- Turkish interface: choose with `--lang en|tr` or `DOCDIFF_LANG`; without either, the system language is used. Report text, warnings and messages are translated. JSON keys stay in English, and JSON output gains `lang` and a translated `summary`. The GitHub Action has a `lang` input.
- Excel: inserted and deleted columns are aligned like rows, and formula references move as they do in Excel.
- Excel: `--formatting` reports number format, bold/italic, font colour and fill changes (off by default).
- Excel: changes to data validation and conditional formatting are reported; removing a validation rule raises a `validation-removed` warning.
- Excel and PowerPoint: chart titles, series names and series ranges are compared.
- Macros: an added or changed macro project in `.xlsm`, `.docm` or `.pptm` raises a `macros-changed` warning. Macro code is never run or shown; only module names and a hash are reported.
- Impact analysis: for each changed input cell, the formulas that read it are listed, including other sheets and the next level. Shown in all output formats and in JSON as `impacts`.
- Word: form fields (checkboxes, dropdowns, content controls) are compared.
- Word and PowerPoint: an image whose content changes while its alt text stays the same is reported.
- HTML report: filter by change type, collapse sections and search. The report is complete with JavaScript turned off.
- MCP tools accept `formatting` and `lang` arguments.
- A Windows `docdiff.exe` is attached to each release. It is not yet verified on a Windows runner.

## 1.0.0

First public release.

- Semantic, cell-level diff for Excel workbooks (values, formulas, shared formulas, dates, sheets, names, tables, merged ranges, comments)
- Risk warnings: formula overwritten by a value, new error values, `#REF!`, hard-coded numbers, external links, hidden/removed sheets
- Word and PowerPoint diffs with word-level highlighting, tracked changes, notes, comments
- Output as terminal text, Markdown, JSON and self-contained HTML
- `docdiff git install` for `git diff` / `git log -p` / `git difftool`
- `docdiff ci` + GitHub Action with a single, self-updating PR comment
- Git LFS support for check, ci and the MCP server
- Read-only MCP server (`docdiff mcp`) for AI agents
- `docdiff check` + pre-commit hook: block commits that contain risky spreadsheet edits
- SmartArt text (Word, PowerPoint), Word content controls inside tables
- Excel: inserted and deleted rows are aligned (`1 row(s) inserted at N`), formula references shift as in Excel, and no false warnings follow; column insert/delete is not aligned yet
- Excel: hidden rows and columns are reported, with a `hidden-rows` warning when they become hidden
- Excel: hard-coded number warning excludes DATE/TIME/EDATE/EOMONTH arguments, compares numbers by value and counts repeated multipliers; a defined name that points to `#REF!` is warned
- Word: bullet and numbered list items are told apart; headers and footers are named by type (e.g. `Header (default)`); tracked changes inside headers, footers and notes are flagged
- PowerPoint: inserting or deleting a slide no longer marks the following slides as changed
- `docdiff ci`: uses the merge base when `--head` is missing, skips Office lock files (`~$...`), lists errors first
- `docdiff check`: a file that exists neither on disk nor in HEAD is an error (exit 2)
- `--max-lines` applies to the total number of changed lines; the HTML report is unlimited by default
- ZWNJ and ZWJ characters are no longer flagged; bidi and other control characters still are
- Global git attributes file that is a symlink (dotfile managers) is written through; symlinks inside a repository are refused
- Zero dependencies; hardened against zip bombs, XML entity attacks (any encoding),
  memory exhaustion, terminal-escape / bidi injection and PR-comment hijacking
