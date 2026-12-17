# Contributing

Thanks for helping! Bug reports with a sample file are the most valuable contribution.

## Reporting a bug

1. Run `docdiff show yourfile.xlsx` and `DOCDIFF_DEBUG=1 docdiff a.xlsx b.xlsx`.
2. Open an issue with the output and, if you can share it, a **minimal** file that reproduces the problem.
   Please remove confidential data first: issues are public.

## Development

```bash
pip install -e ".[test]"
pytest
```

* Keep the runtime **dependency-free** (standard library only). Test-only dependencies are fine.
* Every fix comes with a test. For format quirks, add a hand-built package in `tests/builders.py` style
  so the test controls the exact XML.
* Untrusted input rules: never execute content, never follow external links, never write next to user files.
* `python scripts/make_examples.py` regenerates `examples/` (needs LibreOffice).
