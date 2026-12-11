# md2gost Agent Rules

## Scope

`md2gost` builds DOCX and PDF reports from Markdown with GOST 7.32-2017 defaults.

## Before a Change

- Read the affected code, `gost.yaml`, and related tests before editing.
- Use the project interpreter: `.venv/bin/python`.
- Run `.venv/bin/python build.py --doctor` when the task depends on external tools.
- Keep Markdown as the source of truth. Do not edit generated DOCX or PDF files in the repository.

## Change Rules

- Use test-driven development for code changes. Add one failing regression test, implement the smallest fix, then run the full suite.
- Keep `templates/reference.docx` unchanged during normal builds.
- Write documentation in simplified technical English.
- Keep generated artifacts outside the repository or in ignored directories.
- Do not change `gost.yaml` defaults, templates, or Lua filters without a targeted test.
- Do not commit, push, change remotes, or handle credentials unless the user asks.

## Verification

Run the checks that match the change:

```bash
.venv/bin/python -m compileall -q build.py scripts tests
.venv/bin/python -m unittest discover -v
.venv/bin/python build.py example/report.md --to all --outdir <temporary-output-dir>
.venv/bin/python scripts/validate_docx.py <temporary-output-dir>/report.docx
.venv/bin/python scripts/validate_pdf.py <temporary-output-dir>/report.pdf
```

For workflow changes, parse the YAML and run the equivalent local commands. Do not claim that GitHub Actions passed until a remote run is checked.

## Key Files

- `build.py`: CLI and build orchestration.
- `gost.yaml`: default report configuration.
- `skills/md2gost-setup/SKILL.md`: environment setup procedure.
- `skills/md2gost-usage/SKILL.md`: report build and validation procedure.
- `filters/`: Pandoc Lua filters.
- `scripts/postprocess_docx.py`: Word OOXML post-processing.
- `scripts/validate_docx.py`: DOCX semantic validation.
- `scripts/validate_pdf.py`: PDF readability validation.
- `tests/`: regression and integration tests.
