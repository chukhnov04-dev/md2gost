---
name: md2gost-usage
description: Build and validate reports with md2gost.
version: 0.1.0
author: Ilya Chukhnov, Hermes Agent
license: MIT
platforms: [linux, macos, windows]
metadata:
  hermes:
    tags: [md2gost, markdown, docx, pdf, reports]
    related_skills: []
---

# md2gost Usage Skill

Build a report from Markdown and verify the generated DOCX and PDF files. Use the project configuration as the source of formatting rules.

## When to Use

- A user wants a DOCX, PDF, or both from a Markdown report.
- A user needs to use another `gost.yaml` configuration.
- A user needs to diagnose a failed report build.

Do not use for environment installation. Use `md2gost-setup` for that task.

## Prerequisites

- Run commands from the repository root.
- Use `.venv/bin/python`.
- Run `build.py --doctor` first when external tool availability is unknown.

## Procedure

1. Inspect the Markdown file, referenced images, bibliography file, and configuration path with `read_file` and `search_files` before building.
2. Use `terminal` to build the required output:
   - DOCX: `.venv/bin/python build.py report.md --to docx`
   - PDF: `.venv/bin/python build.py report.md --to pdf`
   - Both: `.venv/bin/python build.py report.md --to all`
3. Use `--outdir <directory>` to keep generated files outside the source directory when the user requests a clean checkout.
4. Use `terminal` to run `scripts/validate_docx.py` for DOCX and `scripts/validate_pdf.py` for PDF. The normal build already runs both checks, but separate validation is useful after manual file transfer.
5. For a failed external command, repeat the same build with `--verbose`. Use `--keep-temp` to inspect the generated `reference.docx`. Use `--timeout <seconds>` only when the normal limit is unsuitable.
6. When the user edits the final DOCX in Microsoft Word, instruct them to use `Ctrl+A`, then `F9`. Use a second `F9` pass after large caption changes so `REF` fields read updated `SEQ` values.

## Quick Reference

```text
.venv/bin/python build.py --doctor
.venv/bin/python build.py report.md --to all --outdir build
.venv/bin/python build.py report.md --config department.yaml
.venv/bin/python build.py report.md --verbose --keep-temp
.venv/bin/python scripts/validate_docx.py build/report.docx
.venv/bin/python scripts/validate_pdf.py build/report.pdf
```

## Pitfalls

- Use `[-]` for an unnumbered structural heading, such as Introduction or Conclusion.
- Use Pandoc labels `fig:`, `tbl:`, and `eq:` for figures, tables, and equations.
- Keep bibliography placement with the `{#refs}` block when the reference list must appear before appendices.
- Do not expect LibreOffice and Microsoft Word to give identical page numbers in the contents.
- Do not edit a generated file and then rebuild from Markdown unless the manual edit is intentionally disposable.

## Verification

A build is complete only when every requested file exists and its matching validator reports `OK`.
