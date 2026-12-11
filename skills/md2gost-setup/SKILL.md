---
name: md2gost-setup
description: Set up md2gost on a new machine.
version: 0.1.0
author: Ilya Chukhnov, Hermes Agent
license: MIT
platforms: [linux, macos, windows]
metadata:
  hermes:
    tags: [md2gost, markdown, docx, pdf, setup]
    related_skills: []
---

# md2gost Setup Skill

Set up and verify an existing `md2gost` checkout. Do not create a new repository, change a remote, push commits, or request credentials unless the user asks.

## When to Use

- A user installs or clones `md2gost` on a new machine.
- A user needs to restore the build environment.
- `build.py --doctor` reports a missing dependency.

Do not use for ordinary report builds after setup is complete. Use `md2gost-usage` instead.

## Prerequisites

- An existing checkout with `build.py`, `requirements.txt`, and `gost.yaml`.
- Python 3.
- Network access only when Python packages or system tools are missing.

## Procedure

1. Use `terminal` to inspect `git status --short --branch`, `git remote -v`, and the repository root. Preserve the existing history and remote configuration.
2. Use `terminal` to create `.venv` only when it does not exist. Install `requirements.txt` with `.venv/bin/pip install --requirement requirements.txt`.
3. Use `terminal` to run `.venv/bin/python build.py --doctor`. Record every missing tool separately.
4. Install only the missing system tools with the operating system package manager. Required tools depend on output type: Pandoc for all output; LibreOffice and `pdftotext` for DOCX contents page numbers; XeLaTeX or LuaLaTeX and `pdfinfo` for PDF.
5. Use `terminal` to run `.venv/bin/python -m unittest discover -v`. The suite must pass.
6. Use `terminal` to build `example/report.md` with `--to all` into a temporary output directory. Run both validators on the generated files.

## Pitfalls

- Microsoft Word and LibreOffice can place page breaks differently. LibreOffice page numbers in the contents are an initial layout, not a guarantee of Word pagination.
- Times New Roman can be absent on Linux. The PDF build can use the configured fallback font.
- Do not put GitHub tokens in remote URLs, project files, or chat. Configure a credential helper, GitHub CLI, or SSH separately.
- Do not write generated DOCX or PDF files into tracked project paths.

## Verification

Setup is complete only when all conditions are true:

- `build.py --doctor` returns `environment: OK`.
- The full unit and integration suite passes.
- The example creates `report.docx` and `report.pdf`.
- `validate_docx.py` and `validate_pdf.py` both return `OK`.
