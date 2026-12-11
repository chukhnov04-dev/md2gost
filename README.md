# md2gost

`md2gost` builds DOCX and PDF reports from Markdown. It applies the default rules of GOST 7.32-2017.

The Markdown file is the source of truth. Rebuild the output after you change text, figures, tables, equations, or references.

## Output

The build can create:

- a DOCX file for Microsoft Word;
- a PDF file from XeLaTeX or LuaLaTeX;
- both files in one command.

The DOCX build adds Word fields for page numbers, captions, cross-references, headers, and contents. The PDF build uses `templates/gost.latex`.

## Requirements

Required for all builds:

- Python 3;
- Pandoc;
- packages from `requirements.txt`.

Required for DOCX page numbers in the contents:

- LibreOffice;
- Poppler `pdftotext`.

Required for PDF:

- XeLaTeX or LuaLaTeX;
- Poppler `pdfinfo`.

On Arch Linux, install the main tools with:

```bash
sudo pacman -S pandoc-cli libreoffice-fresh poppler \
  texlive-basic texlive-latexextra texlive-fontsrecommended \
  texlive-langcyrillic ttf-liberation
```

Create the Python environment:

```bash
python3 -m venv .venv
.venv/bin/pip install --requirement requirements.txt
```

Run an environment check before the first build:

```bash
.venv/bin/python build.py --doctor
```

The command checks external tools, Python packages, project files, the configuration, and the main font.

## Quick start

```bash
# Build DOCX.
.venv/bin/python build.py example/report.md

# Build PDF.
.venv/bin/python build.py example/report.md --to pdf

# Build DOCX and PDF.
.venv/bin/python build.py example/report.md --to all

# Use another configuration file.
.venv/bin/python build.py report.md --config department.yaml

# Write files to another directory.
.venv/bin/python build.py report.md --to all --outdir build
```

Useful build options:

```bash
# Stop one external command after 120 seconds.
.venv/bin/python build.py report.md --timeout 120

# Print external commands and their output.
.venv/bin/python build.py report.md --verbose

# Keep the temporary generated reference.docx.
.venv/bin/python build.py report.md --keep-temp
```

`--keep-temp` prints the directory path. Remove that directory after debugging.

## Validation

The build validates each generated output file automatically.

Run validation again when you need a separate check:

```bash
.venv/bin/python scripts/validate_docx.py report.docx
.venv/bin/python scripts/validate_pdf.py report.pdf
```

DOCX validation checks, among other items:

- readable DOCX package and Word XML;
- valid bookmark pairs and unique bookmark names;
- REF, PAGEREF, and internal hyperlink targets;
- image relationships;
- removed control tags and temporary TOC markers.

PDF validation checks that `pdfinfo` can read the file and reports at least one page.

## Configuration

`gost.yaml` contains report style settings. It controls:

- fonts and font sizes;
- page margins and paragraph formatting;
- heading numbering;
- header and footer fields;
- figure, table, and equation captions;
- cross-references;
- contents;
- title page data;
- bibliography settings.

The loader rejects invalid configuration before the build starts. It checks required sections, allowed values, numeric ranges, boolean values, and header slots.

Header slots can use:

```text
savedate
date
filename
author
none
text:Custom text
```

## Markdown input

Use Pandoc Markdown.

### Headings

```markdown
# [-] Introduction

# Main section

## Subsection
```

`[-]` marks an unnumbered heading. Use it for structural parts such as Introduction, Conclusion, and References.

### Figures, tables, and equations

```markdown
![Signal spectrum](img/spectrum.png){#fig:spectrum width=70%}

| Parameter | Value |
|---|---|
| Number of elements | 8 |

Table: Array parameters {#tbl:params}

$$\Delta\varphi = \frac{2\pi d \cos\theta}{\lambda}$$ {#eq:phase}
```

Use these references:

```markdown
[@fig:spectrum]     # Figure 3
[-@fig:spectrum]    # 3
[@tbl:params]       # Table 1
[-@eq:phase]        # (2)
```

Write the Russian grammatical form yourself. For example, write `on Figure [-@fig:spectrum]` in the required language form.

### Bibliography

Store sources in a BibTeX file. Configure its file name and CSL file in `gost.yaml`.

```markdown
# References

::: {#refs}
:::
```

This block sets the position of the generated reference list.

### Title page

Keep stable title page data in `gost.yaml`. Put report-specific data in the YAML metadata of the Markdown file:

```markdown
---
title: "Laboratory report"
title_page:
  discipline: "Information technologies"
  topic: "Markdown report generation"
  signatures:
    - role: "Prepared by"
      position: "Student"
      name: "I. I. Ivanov"
    - role: "Checked by"
      position: "Associate professor"
      name: "P. P. Petrov"
---
```

Use `title_page: false` to disable the title page for one file.

## Word fields and contents

DOCX captions use Word `SEQ` fields. DOCX cross-references use Word `REF` fields. The contents uses `PAGEREF` fields and hyperlinks.

The build fills contents page numbers from a temporary LibreOffice PDF layout. Microsoft Word can use a slightly different layout. Open the DOCX in Word and update fields with `Ctrl+A`, then `F9`, when you edit the document in Word.

For a large manual edit, update fields twice. The first pass updates `SEQ`. The second pass updates dependent `REF` fields.

## Tests

Run all tests:

```bash
.venv/bin/python -m unittest discover -v
```

The test suite builds DOCX and PDF files, checks configuration errors, and checks generated document semantics.

## CI

GitHub Actions installs the document toolchain, runs the test suite, builds the example in DOCX and PDF, validates DOCX, and checks both output files.

## Project structure

```text
build.py                     Main command.
gost.yaml                    Default report configuration.
filters/gost.lua             Captions, labels, and cross-references.
filters/headings.lua         Unnumbered heading marks for DOCX.
filters/latex_tables.lua     PDF table formatting.
scripts/make_reference.py    DOCX style template generator.
scripts/postprocess_docx.py  DOCX post-processing.
scripts/validate_docx.py     DOCX semantic validator.
scripts/validate_pdf.py      PDF validator.
scripts/title_page.py        Title page data loader.
templates/gost.latex         PDF template.
example/                     Example report, bibliography, and images.
```

## Limits

- LibreOffice and Microsoft Word can place page breaks differently.
- Complex tables with merged cells need manual DOCX editing.
- `by_section` caption numbering uses Word fields. LibreOffice can show an error for these fields. Microsoft Word updates them correctly.
- The current title page supports the report form used by the example. Other institutional forms need a separate template.
- The build does not add the text `Continuation of table N` to a table split across pages.
