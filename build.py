#!/usr/bin/env python3
"""Сборка документа из Markdown по ГОСТ 7.32-2017.

    python3 build.py example/report.md                 # → report.docx
    python3 build.py example/report.md --to pdf        # → report.pdf (LaTeX)
    python3 build.py example/report.md --to all        # оба формата
    python3 build.py example/report.md --config my.yaml

Источник правды — Markdown; docx и pdf пересобираются из него целиком,
поэтому нумерация рисунков, таблиц, формул и источников всегда согласована.
"""
import argparse
import shutil
import subprocess
import sys
import tempfile
from collections.abc import Mapping
from pathlib import Path

import yaml

ROOT = Path(__file__).resolve().parent
sys.path.insert(0, str(ROOT / "scripts"))

import title_page  # noqa: E402


def mm(value_cm) -> str:
    return f"{float(value_cm) * 10:g}mm"


class ConfigError(ValueError):
    """The user configuration cannot be used."""


REQUIRED_SECTIONS = (
    "document", "font", "page", "paragraph", "heading", "header", "footer",
    "figure", "table", "equation", "crossref", "contents", "title_page",
    "bibliography",
)

REQUIRED_SETTINGS = {
    "document": ("author", "title"),
    "font": ("family", "mono", "size_pt", "size_pt_small"),
    "page": ("margin_left_cm", "margin_right_cm", "margin_top_cm", "margin_bottom_cm"),
    "paragraph": ("line_spacing", "first_line_indent_cm", "justify"),
    "figure": ("caption_template", "numbering", "ref_word"),
    "table": ("caption_template", "numbering", "ref_word"),
    "equation": ("numbering", "number_template", "ref_word"),
}

ENUM_SETTINGS = {
    "footer.page_number_align": ("left", "center", "right"),
    "figure.numbering": ("continuous", "by_section"),
    "table.numbering": ("continuous", "by_section"),
    "equation.numbering": ("continuous", "by_section"),
}

NUMERIC_SETTINGS = (
    "font.size_pt", "font.size_pt_small",
    "page.margin_left_cm", "page.margin_right_cm",
    "page.margin_top_cm", "page.margin_bottom_cm",
    "paragraph.line_spacing", "paragraph.first_line_indent_cm",
    "header.font_size_pt", "footer.font_size_pt",
    "figure.border_width_pt", "table.border_width_pt",
    "heading.number_depth", "contents.depth",
    "title_page.gap_before_title_pt", "title_page.gap_before_signatures_pt",
)


def load_cfg(path: Path) -> dict:
    try:
        cfg = yaml.safe_load(path.read_text(encoding="utf-8"))
    except (OSError, yaml.YAMLError) as exc:
        raise ConfigError(str(exc)) from exc
    if not isinstance(cfg, Mapping):
        raise ConfigError("root must be a mapping")
    cfg = dict(cfg)
    for section in REQUIRED_SECTIONS:
        if section not in cfg:
            raise ConfigError(f"missing required section '{section}'")
        if not isinstance(cfg[section], Mapping):
            raise ConfigError(f"section '{section}' must be a mapping")
    for section, settings in REQUIRED_SETTINGS.items():
        for setting in settings:
            if setting not in cfg[section]:
                raise ConfigError(f"missing required setting '{section}.{setting}'")
    for setting_path, values in ENUM_SETTINGS.items():
        section, setting = setting_path.split(".", 1)
        if cfg[section].get(setting) not in values:
            raise ConfigError(f"{setting_path} must be one of: {', '.join(values)}")
    for setting_path in NUMERIC_SETTINGS:
        section, setting = setting_path.split(".", 1)
        value = cfg[section].get(setting)
        if isinstance(value, bool) or not isinstance(value, (int, float)):
            raise ConfigError(f"{setting_path} must be a number")
    return cfg


def filter_meta(cfg: dict) -> list:
    """Параметры, которые читает filters/gost.lua."""
    g = [
        ("gost.figure_caption", cfg["figure"]["caption_template"]),
        ("gost.table_caption", cfg["table"]["caption_template"]),
        ("gost.equation_number", cfg["equation"]["number_template"]),
        ("gost.figure_numbering", cfg["figure"]["numbering"]),
        ("gost.table_numbering", cfg["table"]["numbering"]),
        ("gost.equation_numbering", cfg["equation"]["numbering"]),
        ("gost.figure_word", cfg["figure"]["ref_word"]),
        ("gost.table_word", cfg["table"]["ref_word"]),
        ("gost.equation_word", cfg["equation"]["ref_word"]),
    ]
    g.append(("gost.unnumbered_tag", cfg["heading"].get("unnumbered_tag", "[-]")))
    g.append(("gost.uppercase_level1",
              "true" if cfg["heading"].get("uppercase_level1", False) else "false"))
    g.append(("gost.table_border",
              "true" if cfg["table"].get("border", True) else "false"))
    out = []
    for k, v in g:
        out += ["-M", f"{k}={v}"]
    return out


def toc_args(cfg: dict) -> list:
    """Автособираемое содержание — поле Word, обновляется по F9."""
    t = cfg.get("contents", {})
    if not t.get("enabled"):
        return []
    args = ["--toc", f"--toc-depth={t.get('depth', 2)}"]
    title = t.get("heading")
    if title:
        args += ["-M", f"toc-title={title}"]
    return args


def bib_args(cfg: dict, src: Path) -> list:
    bib_name = cfg["bibliography"].get("file")
    if not bib_name:
        return []
    bib = (src.parent / bib_name)
    if not bib.exists():
        bib = ROOT / bib_name
    if not bib.exists():
        print(f"  библиография не найдена ({bib_name}) — ссылки [1] собраны не будут")
        return []
    args = ["--citeproc", f"--bibliography={bib}"]
    csl_name = cfg["bibliography"].get("csl")
    if csl_name:
        for candidate in (src.parent / csl_name, ROOT / "templates" / csl_name, ROOT / csl_name):
            if candidate.exists():
                args.append(f"--csl={candidate}")
                break
        else:
            print(f"  стиль {csl_name} не найден — citeproc возьмёт стиль по умолчанию")
    if cfg["bibliography"].get("link_citations", True):
        args += ["-M", "link-citations=true"]
    heading = cfg["bibliography"].get("heading")
    if heading:
        args += ["-M", f"reference-section-title={heading}"]
    return args


HEADER_SLOT_TEX = {
    "savedate": r"\today",          # дата сборки файла
    "date": r"\today",
    "filename": None,               # подставляется именем файла
    "author": None,                 # с титульного листа, иначе из конфига
    "none": "",
}


def font_installed(name: str) -> bool:
    """Есть ли такое семейство в системе (для LaTeX это критично)."""
    if not name or not shutil.which("fc-list"):
        return False
    res = subprocess.run(["fc-list", ":", "family"], capture_output=True, text=True)
    families = set()
    for line in res.stdout.splitlines():
        for part in line.split(","):
            families.add(part.strip().lower())
    return name.strip().lower() in families


def pick_font(primary: str, fallback: str, last_resort: str) -> str:
    for candidate in (primary, fallback, last_resort):
        if candidate and font_installed(candidate):
            if candidate != primary:
                print(f"  шрифт «{primary}» не установлен, беру «{candidate}»")
            return candidate
    return primary


TEX_SPECIAL = {"\\": r"\textbackslash{}", "&": r"\&", "%": r"\%", "$": r"\$",
               "#": r"\#", "_": r"\_", "{": r"\{", "}": r"\}",
               "~": r"\textasciitilde{}", "^": r"\textasciicircum{}"}


def tex_escape(text) -> str:
    out = "".join(TEX_SPECIAL.get(ch, ch) for ch in str(text))
    return out.replace("\n", r"\\")


def latex_title_page(tp: dict) -> str:
    """Титульный лист для шаблона gost.latex (переменная gosttitlepage).

    Страница считается первой, но номер на ней не печатается; город и год
    прижаты к низу листа через \\vfill.
    """
    e = tex_escape
    top = [e(x) for x in tp["organization"]]
    top += [e(tp[k]) for k in ("faculty", "department") if tp.get(k)]
    lines = [r"\thispagestyle{empty}", r"\begin{singlespace}",
             r"\begin{center}", "\\par\n".join(top), r"\end{center}"]
    if tp.get("udk"):
        lines += [r"\medskip", r"\noindent УДК " + e(tp["udk"]) + r"\par"]
    lines += [r"\vfill", r"\begin{center}", e(tp.get("work_type", "ОТЧЁТ")) + r"\par"]
    if tp.get("discipline"):
        lines += [r"по дисциплине:\par", "«" + e(tp["discipline"]) + r"»\par"]
    if tp.get("topic"):
        lines += [r"на тему:\par", "«" + e(tp["topic"]) + r"»\par"]
    lines += [r"\end{center}", r"\vfill"]
    for i, s in enumerate(tp["signatures"]):
        if i:
            lines.append(r"\medskip")
        lines += [r"\noindent " + e(s.get("role", "")) + r"\par",
                  r"\noindent " + e(s.get("position", "")) + r"\ \hrulefill\ "
                  + e(s.get("name", "")) + r"\par"]
    city_year = " ".join(x for x in (tp.get("city", ""), tp["year"]) if x)
    lines += [r"\vfill", r"\begin{center}" + e(city_year) + r"\end{center}",
              r"\end{singlespace}", r"\newpage"]
    return "\n".join(lines)


def latex_vars(cfg: dict, src: Path) -> list:
    tp = title_page.load(cfg, src)
    author = title_page.author(cfg, tp)
    f = cfg["font"]
    p = cfg["page"]
    v = {
        "gostfont": pick_font(f["family"], f.get("fallback", ""), "FreeSerif"),
        "gostmono": pick_font(f.get("mono", ""), "Liberation Mono", "FreeMono"),
        "fontsize": f"{int(f['size_pt'])}pt",
        "gostleft": mm(p["margin_left_cm"]),
        "gostright": mm(p["margin_right_cm"]),
        "gosttop": mm(p["margin_top_cm"]),
        "gostbottom": mm(p["margin_bottom_cm"]),
        "gostspacing": str(cfg["paragraph"]["line_spacing"]),
        "gostindent": mm(cfg["paragraph"]["first_line_indent_cm"]),
        "gostpagealign": {"left": "L", "center": "C", "right": "R"}[
            cfg["footer"].get("page_number_align", "center")],
        "gostheadrule": "0.4pt" if cfg["header"].get("rule", True) else "0pt",
        # нумерация разделов: счётчики LaTeX или номер уже в тексте заголовка
        "gostsecnum": str(cfg["heading"].get("number_depth", 3))
                      if cfg["heading"].get("auto_number") else "-1",
        "gostsectionbreak": "true" if cfg["heading"].get("page_break_before_level1", True) else "",
    }

    def slot(key):
        spec = cfg["header"].get(key, "none") or "none"
        if spec.startswith("text:"):
            return spec[5:]
        if spec == "filename":
            return src.stem.replace("_", r"\_")
        if spec == "author":
            return tex_escape(author)
        return HEADER_SLOT_TEX.get(spec, "")

    if cfg["header"].get("enabled", True):
        v["gostheaderleft"] = slot("left")
        v["gostheadercenter"] = slot("center")
        v["gostheaderright"] = slot("right")
    else:
        v["gostheaderleft"] = v["gostheadercenter"] = v["gostheaderright"] = ""

    if cfg["figure"].get("border", True):
        v["gostfigureborder"] = "true"
        v["gostborderwidth"] = f"{float(cfg['figure']['border_width_pt']):g}pt"

    args = []
    for k, val in v.items():
        if val != "":
            args += ["-V", f"{k}={val}"]
    args += ["-V", f"author={author}"]
    if tp:
        args += ["-V", f"gosttitlepage={latex_title_page(tp)}"]
    return args


def run(cmd: list, quiet=False):
    res = subprocess.run(cmd, capture_output=True, text=True)
    if res.returncode != 0:
        sys.stderr.write(res.stdout + res.stderr)
        raise SystemExit(f"не удалось выполнить: {' '.join(str(c) for c in cmd[:3])} …")
    if res.stderr.strip() and not quiet:
        for line in res.stderr.strip().splitlines():
            if "WARNING" in line and "not found" in line:
                print("  " + line.strip())
    return res


def build_docx(src: Path, out: Path, cfg: dict, cfg_path: Path):
    with tempfile.TemporaryDirectory(prefix="md2gost-reference-") as tmp_name:
        ref = Path(tmp_name) / "reference.docx"
        print("  создаю шаблон стилей…")
        run([sys.executable, "-W", "ignore",
             str(ROOT / "scripts" / "make_reference.py"), str(cfg_path), str(ref)])

        cmd = ["pandoc", str(src),
               "--lua-filter", str(ROOT / "filters" / "gost.lua"),
               *filter_meta(cfg),
               *bib_args(cfg, src),
               # после citeproc: метит и заголовок списка литературы, если его добавил citeproc
               "--lua-filter", str(ROOT / "filters" / "headings.lua"),
               f"--reference-doc={ref}",
               "--resource-path", str(src.parent),
               # номера заголовков ставит список Word (postprocess_docx.py), не pandoc:
               # иначе они впечатались бы в текст и не пересчитывались
               *toc_args(cfg),
               # автора в свойства файла пишет postprocess_docx.py; через -M pandoc
               # вывел бы его ещё и абзацем в начале документа
               "-o", str(out)]
        run(cmd)
    run([sys.executable, "-W", "ignore",
         str(ROOT / "scripts" / "postprocess_docx.py"), str(out), str(cfg_path), str(src)])
    return out


def build_pdf(src: Path, out: Path, cfg: dict):
    engine = shutil.which("xelatex") or shutil.which("lualatex")
    if engine is None:
        raise SystemExit("нужен xelatex или lualatex (пакет texlive)")
    cmd = ["pandoc", str(src),
           "--lua-filter", str(ROOT / "filters" / "gost.lua"),
           *filter_meta(cfg),
           *bib_args(cfg, src),
           # после citeproc: таблица уходит в сырой LaTeX, ссылки в ней уже подставлены
           "--lua-filter", str(ROOT / "filters" / "latex_tables.lua"),
           f"--template={ROOT / 'templates' / 'gost.latex'}",
           f"--pdf-engine={Path(engine).name}",
           "--resource-path", str(src.parent),
           *toc_args(cfg),
           *latex_vars(cfg, src),
           "-o", str(out)]
    run(cmd)
    return out


def main():
    ap = argparse.ArgumentParser(description="Markdown → docx/pdf по ГОСТ 7.32-2017")
    ap.add_argument("source", help="исходный .md")
    ap.add_argument("--to", default="docx", choices=["docx", "pdf", "all"])
    ap.add_argument("--config", default=str(ROOT / "gost.yaml"))
    ap.add_argument("--outdir", default=None)
    args = ap.parse_args()

    src = Path(args.source).resolve()
    if not src.exists():
        raise SystemExit(f"нет файла {src}")
    cfg_path = Path(args.config).resolve()
    try:
        cfg = load_cfg(cfg_path)
    except ConfigError as exc:
        raise SystemExit(f"invalid configuration: {exc}") from exc
    outdir = Path(args.outdir).resolve() if args.outdir else src.parent
    outdir.mkdir(parents=True, exist_ok=True)

    targets = ["docx", "pdf"] if args.to == "all" else [args.to]
    for t in targets:
        out = outdir / f"{src.stem}.{t}"
        print(f"{src.name} → {out.name}")
        if t == "docx":
            build_docx(src, out, cfg, cfg_path)
        else:
            build_pdf(src, out, cfg)
        print(f"  готово: {out}")


if __name__ == "__main__":
    main()
