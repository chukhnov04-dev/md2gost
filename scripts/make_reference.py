#!/usr/bin/env python3
"""Собирает reference.docx — документ-шаблон со стилями Word по ГОСТ.

Берёт стандартный шаблон pandoc и переписывает в нём шрифты, интервалы,
поля страницы и колонтитулы согласно gost.yaml. Pandoc при сборке подставит
текст в эти стили, поэтому в итоговом файле они остаются живыми и
правятся в Word как обычно.
"""
import sys
from pathlib import Path

from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT, WD_TAB_LEADER
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
from docx.shared import Cm, Pt, RGBColor

from gost_config import ConfigError, load_config

CM = Cm


def _set_font(style, name, size_pt, *, bold=None, color=None, italic=False):
    f = style.font
    f.name = name
    f.size = Pt(size_pt)
    if bold is not None:
        f.bold = bold
    if italic is not None:
        f.italic = italic
    if color is not None:
        f.color.rgb = RGBColor.from_string(color)
    rpr = style.element.get_or_add_rPr()
    rfonts = rpr.find(qn("w:rFonts"))
    if rfonts is None:
        rfonts = OxmlElement("w:rFonts")
        rpr.append(rfonts)
    for attr in ("w:asciiTheme", "w:hAnsiTheme", "w:cstheme", "w:eastAsiaTheme"):
        if rfonts.get(qn(attr)) is not None:
            del rfonts.attrib[qn(attr)]
    for attr in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
        rfonts.set(qn(attr), name)
    for col in rpr.findall(qn("w:color")):
        if col.get(qn("w:themeColor")) is not None:
            del col.attrib[qn("w:themeColor")]
    # язык текста — русский, иначе Word проверяет орфографию по-английски
    lang = rpr.find(qn("w:lang"))
    if lang is None:
        lang = OxmlElement("w:lang")
        rpr.append(lang)
    lang.set(qn("w:val"), "ru-RU")


def _set_para(style, *, spacing=None, first_indent=None, align=None,
              space_before=0, space_after=0, keep_with_next=None):
    pf = style.paragraph_format
    if spacing is not None:
        pf.line_spacing = spacing
    if first_indent is not None:
        pf.first_line_indent = Cm(first_indent)
    if align is not None:
        pf.alignment = align
    pf.space_before = Pt(space_before)
    pf.space_after = Pt(space_after)
    if keep_with_next is not None:
        pf.keep_with_next = keep_with_next


def _field(paragraph, instr, placeholder="", size_pt=10, font="Times New Roman"):
    """Вставляет поле Word (PAGE, FILENAME, SAVEDATE, AUTHOR…)."""
    fld = OxmlElement("w:fldSimple")
    fld.set(qn("w:instr"), instr)
    run = OxmlElement("w:r")
    rpr = OxmlElement("w:rPr")
    rfonts = OxmlElement("w:rFonts")
    for attr in ("w:ascii", "w:hAnsi", "w:cs"):
        rfonts.set(qn(attr), font)
    rpr.append(rfonts)
    sz = OxmlElement("w:sz")
    sz.set(qn("w:val"), str(int(size_pt * 2)))
    rpr.append(sz)
    run.append(rpr)
    t = OxmlElement("w:t")
    t.text = placeholder
    run.append(t)
    fld.append(run)
    paragraph._p.append(fld)


def _text(paragraph, text, size_pt=10, font="Times New Roman"):
    run = paragraph.add_run(text)
    run.font.size = Pt(size_pt)
    run.font.name = font
    rpr = run._r.get_or_add_rPr()
    rfonts = rpr.find(qn("w:rFonts"))
    if rfonts is None:
        rfonts = OxmlElement("w:rFonts")
        rpr.append(rfonts)
    for attr in ("w:ascii", "w:hAnsi", "w:cs"):
        rfonts.set(qn(attr), font)


def _tab(paragraph):
    run = paragraph.add_run()
    run._r.append(OxmlElement("w:tab"))


# порядок дочерних элементов w:pPr задан схемой; pBdr стоит перед shd и tabs
_PPR_AFTER_PBDR = ("w:shd", "w:tabs", "w:suppressAutoHyphens", "w:kinsoku",
                   "w:wordWrap", "w:overflowPunct", "w:topLinePunct",
                   "w:autoSpaceDE", "w:autoSpaceDN", "w:bidi", "w:adjustRightInd",
                   "w:snapToGrid", "w:spacing", "w:ind", "w:contextualSpacing",
                   "w:mirrorIndents", "w:suppressOverlap", "w:jc", "w:textDirection",
                   "w:textAlignment", "w:textboxTightWrap", "w:outlineLvl",
                   "w:divId", "w:cnfStyle")


def _bottom_rule(paragraph):
    ppr = paragraph._p.get_or_add_pPr()
    borders = OxmlElement("w:pBdr")
    bottom = OxmlElement("w:bottom")
    bottom.set(qn("w:val"), "single")
    bottom.set(qn("w:sz"), "6")
    bottom.set(qn("w:space"), "1")
    bottom.set(qn("w:color"), "000000")
    borders.append(bottom)
    anchor = None
    for tag in _PPR_AFTER_PBDR:
        found = ppr.find(qn(tag))
        if found is not None:
            anchor = found
            break
    if anchor is None:
        ppr.append(borders)
    else:
        anchor.addprevious(borders)


# порядок дочерних элементов w:tblPr задан схемой; tblBorders стоит перед ними
_TBLPR_AFTER_BORDERS = ("w:shd", "w:tblLayout", "w:tblCellMar", "w:tblLook",
                        "w:tblCaption", "w:tblDescription")


def _table_grid(style, width_pt):
    """Внешняя рамка и линии между ячейками у табличного стиля."""
    tblpr = style.element.find(qn("w:tblPr"))
    if tblpr is None:
        tblpr = OxmlElement("w:tblPr")
        style.element.append(tblpr)
    for old in tblpr.findall(qn("w:tblBorders")):
        tblpr.remove(old)
    borders = OxmlElement("w:tblBorders")
    for side in ("top", "left", "bottom", "right", "insideH", "insideV"):
        b = OxmlElement(f"w:{side}")
        b.set(qn("w:val"), "single")
        b.set(qn("w:sz"), str(int(round(width_pt * 8))))  # в восьмых долях пункта
        b.set(qn("w:space"), "0")
        b.set(qn("w:color"), "000000")
        borders.append(b)
    anchor = None
    for tag in _TBLPR_AFTER_BORDERS:
        anchor = tblpr.find(qn(tag))
        if anchor is not None:
            break
    if anchor is None:
        tblpr.append(borders)
    else:
        anchor.addprevious(borders)


FIELD_INSTR = {
    "savedate": ' SAVEDATE \\@ "{fmt}" ',
    "date": ' DATE \\@ "{fmt}" ',
    "filename": " FILENAME ",
    "author": " AUTHOR ",
}


def _slot(paragraph, spec, cfg, font, size):
    """Один элемент колонтитула: поле, произвольный текст или ничего."""
    if not spec or spec == "none":
        return
    if spec.startswith("text:"):
        _text(paragraph, spec[5:], size, font)
        return
    instr = FIELD_INSTR.get(spec)
    if instr is None:
        _text(paragraph, spec, size, font)
        return
    fmt = cfg["header"].get("date_format", "dd.MM.yyyy")
    placeholder = {"savedate": "00.00.0000", "date": "00.00.0000",
                   "filename": "файл.docx", "author": cfg["document"]["author"]}[spec]
    _field(paragraph, instr.format(fmt=fmt), placeholder, size, font)


def build(cfg: dict, base: Path, out: Path):
    doc = Document(str(base))
    font = cfg["font"]["family"]
    size = cfg["font"]["size_pt"]
    small = cfg["font"]["size_pt_small"]
    spacing = cfg["paragraph"]["line_spacing"]
    indent = cfg["paragraph"]["first_line_indent_cm"]
    justify = WD_ALIGN_PARAGRAPH.JUSTIFY if cfg["paragraph"]["justify"] else WD_ALIGN_PARAGRAPH.LEFT

    # --- поля страницы ---
    sec = doc.sections[0]
    if sec.page_width is None or sec.page_height is None:
        sec.page_width = Cm(21.0)        # A4
        sec.page_height = Cm(29.7)
    sec.left_margin = Cm(cfg["page"]["margin_left_cm"])
    sec.right_margin = Cm(cfg["page"]["margin_right_cm"])
    sec.top_margin = Cm(cfg["page"]["margin_top_cm"])
    sec.bottom_margin = Cm(cfg["page"]["margin_bottom_cm"])
    sec.header_distance = Cm(1.0)
    sec.footer_distance = Cm(1.0)
    # python-docx не пишет обязательный по схеме атрибут gutter
    pg_mar = sec._sectPr.find(qn("w:pgMar"))
    if pg_mar is not None and pg_mar.get(qn("w:gutter")) is None:
        pg_mar.set(qn("w:gutter"), "0")

    # --- базовые стили ---
    styles = doc.styles

    by_key = {}
    for st in styles:
        el = st.element
        sid = el.get(qn("w:styleId")) or ""
        nm = el.find(qn("w:name"))
        nm = nm.get(qn("w:val")) if nm is not None else ""
        for key in (sid, nm):
            if key:
                by_key.setdefault(key.lower().replace(" ", ""), st)

    def S(name):
        # имена встроенных стилей в разных шаблонах пишутся по-разному
        # («Heading 1», «heading 1», styleId «Heading1»), ищем по всем вариантам
        return by_key.get(name.lower().replace(" ", ""))

    normal = S("Normal")
    _set_font(normal, font, size)
    _set_para(normal, spacing=spacing, first_indent=indent, align=justify)

    for st in ("Body Text", "First Paragraph", "Block Text"):
        s = S(st)
        if s is not None:
            _set_font(s, font, size)
            _set_para(s, spacing=spacing, first_indent=indent, align=justify)

    # Compact — стиль абзацев внутри ячеек таблиц и плотных списков:
    # абзацный отступ и полуторный интервал здесь съедают ширину колонок
    s = S("Compact")
    if s is not None:
        _set_font(s, font, small)
        _set_para(s, spacing=1.0, first_indent=0,
                  align=WD_ALIGN_PARAGRAPH.LEFT, space_before=0, space_after=0)

    # таблицы — сеткой: стиль Table pandoc ставит каждой таблице документа
    if cfg["table"].get("border", True):
        s = S("Table")
        if s is not None:
            _table_grid(s, float(cfg["table"].get("border_width_pt", 0.5)))

    # заголовки
    h_bold = cfg["heading"].get("bold", True)
    h1_align = cfg["heading"].get("level1_align", "indent")
    for lvl in range(1, 7):
        s = S(f"Heading {lvl}")
        if s is None:
            continue
        _set_font(s, font, size, bold=h_bold, color="000000")
        if lvl == 1 and h1_align == "center":
            _set_para(s, spacing=spacing, first_indent=0,
                      align=WD_ALIGN_PARAGRAPH.CENTER,
                      space_before=0, space_after=12, keep_with_next=True)
        else:
            _set_para(s, spacing=spacing, first_indent=indent,
                      align=WD_ALIGN_PARAGRAPH.LEFT,
                      space_before=12, space_after=12, keep_with_next=True)
        if lvl == 1:
            s.paragraph_format.page_break_before = bool(
                cfg["heading"].get("page_break_before_level1", True))

    # заголовок содержания: по ГОСТ — посередине строки. Стиль унаследован
    # от Heading 1, поэтому из списка нумерации заголовков он выводится
    # отдельно (postprocess_docx.py), а разрыв страницы перед ним остаётся
    s = S("TOC Heading")
    if s is not None:
        _set_font(s, font, size, bold=h_bold, color="000000")
        _set_para(s, spacing=spacing, first_indent=0,
                  align=WD_ALIGN_PARAGRAPH.CENTER,
                  space_before=0, space_after=12, keep_with_next=True)

    # строки содержания: номер и название слева, точки до номера страницы
    usable_width = sec.page_width - sec.left_margin - sec.right_margin
    for lvl in range(1, 4):
        name = f"toc {lvl}"
        s = S(name)
        if s is None:
            s = styles.add_style(name, WD_STYLE_TYPE.PARAGRAPH)
            s.base_style = normal
            s.next_paragraph_style = normal
        _set_font(s, font, size)
        _set_para(s, spacing=spacing, first_indent=0,
                  align=WD_ALIGN_PARAGRAPH.LEFT)
        s.paragraph_format.left_indent = Cm(0.5 * (lvl - 1))
        s.paragraph_format.tab_stops.add_tab_stop(
            usable_width, WD_TAB_ALIGNMENT.RIGHT, WD_TAB_LEADER.DOTS)

    # подписи
    cap = S("Image Caption")
    if cap is not None:
        _set_font(cap, font, small, bold=False, color="000000")
        _set_para(cap, spacing=spacing, first_indent=0,
                  align=WD_ALIGN_PARAGRAPH.CENTER, space_before=6, space_after=12)
    tcap = S("Table Caption")
    if tcap is not None:
        _set_font(tcap, font, small, bold=False, color="000000")
        _set_para(tcap, spacing=spacing, first_indent=0,
                  align=WD_ALIGN_PARAGRAPH.LEFT, space_before=12, space_after=6,
                  keep_with_next=True)
    gcap = S("Caption")
    if gcap is not None:
        _set_font(gcap, font, small, bold=False, color="000000")
        _set_para(gcap, spacing=spacing, first_indent=0,
                  align=WD_ALIGN_PARAGRAPH.CENTER)

    # прочее
    for st, fnt, sz in (("Source Code", cfg["font"]["mono"], small),
                        ("Verbatim Char", cfg["font"]["mono"], small),
                        ("Footnote Text", font, small)):
        s = S(st)
        if s is not None:
            _set_font(s, fnt, sz)

    # титул и подзаголовок — тем же шрифтом, чёрным
    for st, sz, bold, align in (("Title", size + 2, True, WD_ALIGN_PARAGRAPH.CENTER),
                                ("Subtitle", size, False, WD_ALIGN_PARAGRAPH.CENTER),
                                ("Author", size, False, WD_ALIGN_PARAGRAPH.CENTER),
                                ("Date", size, False, WD_ALIGN_PARAGRAPH.CENTER)):
        s = S(st)
        if s is not None:
            _set_font(s, font, sz, bold=bold, color="000000")
            _set_para(s, spacing=spacing, first_indent=0, align=align,
                      space_before=0, space_after=12)

    bib = S("Bibliography")
    if bib is not None:
        _set_font(bib, font, size)
        _set_para(bib, spacing=spacing, first_indent=0, align=WD_ALIGN_PARAGRAPH.LEFT)

    # --- колонтитулы ---
    usable = (sec.page_width - sec.left_margin - sec.right_margin)

    if cfg["header"].get("enabled", True):
        hp = sec.header.paragraphs[0]
        hp.text = ""
        hp.paragraph_format.first_line_indent = Cm(0)
        hp.paragraph_format.space_after = Pt(0)
        hp.paragraph_format.tab_stops.add_tab_stop(int(usable / 2), WD_TAB_ALIGNMENT.CENTER)
        hp.paragraph_format.tab_stops.add_tab_stop(int(usable), WD_TAB_ALIGNMENT.RIGHT)
        hsize = cfg["header"].get("font_size_pt", 10)
        _slot(hp, cfg["header"].get("left"), cfg, font, hsize)
        _tab(hp)
        _slot(hp, cfg["header"].get("center"), cfg, font, hsize)
        _tab(hp)
        _slot(hp, cfg["header"].get("right"), cfg, font, hsize)
        if cfg["header"].get("rule", True):
            _bottom_rule(hp)

    if cfg["footer"].get("enabled", True):
        fp = sec.footer.paragraphs[0]
        fp.text = ""
        fp.paragraph_format.first_line_indent = Cm(0)
        align = {"left": WD_ALIGN_PARAGRAPH.LEFT,
                 "center": WD_ALIGN_PARAGRAPH.CENTER,
                 "right": WD_ALIGN_PARAGRAPH.RIGHT}[cfg["footer"].get("page_number_align", "center")]
        fp.alignment = align
        _field(fp, " PAGE ", "1", cfg["footer"].get("font_size_pt", 12), font)

    # --- свойства файла ---
    doc.core_properties.author = cfg["document"]["author"]
    doc.core_properties.title = cfg["document"]["title"]

    doc.save(str(out))
    return out


def main():
    root = Path(__file__).resolve().parent.parent
    cfg_path = Path(sys.argv[1]) if len(sys.argv) > 1 else root / "gost.yaml"
    out_path = Path(sys.argv[2]) if len(sys.argv) > 2 else root / "templates" / "reference.docx"
    try:
        cfg = load_config(cfg_path)
    except ConfigError as exc:
        raise SystemExit(f"invalid configuration: {exc}") from exc
    out_path.parent.mkdir(parents=True, exist_ok=True)
    out = build(cfg, root / "templates" / "reference-base.docx", out_path)
    print(f"шаблон собран: {out}")


if __name__ == "__main__":
    main()
