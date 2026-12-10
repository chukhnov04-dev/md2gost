#!/usr/bin/env python3
"""Доводка собранного docx до требований, которые pandoc не закрывает.

1. Перекрёстные ссылки на рисунки, таблицы и формулы превращаются в поля REF:
   они остаются кликабельными и при этом обновляются по F9 как родные
   перекрёстные ссылки Word.
2. Каждому рисунку добавляется чёрная окантовка — свойством объекта,
   а не дорисованной в картинку рамкой.
3. Таблица, в которую завёрнута нумерованная формула, делается невидимой.
4. В свойства файла прописываются автор и дата изменения — их показывают
   поля AUTHOR и SAVEDATE в верхнем колонтитуле.
5. В начало документа вставляется титульный лист (если он включён).
6. Заголовкам назначается многоуровневый список Word — номера живые.
7. Поле содержания заполняется готовыми строками с номерами страниц.
"""
import re
import shutil
import subprocess
import sys
import tempfile
import zipfile
from datetime import datetime, timezone
from pathlib import Path

from copy import deepcopy

from lxml import etree

from gost_config import ConfigError, load_config

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
A = "http://schemas.openxmlformats.org/drawingml/2006/main"
PIC = "http://schemas.openxmlformats.org/drawingml/2006/picture"
M = "http://schemas.openxmlformats.org/officeDocument/2006/math"
DC = "http://purl.org/dc/elements/1.1/"
DCTERMS = "http://purl.org/dc/terms/"
XSI = "http://www.w3.org/2001/XMLSchema-instance"
CP = "http://schemas.openxmlformats.org/package/2006/metadata/core-properties"

NS = {"w": W, "a": A, "pic": PIC, "m": M}

LABEL_RE = re.compile(r"^(fig|tbl|eq)_")


def w(tag):
    return f"{{{W}}}{tag}"


def a(tag):
    return f"{{{A}}}{tag}"



# --- 1a. номера в подписях → поля SEQ -------------------------------------

NUM_RE = re.compile(r"(\d+(?:\.\d+)*)")

KIND_BY_PREFIX = {"fig": "figure", "tbl": "table", "eq": "equation"}


def _run_with_text(text: str, template_run=None):
    r = etree.Element(w("r"))
    if template_run is not None:
        rpr = template_run.find(w("rPr"))
        if rpr is not None:
            r.append(deepcopy(rpr))
    t = etree.SubElement(r, w("t"))
    t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    t.text = text
    return r


def _seq_field(seq_name: str, number: str, by_section: bool, template_run=None):
    r"""Поле { SEQ Рисунок \* ARABIC } — Word пересчитывает его сам."""
    nodes = []
    if by_section and "." in number:
        chapter = number.split(".")[0]
        fld = etree.Element(w("fldSimple"))
        fld.set(w("instr"), " STYLEREF 1 \\s ")
        fld.append(_run_with_text(chapter, template_run))
        nodes.append(fld)
        nodes.append(_run_with_text(".", template_run))
        tail = number.split(".", 1)[1]
        instr = f" SEQ {seq_name} \\* ARABIC \\s 1 "
    else:
        tail = number
        instr = f" SEQ {seq_name} \\* ARABIC "
    fld = etree.Element(w("fldSimple"))
    fld.set(w("instr"), instr)
    fld.append(_run_with_text(tail, template_run))
    nodes.append(fld)
    return nodes


def caption_numbers_to_seq(root, cfg) -> int:
    """В подписях «Рисунок 1 — …» номер становится полем SEQ.

    Тогда при вставке нового рисунка в середину документа нумерация подписей
    пересчитывается по F9, а ссылки REF подхватывают новые номера.
    """
    count = 0
    starts = {}
    for el in root.iter(w("bookmarkStart")):
        name = el.get(w("name")) or ""
        if LABEL_RE.match(name):
            starts[el.get(w("id"))] = (el, name)

    for bid, (start, name) in starts.items():
        kind = name.split("_", 1)[0]
        section = KIND_BY_PREFIX.get(kind)
        if section is None:
            continue
        seq_name = cfg[section].get("seq_name") or {"figure": "Рисунок",
                                                    "table": "Таблица",
                                                    "equation": "Формула"}[section]
        by_section = cfg[section].get("numbering") == "by_section"

        parent = start.getparent()
        nodes = []
        node = start.getnext()
        while node is not None and not (node.tag == w("bookmarkEnd")
                                        and node.get(w("id")) == bid):
            nodes.append(node)
            node = node.getnext()
        if not nodes:
            continue

        text = "".join(t.text or "" for n in nodes for t in n.iter(w("t")))
        m = NUM_RE.search(text)
        if m is None:
            continue
        prefix, number, suffix = text[:m.start()], m.group(1), text[m.end():]

        template_run = nodes[0] if nodes[0].tag == w("r") else None
        index = list(parent).index(start) + 1
        for n in nodes:
            parent.remove(n)

        new_nodes = []
        if prefix:
            new_nodes.append(_run_with_text(prefix, template_run))
        new_nodes += _seq_field(seq_name, number, by_section, template_run)
        if suffix:
            new_nodes.append(_run_with_text(suffix, template_run))
        for offset, n in enumerate(new_nodes):
            parent.insert(index + offset, n)
        count += 1
    return count


# --- 1. ссылки → поля REF ---------------------------------------------------

def hyperlinks_to_ref_fields(root, keep_link_style: bool) -> int:
    count = 0
    for link in root.findall(f".//{w('hyperlink')}"):
        anchor = link.get(w("anchor"))
        if not anchor or not LABEL_RE.match(anchor):
            continue  # ссылки на литературу и внешние URL не трогаем

        fld = etree.Element(w("fldSimple"))
        fld.set(w("instr"), f" REF {anchor} \\h ")
        for run in list(link):
            if not keep_link_style:
                rpr = run.find(w("rPr"))
                if rpr is not None:
                    for rstyle in rpr.findall(w("rStyle")):
                        if rstyle.get(w("val")) in ("Hyperlink", "InternetLink"):
                            rpr.remove(rstyle)
            fld.append(run)
        link.getparent().replace(link, fld)
        count += 1
    return count


# --- 2. окантовка рисунков --------------------------------------------------

def add_image_borders(root, width_pt: float, color: str) -> int:
    emu = int(round(width_pt * 12700))  # 1 пункт = 12700 EMU
    count = 0
    for sppr in root.findall(f".//{{{PIC}}}spPr"):
        ln = sppr.find(a("ln"))
        if ln is None:
            ln = etree.SubElement(sppr, a("ln"))
        else:
            # pandoc пишет линию без заливки — заменяем её на сплошную
            for child in list(ln):
                if child.tag in (a("noFill"), a("solidFill"), a("gradFill")):
                    ln.remove(child)
        ln.set("w", str(emu))
        fill = etree.Element(a("solidFill"))
        clr = etree.SubElement(fill, a("srgbClr"))
        clr.set("val", color)
        ln.insert(0, fill)
        count += 1
    return count


# --- 3. невидимая таблица вокруг формулы ------------------------------------

def section_widths(root):
    """Полезная ширина строки в твипах — нужна для табуляторов."""
    sect = root.find(f".//{w('sectPr')}")
    if sect is None:
        return 9638
    pg = sect.find(w("pgSz"))
    mar = sect.find(w("pgMar"))
    width = int(pg.get(w("w"))) if pg is not None else 11906
    left = int(mar.get(w("left"))) if mar is not None else 1701
    right = int(mar.get(w("right"))) if mar is not None else 850
    return width - left - right


def equation_tables_to_paragraphs(root) -> int:
    """Формула из трёх ячеек превращается в один абзац с табуляторами.

    Так Word и LibreOffice показывают её одинаково: формула по центру строки,
    номер прижат к правому полю, никакой таблицы вокруг.
    """
    usable = section_widths(root)
    count = 0
    for tbl in list(root.findall(f".//{w('tbl')}")):
        rows = tbl.findall(w("tr"))
        if len(rows) != 1:
            continue
        cells = rows[0].findall(w("tc"))
        if len(cells) != 3:
            continue
        math = tbl.find(f".//{{{M}}}oMath")
        if math is None:
            continue

        para = etree.Element(w("p"))
        ppr = etree.SubElement(para, w("pPr"))
        tabs = etree.SubElement(ppr, w("tabs"))
        for val, pos in (("center", usable // 2), ("right", usable)):
            t = etree.SubElement(tabs, w("tab"))
            t.set(w("val"), val)
            t.set(w("pos"), str(pos))
        ind = etree.SubElement(ppr, w("ind"))
        ind.set(w("firstLine"), "0")
        jc = etree.SubElement(ppr, w("jc"))
        jc.set(w("val"), "left")

        def tab_run():
            r = etree.SubElement(para, w("r"))
            etree.SubElement(r, w("tab"))

        tab_run()
        # вынимаем формулу из m:oMathPara — внутри абзаца она должна быть строчной
        parent = math.getparent()
        parent.remove(math)
        para.append(math)
        tab_run()

        # номер вместе с закладкой переносим из третьей ячейки
        for node in cells[2].iter():
            pass
        for child in list(cells[2].findall(f".//{w('p')}")):
            for item in list(child):
                if item.tag == w("pPr"):
                    continue
                child.remove(item)
                para.append(item)

        tbl.getparent().replace(tbl, para)
        count += 1
    return count


# --- 5. титульный лист ------------------------------------------------------

R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PKG_REL = "http://schemas.openxmlformats.org/package/2006/relationships"
CT = "http://schemas.openxmlformats.org/package/2006/content-types"

# абзацы, которыми pandoc открывает документ, если в заголовке есть title
TITLE_BLOCK_STYLES = {"Title", "Subtitle", "Author", "Date"}

# что в w:sectPr должно идти после titlePg
_SECT_AFTER_TITLEPG = ("textDirection", "bidi", "rtlGutter", "docGrid",
                       "printerSettings")


def _title_para(align="center", before_pt=0, tab=None):
    """Абзац титульного листа: одинарный интервал, без красной строки."""
    p = etree.Element(w("p"))
    ppr = etree.SubElement(p, w("pPr"))
    if tab is not None:
        tabs = etree.SubElement(ppr, w("tabs"))
        t = etree.SubElement(tabs, w("tab"))
        for k, v in tab.items():
            t.set(w(k), v)
    sp = etree.SubElement(ppr, w("spacing"))
    sp.set(w("before"), str(int(before_pt * 20)))
    sp.set(w("after"), "0")
    sp.set(w("line"), "240")
    sp.set(w("lineRule"), "auto")
    ind = etree.SubElement(ppr, w("ind"))
    ind.set(w("left"), "0")
    ind.set(w("firstLine"), "0")
    etree.SubElement(ppr, w("jc")).set(w("val"), align)
    return p


def _title_text(p, text):
    """Текст с переносами строк: «\\n» внутри значения → w:br."""
    for i, line in enumerate(str(text).split("\n")):
        r = etree.SubElement(p, w("r"))
        if i:
            etree.SubElement(r, w("br"))
        t = etree.SubElement(r, w("t"))
        t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
        t.text = line


def title_page_paragraphs(tp: dict, usable: int) -> list:
    out = []

    def add(text, **kw):
        p = _title_para(**kw)
        _title_text(p, text)
        out.append(p)
        return p

    for line in tp["organization"]:
        add(line)
    for key in ("faculty", "department"):
        if tp.get(key):
            add(tp[key])
    if tp.get("udk"):
        add(f"УДК {tp['udk']}", align="left", before_pt=14)

    add(tp.get("work_type", "ОТЧЁТ"),
        before_pt=float(tp.get("gap_before_title_pt", 72)))
    if tp.get("discipline"):
        add("по дисциплине:")
        add(f"«{tp['discipline']}»")
    if tp.get("topic"):
        add("на тему:")
        add(f"«{tp['topic']}»")

    # «студент гр. …_______ И. И. Иванов»: правый табулятор с заполнителем
    # «_» тянет линию для подписи от должности до фамилии
    sign_tab = {"val": "right", "leader": "underscore", "pos": str(usable)}
    for i, s in enumerate(tp["signatures"]):
        gap = float(tp.get("gap_before_signatures_pt", 96)) if i == 0 else 14
        add(s.get("role", ""), align="left", before_pt=gap)
        p = _title_para(align="left", tab=sign_tab)
        _title_text(p, s.get("position", ""))
        etree.SubElement(etree.SubElement(p, w("r")), w("tab"))
        _title_text(p, " " + s.get("name", ""))
        out.append(p)
    return out


def _page_break_before(p):
    ppr = p.find(w("pPr"))
    if ppr is None:
        ppr = etree.Element(w("pPr"))
        p.insert(0, ppr)
    if ppr.find(w("pageBreakBefore")) is not None:
        return
    # по схеме pageBreakBefore идёт сразу за pStyle/keepNext/keepLines
    pos = 0
    for i, child in enumerate(ppr):
        if child.tag in (w("pStyle"), w("keepNext"), w("keepLines")):
            pos = i + 1
    ppr.insert(pos, etree.Element(w("pageBreakBefore")))


def insert_title_page(root, tp: dict) -> list:
    """Вставляет титульный лист в начало тела документа.

    Возвращает новые части пакета: пустой верхний колонтитул и нижний
    с городом и годом — оба только для первой страницы (w:titlePg).
    Так строка «Москва 2026» всегда стоит внизу листа, а номер страницы
    на титульном не печатается, хотя счёт страниц начинается с него.
    """
    body = root.find(w("body"))

    # заголовок, который pandoc собрал из title/author, титульным листом заменяется
    for el in list(body):
        if el.tag != w("p"):
            break
        style = el.find(f"{w('pPr')}/{w('pStyle')}")
        if style is None or style.get(w("val")) not in TITLE_BLOCK_STYLES:
            break
        body.remove(el)

    paras = title_page_paragraphs(tp, section_widths(root))
    for i, p in enumerate(paras):
        body.insert(i, p)

    # остальное — с новой страницы: разрыв ставим первому абзацу после титула,
    # иначе пустая строка с разрывом съехала бы на вторую страницу
    nxt = body[len(paras)] if len(body) > len(paras) else None
    first_p = None
    if nxt is not None and nxt.tag == w("p"):
        first_p = nxt
    elif nxt is not None and nxt.tag == w("sdt"):
        first_p = nxt.find(f".//{w('p')}")
    if first_p is not None:
        _page_break_before(first_p)
    else:
        br = etree.Element(w("p"))
        etree.SubElement(etree.SubElement(br, w("r")), w("br")).set(w("type"), "page")
        body.insert(len(paras), br)

    sect = body.find(w("sectPr"))
    if sect is None:
        sect = etree.SubElement(body, w("sectPr"))
    refs = [c for c in sect if c.tag in (w("headerReference"), w("footerReference"))]
    pos = list(sect).index(refs[-1]) + 1 if refs else 0
    for tag, rid in (("headerReference", "rIdTitleHeader"),
                     ("footerReference", "rIdTitleFooter")):
        ref = etree.Element(w(tag))
        ref.set(w("type"), "first")
        ref.set(f"{{{R}}}id", rid)
        sect.insert(pos, ref)
        pos += 1
    if sect.find(w("titlePg")) is None:
        anchor = None
        for tag in _SECT_AFTER_TITLEPG:
            anchor = sect.find(w(tag))
            if anchor is not None:
                break
        tp_el = etree.Element(w("titlePg"))
        if anchor is None:
            sect.append(tp_el)
        else:
            anchor.addprevious(tp_el)

    hdr = etree.Element(w("hdr"), nsmap={"w": W})
    etree.SubElement(hdr, w("p"))
    ftr = etree.Element(w("ftr"), nsmap={"w": W})
    city_year = " ".join(x for x in (tp.get("city", ""), tp["year"]) if x)
    p = _title_para()
    _title_text(p, city_year)
    ftr.append(p)

    def xml(el):
        return etree.tostring(el, xml_declaration=True, encoding="UTF-8", standalone=True)

    return [
        ("rIdTitleHeader", "header", "word/header_title.xml", xml(hdr)),
        ("rIdTitleFooter", "footer", "word/footer_title.xml", xml(ftr)),
    ]


def register_parts(rels_xml: bytes, types_xml: bytes, parts: list):
    rels = etree.fromstring(rels_xml)
    types = etree.fromstring(types_xml)
    for rid, kind, name, _ in parts:
        rel = etree.SubElement(rels, f"{{{PKG_REL}}}Relationship")
        rel.set("Id", rid)
        rel.set("Type", f"{R}/{kind}")
        rel.set("Target", name.split("/", 1)[1])
        ov = etree.SubElement(types, f"{{{CT}}}Override")
        ov.set("PartName", "/" + name)
        ov.set("ContentType",
               f"application/vnd.openxmlformats-officedocument.wordprocessingml.{kind}+xml")
    return (etree.tostring(rels, xml_declaration=True, encoding="UTF-8", standalone=True),
            etree.tostring(types, xml_declaration=True, encoding="UTF-8", standalone=True))


# --- 4. свойства файла ------------------------------------------------------

def set_core_properties(xml_bytes: bytes, author: str, title: str) -> bytes:
    root = etree.fromstring(xml_bytes)
    now = datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")

    def put(tag, ns, text, with_type=False):
        el = root.find(f"{{{ns}}}{tag}")
        if el is None:
            el = etree.SubElement(root, f"{{{ns}}}{tag}")
        el.text = text
        if with_type:
            el.set(f"{{{XSI}}}type", "dcterms:W3CDTF")

    put("creator", DC, author)
    put("title", DC, title)
    put("lastModifiedBy", CP, author)
    put("modified", DCTERMS, now, with_type=True)
    put("created", DCTERMS, now, with_type=True)
    return etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)


# --- 6. нумерация заголовков -----------------------------------------------

NUM_ID = 9100          # заведомо выше номеров, которые даёт pandoc
NONUM_PREFIX = "nonum_"

# что в w:pPr идёт перед w:numPr
_PPR_BEFORE_NUMPR = ("pStyle", "keepNext", "keepLines", "pageBreakBefore",
                     "framePr", "widowControl")


def _style_ids(styles_root) -> dict:
    """Имя стиля (в нижнем регистре) → styleId."""
    out = {}
    for st in styles_root.findall(w("style")):
        nm = st.find(w("name"))
        if nm is not None:
            out[nm.get(w("val")).lower()] = st.get(w("styleId"))
    return out


def _style(styles_root, style_id):
    for st in styles_root.findall(w("style")):
        if st.get(w("styleId")) == style_id:
            return st
    return None


def _set_numpr(ppr, num_id, ilvl=None):
    for old in ppr.findall(w("numPr")):
        ppr.remove(old)
    numpr = etree.Element(w("numPr"))
    if ilvl is not None:
        etree.SubElement(numpr, w("ilvl")).set(w("val"), str(ilvl))
    etree.SubElement(numpr, w("numId")).set(w("val"), str(num_id))
    pos = 0
    for i, child in enumerate(ppr):
        if child.tag in tuple(w(t) for t in _PPR_BEFORE_NUMPR):
            pos = i + 1
    ppr.insert(pos, numpr)


def _ppr(el):
    ppr = el.find(w("pPr"))
    if ppr is None:
        ppr = etree.Element(w("pPr"))
        # у стиля pPr идёт после name/basedOn/…; у абзаца — первым
        if el.tag == w("style"):
            anchor = el.find(w("rPr"))
            if anchor is not None:
                anchor.addprevious(ppr)
            else:
                el.append(ppr)
        else:
            el.insert(0, ppr)
    return ppr


def take_unnumbered_marks(root) -> set:
    """Абзацы-заголовки с закладкой nonum_* (её ставит filters/headings.lua).

    Закладка служебная — удаляется, абзац возвращается в наборе.
    """
    found = set()
    ends = {}
    for el in root.iter(w("bookmarkEnd")):
        ends[el.get(w("id"))] = el
    for start in list(root.iter(w("bookmarkStart"))):
        if not (start.get(w("name")) or "").startswith(NONUM_PREFIX):
            continue
        p = start.getparent()
        while p is not None and p.tag != w("p"):
            p = p.getparent()
        if p is not None:
            found.add(p)
        end = ends.get(start.get(w("id")))
        if end is not None:
            end.getparent().remove(end)
        start.getparent().remove(start)
    return found


def number_headings(root, styles_root, numbering_root, cfg, unnumbered) -> int:
    """Многоуровневый список «1», «1.1», «1.1.1», привязанный к стилям Heading.

    Номер — свойство стиля, а не текст: заголовок, вставленный прямо
    в Word, получит номер сам, остальные перенумеруются.
    """
    h = cfg["heading"]
    depth = int(h.get("number_depth", 3))
    dot = "." if h.get("dot_after_number") else ""
    first_line = int(round(float(cfg["paragraph"]["first_line_indent_cm"]) * 567))
    ids = _style_ids(styles_root)

    absn = etree.Element(w("abstractNum"))
    absn.set(w("abstractNumId"), str(NUM_ID))
    etree.SubElement(absn, w("multiLevelType")).set(w("val"), "multilevel")
    for lvl in range(depth):
        sid = ids.get(f"heading {lvl + 1}")
        el = etree.SubElement(absn, w("lvl"))
        el.set(w("ilvl"), str(lvl))
        etree.SubElement(el, w("start")).set(w("val"), "1")
        etree.SubElement(el, w("numFmt")).set(w("val"), "decimal")
        if sid:
            etree.SubElement(el, w("pStyle")).set(w("val"), sid)
        etree.SubElement(el, w("suff")).set(w("val"), "space")   # «1 Название»
        text = ".".join(f"%{i + 1}" for i in range(lvl + 1)) + dot
        etree.SubElement(el, w("lvlText")).set(w("val"), text)
        etree.SubElement(el, w("lvlJc")).set(w("val"), "left")
        ppr = etree.SubElement(el, w("pPr"))
        ind = etree.SubElement(ppr, w("ind"))
        centered = lvl == 0 and h.get("level1_align") == "center"
        ind.set(w("left"), "0")
        ind.set(w("firstLine"), "0" if centered else str(first_line))

    # по схеме все abstractNum идут перед всеми num
    first_num = numbering_root.find(w("num"))
    if first_num is not None:
        first_num.addprevious(absn)
    else:
        numbering_root.append(absn)
    num = etree.SubElement(numbering_root, w("num"))
    num.set(w("numId"), str(NUM_ID))
    etree.SubElement(num, w("abstractNumId")).set(w("val"), str(NUM_ID))

    for lvl in range(depth):
        st = _style(styles_root, ids.get(f"heading {lvl + 1}"))
        if st is not None:
            _set_numpr(_ppr(st), NUM_ID, lvl)
    # «Содержание» унаследовано от Heading 1 — номер ему не нужен
    st = _style(styles_root, ids.get("toc heading"))
    if st is not None:
        _set_numpr(_ppr(st), 0)

    # LibreOffice при numId=0 обнуляет отступ — задаём его явно, как у нумерованных
    for p in unnumbered:
        ppr = _ppr(p)
        _set_numpr(ppr, 0)
        level1 = _pstyle(p) == ids.get("heading 1")
        centered = level1 and h.get("level1_align") == "center"
        for old in ppr.findall(w("ind")):
            ppr.remove(old)
        ind = etree.Element(w("ind"))
        ind.set(w("left"), "0")
        ind.set(w("firstLine"), "0" if centered else str(first_line))
        # w:ind стоит после spacing и перед jc/outlineLvl
        anchor = next((ppr.find(w(t)) for t in ("contextualSpacing", "mirrorIndents",
                       "suppressOverlap", "jc", "textDirection", "textAlignment",
                       "textboxTightWrap", "outlineLvl", "divId", "cnfStyle", "rPr")
                       if ppr.find(w(t)) is not None), None)
        if anchor is None:
            ppr.append(ind)
        else:
            anchor.addprevious(ind)
    return len(unnumbered)


# --- 7. содержание ----------------------------------------------------------

TOC_BOOKMARK = "_Toc_gost_"
TOC_PAGE_MARKER = "MD2GOST_TOC_"


def _p_text(p) -> str:
    return "".join(t.text or "" for t in p.iter(w("t")))


def _pstyle(p):
    st = p.find(f"{w('pPr')}/{w('pStyle')}")
    return st.get(w("val")) if st is not None else None


def fill_toc(root, styles_root, cfg, unnumbered) -> list:
    """Заполняет поле TOC готовыми строками: номер, название, точки, страница.

    Pandoc оставляет поле пустым, и до первого F9 содержания не видно.
    Строки собираются так же, как это сделал бы Word: гиперссылка на
    закладку у заголовка и поле PAGEREF с номером страницы. Поле TOC при
    этом остаётся полем — Word по F9 соберёт его заново.

    Возвращает [(bookmark, w:t с номером страницы)] для разметки страниц.
    """
    instr = next((it for it in root.iter(w("instrText"))
                  if (it.text or "").strip().startswith("TOC")), None)
    if instr is None:
        return []
    toc_p = instr.getparent()
    while toc_p.tag != w("p"):
        toc_p = toc_p.getparent()

    ids = _style_ids(styles_root)
    depth = int(cfg.get("contents", {}).get("depth", 2))
    level_of = {ids.get(f"heading {l}"): l for l in range(1, depth + 1)}
    toc_style = {l: ids.get(f"toc {l}") for l in range(1, depth + 1)}
    auto = cfg["heading"].get("auto_number")
    num_depth = int(cfg["heading"].get("number_depth", 3))
    dot = "." if cfg["heading"].get("dot_after_number") else ""

    next_id = 1 + max([int(b.get(w("id"))) for b in root.iter(w("bookmarkStart"))
                       if (b.get(w("id")) or "").isdigit()] or [0])
    counters = [0] * 10
    entries = []
    body = root.find(w("body"))
    for p in body.iter(w("p")):
        level = level_of.get(_pstyle(p))
        if level is None:
            continue
        text = _p_text(p).strip()
        if not text:
            continue
        number = ""
        if auto and p not in unnumbered and level <= num_depth:
            counters[level - 1] += 1
            for i in range(level, len(counters)):
                counters[i] = 0
            number = ".".join(str(c) for c in counters[:level]) + dot
        name = f"{TOC_BOOKMARK}{len(entries) + 1}"
        bs = etree.Element(w("bookmarkStart"))
        bs.set(w("id"), str(next_id))
        bs.set(w("name"), name)
        be = etree.Element(w("bookmarkEnd"))
        be.set(w("id"), str(next_id))
        next_id += 1
        ppr = p.find(w("pPr"))
        p.insert(list(p).index(ppr) + 1 if ppr is not None else 0, bs)
        p.append(be)
        entries.append((level, f"{number} {text}" if number else text, name))

    if not entries:
        return []

    begin = next(fc for fc in toc_p.iter(w("fldChar"))
                 if fc.get(w("fldCharType")) == "begin")

    def fld_run(kind):
        r = etree.Element(w("r"))
        fc = etree.SubElement(r, w("fldChar"))
        fc.set(w("fldCharType"), kind)
        if kind == "begin" and begin.get(w("dirty")):
            fc.set(w("dirty"), begin.get(w("dirty")))
        return r

    instr_run = etree.Element(w("r"))
    it = etree.SubElement(instr_run, w("instrText"))
    it.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    it.text = instr.text

    paras, pages = [], []
    for level, text, name in entries:
        p = etree.Element(w("p"))
        ppr = etree.SubElement(p, w("pPr"))
        if toc_style.get(level):
            etree.SubElement(ppr, w("pStyle")).set(w("val"), toc_style[level])
        link = etree.SubElement(p, w("hyperlink"))
        link.set(w("anchor"), name)
        link.set(w("history"), "1")
        link.append(_run_with_text(text))
        etree.SubElement(etree.SubElement(link, w("r")), w("tab"))
        fld = etree.SubElement(link, w("fldSimple"))
        fld.set(w("instr"), f" PAGEREF {name} \\h ")
        page_run = _run_with_text("")
        fld.append(page_run)
        pages.append((name, page_run.find(w("t"))))
        paras.append(p)

    first = paras[0]
    first.insert(1, fld_run("separate"))
    first.insert(1, instr_run)
    first.insert(1, fld_run("begin"))
    paras[-1].append(fld_run("end"))

    parent = toc_p.getparent()
    idx = list(parent).index(toc_p)
    parent.remove(toc_p)
    for i, p in enumerate(paras):
        parent.insert(idx + i, p)
    return pages


def _toc_page_marker(marker: str):
    """Create a nearly invisible marker for a temporary DOCX copy."""
    run = etree.Element(w("r"))
    rpr = etree.SubElement(run, w("rPr"))
    etree.SubElement(rpr, w("color")).set(w("val"), "FFFFFF")
    etree.SubElement(rpr, w("sz")).set(w("val"), "2")
    etree.SubElement(rpr, w("szCs")).set(w("val"), "2")
    text = etree.SubElement(run, w("t"))
    text.text = marker
    return run


def _toc_marker_copy(docx: Path, destination: Path, anchors: list[str]):
    """Write a temporary DOCX with one marker next to each TOC bookmark."""
    with zipfile.ZipFile(docx) as zin:
        items = zin.infolist()
        parts = {item.filename: zin.read(item.filename) for item in items}
    root = etree.fromstring(parts["word/document.xml"])
    starts = {item.get(w("name")): item for item in root.iter(w("bookmarkStart"))}
    for index, anchor in enumerate(anchors, start=1):
        bookmark = starts.get(anchor)
        if bookmark is not None:
            bookmark.addnext(_toc_page_marker(f"{TOC_PAGE_MARKER}{index}"))
    parts["word/document.xml"] = _xml(root)
    _write_package(destination, items, parts)


def page_numbers(docx: Path, anchors: list[str]):
    """Get TOC page numbers from unique markers in a temporary PDF."""
    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    if soffice is None or shutil.which("pdftotext") is None:
        return None
    with tempfile.TemporaryDirectory() as tmp_name:
        tmp = Path(tmp_name)
        marked_docx = tmp / docx.name
        _toc_marker_copy(docx, marked_docx, anchors)
        # отдельный профиль: иначе мешает уже открытый LibreOffice
        profile = (tmp / "profile").as_uri()
        subprocess.run([soffice, f"-env:UserInstallation={profile}", "--headless",
                        "--convert-to", "pdf", "--outdir", str(tmp), str(marked_docx)],
                       capture_output=True, timeout=300)
        pdf = tmp / f"{docx.stem}.pdf"
        if not pdf.exists():
            return None
        text = subprocess.run(["pdftotext", "-layout", str(pdf), "-"],
                              capture_output=True, text=True).stdout
    pages = text.split("\f")
    return [next((number for number, page in enumerate(pages, start=1)
                  if f"{TOC_PAGE_MARKER}{index}" in page), None)
            for index in range(1, len(anchors) + 1)]


def set_author_fields(xml_bytes: bytes, author: str):
    """Текст поля AUTHOR в колонтитуле — тот же, что в свойствах файла.

    Word пересчитает поле сам, но до этого (и в LibreOffice) видна
    сохранённая в поле заглушка из шаблона.
    """
    root = etree.fromstring(xml_bytes)
    count = 0
    for fld in root.iter(w("fldSimple")):
        if (fld.get(w("instr")) or "").split()[:1] != ["AUTHOR"]:
            continue
        texts = list(fld.iter(w("t")))
        if not texts:
            continue
        texts[0].text = author
        for extra in texts[1:]:
            extra.text = ""
        count += 1
    return (_xml(root) if count else xml_bytes), count


# --- сборка -----------------------------------------------------------------

def _xml(el) -> bytes:
    return etree.tostring(el, xml_declaration=True, encoding="UTF-8", standalone=True)


def _write_package(path: Path, items, parts: dict):
    tmp = path.with_suffix(".tmp.docx")
    with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
        names = set()
        for item in items:
            zout.writestr(item, parts[item.filename])
            names.add(item.filename)
        for name, data in parts.items():
            if name not in names:
                zout.writestr(name, data)
    shutil.move(str(tmp), str(path))


def process(path: Path, cfg: dict, title_page=None, author=None) -> dict:
    stats = {}
    author = author or cfg["document"]["author"]
    with zipfile.ZipFile(path) as zin:
        items = zin.infolist()
        parts = {i.filename: zin.read(i.filename) for i in items}

    root = etree.fromstring(parts["word/document.xml"])
    styles_root = etree.fromstring(parts["word/styles.xml"])

    new_parts = []
    if title_page:
        new_parts = insert_title_page(root, title_page)
        stats["title_page"] = 1
    if cfg["crossref"].get("word_ref_fields", True):
        stats["seq_fields"] = caption_numbers_to_seq(root, cfg)
        stats["ref_fields"] = hyperlinks_to_ref_fields(
            root, cfg["crossref"].get("keep_link_style", False))
    if cfg["figure"].get("border", True):
        stats["borders"] = add_image_borders(
            root,
            float(cfg["figure"].get("border_width_pt", 1.0)),
            str(cfg["figure"].get("border_color", "000000")))
    stats["equations"] = equation_tables_to_paragraphs(root)

    unnumbered = take_unnumbered_marks(root)
    if cfg["heading"].get("auto_number"):
        if "word/numbering.xml" not in parts:
            parts["word/numbering.xml"] = _xml(etree.Element(w("numbering"), nsmap={"w": W}))
            new_parts.append(("rIdGostNumbering", "numbering", "word/numbering.xml", None))
        numbering_root = etree.fromstring(parts["word/numbering.xml"])
        stats["unnumbered"] = number_headings(root, styles_root, numbering_root,
                                              cfg, unnumbered)
        parts["word/numbering.xml"] = _xml(numbering_root)

    # содержание — последним: к этому моменту все заголовки на своих местах
    toc_pages = []
    if cfg.get("contents", {}).get("enabled"):
        toc_pages = fill_toc(root, styles_root, cfg, unnumbered)
        stats["toc_entries"] = len(toc_pages)

    if new_parts:
        parts["word/_rels/document.xml.rels"], parts["[Content_Types].xml"] = register_parts(
            parts["word/_rels/document.xml.rels"], parts["[Content_Types].xml"], new_parts)
        for _, _, name, data in new_parts:
            if data is not None:
                parts[name] = data
    parts["word/styles.xml"] = _xml(styles_root)
    parts["docProps/core.xml"] = set_core_properties(
        parts["docProps/core.xml"], author, cfg["document"]["title"])
    for name in parts:
        if re.match(r"word/(header|footer)\d*\.xml$", name):
            parts[name], n = set_author_fields(parts[name], author)
            stats["author_fields"] = stats.get("author_fields", 0) + n
    parts["word/document.xml"] = _xml(root)
    _write_package(path, items, parts)

    # номера страниц в содержании: свёрстываем готовый файл и проставляем
    if toc_pages and cfg["contents"].get("fill_pages", True):
        nums = page_numbers(path, [name for name, _ in toc_pages])
        if nums is None:
            print("  LibreOffice или pdftotext не найдены — номера страниц "
                  "в содержании проставит Word при открытии")
        else:
            for (_, t), n in zip(toc_pages, nums):
                t.text = str(n) if n else ""
            stats["toc_pages"] = sum(1 for n in nums if n)
            parts["word/document.xml"] = _xml(root)
            _write_package(path, items, parts)
    return stats


def main():
    docx = Path(sys.argv[1])
    cfg_path = Path(sys.argv[2]) if len(sys.argv) > 2 else Path(__file__).resolve().parent.parent / "gost.yaml"
    try:
        cfg = load_config(cfg_path)
    except ConfigError as exc:
        raise SystemExit(f"invalid configuration: {exc}") from exc
    # третий аргумент — исходный .md: из его заголовка берутся поля титульного листа
    # автор для колонтитула — с титульного листа (подпись «Выполнил»)
    import title_page
    tp = title_page.load(cfg, Path(sys.argv[3])) if len(sys.argv) > 3 else None
    stats = process(docx, cfg, tp, title_page.author(cfg, tp))
    print("постобработка:", ", ".join(f"{k}={v}" for k, v in stats.items()))


if __name__ == "__main__":
    main()
