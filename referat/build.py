# -*- coding: utf-8 -*-
"""Сборка реферата и аннотации в формате .docx.

Использование: python3 build.py [toc.json]
toc.json — номера страниц заголовков (получаются из PDF через paginate.py).
"""
import json
import re
import sys
from pathlib import Path

from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK, WD_TAB_ALIGNMENT, WD_TAB_LEADER
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Mm, Pt, RGBColor
from docx.enum.text import WD_COLOR_INDEX

from content import ANNOTATION, BODY, SOURCES, TITLE

OUT = Path(__file__).parent / "out"
FONT = "Times New Roman"

AUTHOR = "Семенов Иван Максимович"
CHECKER = "Ефремов О.Ю., к.ф.н., доцент"


def set_font(run, size=14, bold=False, italic=False):
    run.font.name = FONT
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.italic = italic
    rpr = run._element.get_or_add_rPr()
    rfonts = rpr.find(qn("w:rFonts"))
    if rfonts is None:
        rfonts = OxmlElement("w:rFonts")
        rpr.append(rfonts)
    for attr in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
        rfonts.set(qn(attr), FONT)


def setup_document():
    doc = Document()
    sec = doc.sections[0]
    sec.page_height, sec.page_width = Mm(297), Mm(210)
    sec.left_margin, sec.right_margin = Mm(30), Mm(15)
    sec.top_margin, sec.bottom_margin = Mm(20), Mm(20)

    st = doc.styles["Normal"]
    st.font.name = FONT
    st.font.size = Pt(14)
    st.element.rPr.rFonts.set(qn("w:eastAsia"), FONT)
    pf = st.paragraph_format
    pf.line_spacing = 1.5
    pf.space_before = Pt(0)
    pf.space_after = Pt(0)
    pf.first_line_indent = Cm(1.25)
    pf.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    pf.widow_control = True

    for name, level in (("Heading 1", 1), ("Heading 2", 2)):
        hs = doc.styles[name]
        hs.font.name = FONT
        hs.font.size = Pt(14)
        hs.font.bold = True
        hs.font.italic = False
        hs.font.color.rgb = RGBColor(0, 0, 0)
        rpr = hs.element.get_or_add_rPr()
        rfonts = rpr.find(qn("w:rFonts"))
        if rfonts is None:
            rfonts = OxmlElement("w:rFonts")
            rpr.append(rfonts)
        for attr in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
            rfonts.set(qn(attr), FONT)
        for t in ("w:asciiTheme", "w:hAnsiTheme", "w:cstheme", "w:eastAsiaTheme"):
            if rfonts.get(qn(t)) is not None:
                del rfonts.attrib[qn(t)]
        hpf = hs.paragraph_format
        hpf.alignment = WD_ALIGN_PARAGRAPH.CENTER
        hpf.first_line_indent = Cm(0)
        hpf.line_spacing = 1.5
        hpf.space_before = Pt(0)
        hpf.space_after = Pt(12)
        hpf.keep_with_next = True
    return doc


def add_page_number(section):
    section.different_first_page_header_footer = True
    p = section.footer.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.first_line_indent = Cm(0)
    run = p.add_run()
    set_font(run, 12)
    for tag, text in (("begin", None), (None, "PAGE"), ("end", None)):
        if tag:
            el = OxmlElement("w:fldChar")
            el.set(qn("w:fldCharType"), tag)
        else:
            el = OxmlElement("w:instrText")
            el.set(qn("xml:space"), "preserve")
            el.text = text
        run._element.append(el)


def para(doc, text="", align=None, indent=True, bold=False, size=14, spacing=None,
         space_after=None, highlight=False):
    p = doc.add_paragraph()
    if align is not None:
        p.alignment = align
    if not indent:
        p.paragraph_format.first_line_indent = Cm(0)
    if spacing is not None:
        p.paragraph_format.line_spacing = spacing
    if space_after is not None:
        p.paragraph_format.space_after = Pt(space_after)
    if text:
        r = p.add_run(text)
        set_font(r, size, bold)
        if highlight:
            r.font.highlight_color = WD_COLOR_INDEX.YELLOW
    return p


def page_break(doc):
    p = doc.add_paragraph()
    p.paragraph_format.first_line_indent = Cm(0)
    p.add_run().add_break(WD_BREAK.PAGE)


def title_page(doc):
    c = WD_ALIGN_PARAGRAPH.CENTER
    for line in ("МИНОБРНАУКИ РОССИИ",
                 "Федеральное государственное бюджетное образовательное учреждение",
                 "высшего образования",
                 "«Чувашский государственный университет имени И.Н. Ульянова»",
                 "(ФГБОУ ВО «ЧГУ им. И.Н. Ульянова»)",
                 "Отдел подготовки и повышения квалификации научно-педагогических кадров"):
        para(doc, line, c, indent=False, spacing=1.15)
    for _ in range(4):
        para(doc, "", indent=False)
    para(doc, "РЕФЕРАТ", c, indent=False, bold=True, size=16)
    para(doc, "по истории и философии науки", c, indent=False)
    para(doc, "на тему: «" + TITLE + "»", c, indent=False, bold=True)
    para(doc, "", indent=False)
    para(doc, "Научная специальность", c, indent=False)
    para(doc, "5.1.4. «Уголовно-правовые науки»", c, indent=False)
    for _ in range(2):
        para(doc, "", indent=False)
    right = WD_ALIGN_PARAGRAPH.LEFT
    block = [("Выполнил:", False), ("аспирант 1 курса", False),
             ("очной формы обучения", True), (AUTHOR, False), ("", False),
             ("Проверил:", False), (CHECKER, True)]
    for text, hl in block:
        p = para(doc, text, right, indent=False, spacing=1.15, highlight=hl)
        p.paragraph_format.left_indent = Cm(9)
    for _ in range(2):
        para(doc, "", indent=False)
    para(doc, "Чебоксары – 2026", c, indent=False)


def headings():
    return [(t, txt) for t, txt in BODY if t in ("h1", "h2")]


def toc(doc, pages):
    para(doc, "Оглавление", WD_ALIGN_PARAGRAPH.CENTER, indent=False, bold=True, space_after=12)
    width = Mm(210 - 30 - 15)
    for kind, text in headings():
        p = doc.add_paragraph()
        pf = p.paragraph_format
        pf.first_line_indent = Cm(0)
        pf.alignment = WD_ALIGN_PARAGRAPH.LEFT
        pf.tab_stops.add_tab_stop(width, WD_TAB_ALIGNMENT.RIGHT, WD_TAB_LEADER.DOTS)
        pf.left_indent = Cm(0.6) if kind == "h2" else Cm(0)
        r = p.add_run(f"{text}\t{pages.get(text, '')}")
        set_font(r)
    for extra in ("Список использованной литературы",):
        p = doc.add_paragraph()
        p.paragraph_format.first_line_indent = Cm(0)
        p.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.LEFT
        p.paragraph_format.tab_stops.add_tab_stop(width, WD_TAB_ALIGNMENT.RIGHT, WD_TAB_LEADER.DOTS)
        r = p.add_run(f"{extra}\t{pages.get(extra, '')}")
        set_font(r)


CITE = re.compile(r"((?:\{[a-z0-9]+(?:\|[^}]*)?\})+)")
ONE = re.compile(r"\{([a-z0-9]+)(?:\|([^}]*))?\}")


def resolve_citations():
    order = []
    def number(key):
        if key not in SOURCES:
            raise KeyError(key)
        if key not in order:
            order.append(key)
        return order.index(key) + 1

    out = []
    for kind, payload in BODY:
        if kind in ("p", "li"):
            def repl(m):
                parts = []
                for key, page in ONE.findall(m.group(1)):
                    n = number(key)
                    parts.append(f"{n}, {page}" if page else f"{n}")
                return "[" + "; ".join(parts) + "]"
            payload = CITE.sub(repl, payload)
        out.append((kind, payload))
    missing = set(SOURCES) - set(order)
    if missing:
        raise SystemExit(f"Не процитированы: {sorted(missing)}")
    return out, order


def add_table(doc, rows):
    t = doc.add_table(rows=len(rows), cols=len(rows[0]))
    t.style = "Table Grid"
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    widths = [Cm(4.3), Cm(2.9), Cm(9.3)]
    t.autofit = False
    for j, w in enumerate(widths):
        t.columns[j].width = w
    for i, row in enumerate(rows):
        for j, text in enumerate(row):
            cell = t.cell(i, j)
            cell.width = widths[j]
            p = cell.paragraphs[0]
            p.paragraph_format.first_line_indent = Cm(0)
            p.paragraph_format.line_spacing = 1.0
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER if i == 0 or j < 2 else WD_ALIGN_PARAGRAPH.LEFT
            r = p.add_run(text)
            set_font(r, 12, bold=(i == 0))


def build_referat(pages):
    doc = setup_document()
    add_page_number(doc.sections[0])
    title_page(doc)
    page_break(doc)
    toc(doc, pages)

    body, order = resolve_citations()
    first = True
    for kind, payload in body:
        if kind == "h1":
            page_break(doc)
            doc.add_heading(payload, level=1)
        elif kind == "h2":
            doc.add_heading(payload, level=2)
        elif kind == "p":
            para(doc, payload)
        elif kind == "li":
            para(doc, "– " + payload)
        elif kind == "caption":
            p = para(doc, payload, WD_ALIGN_PARAGRAPH.LEFT, indent=False)
            p.paragraph_format.space_before = Pt(6)
            p.paragraph_format.keep_with_next = True
        elif kind == "table":
            add_table(doc, payload)
            para(doc, "", indent=False)

    page_break(doc)
    doc.add_heading("Список использованной литературы", level=1)
    for i, key in enumerate(order, 1):
        para(doc, f"{i}. {SOURCES[key]}")

    OUT.mkdir(exist_ok=True)
    path = OUT / "Реферат_Семенов_И.М._5.1.4.docx"
    doc.save(path)
    return path, len(order)


def build_annotation():
    doc = setup_document()
    left = WD_ALIGN_PARAGRAPH.LEFT
    for text, hl in ((AUTHOR, False), ("аспирант 1 курса", False),
                     ("Чувашского государственного университета им. И.Н. Ульянова", False),
                     ("Специальность 5.1.4. «Уголовно-правовые науки»", False),
                     ("Группа ________", True)):
        para(doc, text, left, indent=False, highlight=hl, spacing=1.15)
    para(doc, TITLE, WD_ALIGN_PARAGRAPH.CENTER, indent=False, bold=True, spacing=1.15)
    para(doc, ANNOTATION, spacing=1.15)
    path = OUT / "Аннотация_к_реферату_Семенов_И.М.docx"
    doc.save(path)
    return path


if __name__ == "__main__":
    pages = {}
    if len(sys.argv) > 1:
        pages = json.loads(Path(sys.argv[1]).read_text(encoding="utf-8"))
    ref, n = build_referat(pages)
    ann = build_annotation()
    print(ref, f"источников: {n}")
    print(ann)
