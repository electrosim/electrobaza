# -*- coding: utf-8 -*-
"""Word-версия лекции «Изучение правил техники электробезопасности»."""

import os
import re

from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt

from make_electrosafety_lecture import AFTER_TABLE, SECTIONS, TABLE

TOPIC = r"D:\Electrobaza\content\groups\1eo-24\mdk-04-02\semester-3\8-elektrobezopasnost"
OUT = os.path.join(TOPIC, "docs", "Лекция — Изучение правил техники электробезопасности.docx")
FONT = "Times New Roman"

CONCLUSION = (
    "Электробезопасность держится на трёх опорах: исправная техника и защитные устройства, "
    "правильный допуск к работе и постоянный контроль над тем, что происходит на рабочем месте. "
    "Знание правил бесполезно без их выполнения — именно нарушение порядка допуска и пренебрежение "
    "средствами защиты чаще всего становятся причиной электротравм."
)


def _rfonts(rpr):
    rf = rpr.find(qn("w:rFonts"))
    if rf is None:
        rf = OxmlElement("w:rFonts")
        rpr.insert(0, rf)
    for a in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
        rf.set(qn(a), FONT)


def rich(p, text, size=None, bold=None, italic=None):
    for tok in re.split(r"(\*\*[^*]+\*\*)", text):
        if not tok:
            continue
        if tok.startswith("**") and tok.endswith("**") and len(tok) > 4:
            r = p.add_run(tok[2:-2])
            r.bold = True
        else:
            r = p.add_run(tok)
        _rfonts(r._element.get_or_add_rPr())
        r.font.name = FONT
        if size is not None:
            r.font.size = Pt(size)
        if bold is not None:
            r.bold = bold
        if italic is not None:
            r.italic = italic


def para(doc, text):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p.paragraph_format.first_line_indent = Cm(0.8)
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.line_spacing = 1.07
    rich(p, text)


def heading(doc, text):
    p = doc.add_paragraph(style="Heading 1")
    rich(p, text)


def shade(cell, color="E8F0EC"):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), color)
    tcPr.append(shd)


def build():
    from docx.shared import RGBColor

    doc = Document()
    s = doc.sections[0]
    s.page_width, s.page_height = Cm(21), Cm(29.7)
    s.left_margin = s.right_margin = s.top_margin = s.bottom_margin = Cm(2)

    normal = doc.styles["Normal"]
    _rfonts(normal.element.get_or_add_rPr())
    normal.font.size = Pt(11)
    normal.paragraph_format.space_after = Pt(2)
    normal.paragraph_format.line_spacing = 1.07

    h1 = doc.styles["Heading 1"]
    _rfonts(h1.element.get_or_add_rPr())
    h1.font.size = Pt(11.5)
    h1.font.bold = True
    h1.font.color.rgb = RGBColor(0, 0, 0)
    h1.paragraph_format.space_before = Pt(5)
    h1.paragraph_format.space_after = Pt(2)
    h1.paragraph_format.line_spacing = 1.05
    h1.paragraph_format.keep_with_next = True

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_after = Pt(4)
    rich(p, "Изучение правил техники электробезопасности", size=14, bold=True)

    for title, paragraphs in SECTIONS:
        heading(doc, title)
        for text in paragraphs:
            para(doc, text)

    cap, head, rows = TABLE
    c = doc.add_paragraph()
    c.paragraph_format.space_before = Pt(4)
    c.paragraph_format.space_after = Pt(2)
    c.paragraph_format.keep_with_next = True
    rich(c, "Таблица 1 — " + cap, size=9, italic=True)

    t = doc.add_table(rows=1, cols=len(head))
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    t.style = "Table Grid"
    widths = [Cm(5.0), Cm(12.0)]
    for i, h in enumerate(head):
        cell = t.rows[0].cells[i]
        cell.width = widths[i]
        cell.text = ""
        pp = cell.paragraphs[0]
        pp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        pp.paragraph_format.space_after = Pt(0)
        rich(pp, h, size=9, bold=True)
        shade(cell)
    for row in rows:
        cells = t.add_row().cells
        for i, value in enumerate(row):
            cells[i].width = widths[i]
            cells[i].text = ""
            pp = cells[i].paragraphs[0]
            pp.paragraph_format.space_after = Pt(0)
            pp.alignment = WD_ALIGN_PARAGRAPH.LEFT if i == 0 else WD_ALIGN_PARAGRAPH.JUSTIFY
            rich(pp, value, size=9)

    after = doc.add_paragraph()
    after.paragraph_format.space_after = Pt(0)
    rich(after, "", size=6)

    for title, paragraphs in AFTER_TABLE:
        heading(doc, title)
        for text in paragraphs:
            para(doc, text)

    heading(doc, "Краткий вывод")
    para(doc, CONCLUSION)

    os.makedirs(os.path.dirname(OUT), exist_ok=True)
    doc.save(OUT)
    print("saved:", OUT)


if __name__ == "__main__":
    build()
