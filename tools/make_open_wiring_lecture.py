# -*- coding: utf-8 -*-
"""Лекция «Монтаж открытой электропроводки» (1МЭ-25, МДК 05.01)."""

import os
import re

from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

BASE = r"D:\Electrobaza\content\groups\1me-25\mdk-05-01\5-otkrytaya-elektroprovodka"
IMG = os.path.join(BASE, "images")
OUT = os.path.join(BASE, "docs", "Лекция — Монтаж открытой электропроводки.docx")
FONT = "Times New Roman"


def _rfonts(rpr):
    rf = rpr.find(qn("w:rFonts"))
    if rf is None:
        rf = OxmlElement("w:rFonts")
        rpr.insert(0, rf)
    for a in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
        rf.set(qn(a), FONT)


def style_font(style, size=None, bold=None, color=None):
    rpr = style.element.get_or_add_rPr()
    _rfonts(rpr)
    style.font.name = FONT
    if size is not None:
        style.font.size = Pt(size)
    if bold is not None:
        style.font.bold = bold
    if color is not None:
        style.font.color.rgb = color
        col = rpr.find(qn("w:color"))
        if col is not None:
            for a in ("w:themeColor", "w:themeShade", "w:themeTint"):
                if col.get(qn(a)) is not None:
                    del col.attrib[qn(a)]


def rich(p, text, size=None, bold=None, italic=None):
    for tok in re.split(r"(\*\*[^*]+\*\*|\*[^*]+\*)", text):
        if not tok:
            continue
        if tok.startswith("**") and tok.endswith("**") and len(tok) > 4:
            r = p.add_run(tok[2:-2]); _rfonts(r._element.get_or_add_rPr()); r.bold = True
        elif tok.startswith("*") and tok.endswith("*") and len(tok) > 2:
            r = p.add_run(tok[1:-1]); _rfonts(r._element.get_or_add_rPr()); r.italic = True
        else:
            r = p.add_run(tok); _rfonts(r._element.get_or_add_rPr())
        r.font.name = FONT
        if size is not None:
            r.font.size = Pt(size)
        if bold is not None:
            r.bold = bold
        if italic is not None:
            r.italic = italic


def para(doc, text, indent=0.8):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    if indent:
        p.paragraph_format.first_line_indent = Cm(indent)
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


def table(doc, caption, header, rows, widths):
    c = doc.add_paragraph()
    c.paragraph_format.space_before = Pt(4)
    c.paragraph_format.space_after = Pt(2)
    c.paragraph_format.keep_with_next = True
    rich(c, caption, size=9, italic=True)

    t = doc.add_table(rows=1, cols=len(header))
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    t.style = "Table Grid"
    for i, h in enumerate(header):
        cell = t.rows[0].cells[i]
        cell.width = widths[i]
        cell.text = ""
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_after = Pt(0)
        rich(p, h, size=9, bold=True)
        shade(cell)
    for row in rows:
        cells = t.add_row().cells
        for i, value in enumerate(row):
            cells[i].width = widths[i]
            cells[i].text = ""
            p = cells[i].paragraphs[0]
            p.paragraph_format.space_after = Pt(0)
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if i == 0 else WD_ALIGN_PARAGRAPH.JUSTIFY
            rich(p, value, size=9)
    after = doc.add_paragraph()
    after.paragraph_format.space_after = Pt(0)
    rich(after, "", size=6)


def figure(doc, name, width_cm, caption):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(3)
    p.paragraph_format.space_after = Pt(1)
    p.paragraph_format.keep_with_next = True
    sh = p.add_run().add_picture(os.path.join(IMG, name), width=Cm(width_cm))
    sp = sh._inline.graphic.graphicData.pic.spPr
    ln = OxmlElement("a:ln"); ln.set("w", "0"); ln.append(OxmlElement("a:noFill")); sp.append(ln)
    c = doc.add_paragraph()
    c.alignment = WD_ALIGN_PARAGRAPH.CENTER
    c.paragraph_format.space_before = Pt(1)
    c.paragraph_format.space_after = Pt(4)
    rich(c, caption, size=9, italic=True)


def build():
    doc = Document()
    s = doc.sections[0]
    s.page_width, s.page_height = Cm(21), Cm(29.7)
    s.left_margin = s.right_margin = s.top_margin = s.bottom_margin = Cm(2)

    normal = doc.styles["Normal"]
    style_font(normal, size=11)
    normal.paragraph_format.space_after = Pt(2)
    normal.paragraph_format.line_spacing = 1.07

    h1 = doc.styles["Heading 1"]
    style_font(h1, size=11.5, bold=True, color=RGBColor(0, 0, 0))
    h1.paragraph_format.space_before = Pt(5)
    h1.paragraph_format.space_after = Pt(2)
    h1.paragraph_format.line_spacing = 1.05
    h1.paragraph_format.keep_with_next = True

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_after = Pt(4)
    rich(p, "Монтаж открытой электропроводки", size=14, bold=True)

    para(doc, "Открытой называют электропроводку, проложенную по поверхности стен, потолков "
              "и конструкций, без заделки в строительные основания. Её применяют в деревянных "
              "домах, производственных и складских помещениях, торговых залах, а также при "
              "ремонте, когда штробление стен нежелательно или запрещено.")

    heading(doc, "Способы открытой прокладки")
    para(doc, "**Непосредственно по основанию** кабель крепят скобами, клипсами или хомутами. "
              "Способ прост, но кабель остаётся доступным для механических повреждений, поэтому "
              "применяется там, где нет опасности зацепить проводку.")
    para(doc, "**В кабель-каналах и коробах** кабель защищён от повреждений и влаги, а проводку "
              "можно дополнить или заменить, не снимая короб. Пластиковые короба удобны в офисах, "
              "квартирах и торговых помещениях; в производственных цехах применяют металлические "
              "лотки и короба.")
    para(doc, "**В гофротрубе, металлорукаве или жёсткой трубе** кабель защищён от механических "
              "воздействий и агрессивной среды. Гофра и металлорукав крепятся скобами с шагом, "
              "указанным изготовителем; труба применяется в помещениях с повышенной опасностью.")
    para(doc, "**На лотках и на тросу** прокладывают магистральные линии в цехах, складах "
              "и торговых залах. Лотки обеспечивают доступ к кабелю по всей длине, тросовая "
              "проводка не требует крепления к стенам и не загромождает помещение.")
    figure(doc, "tray.jpg", 9.5, "Рисунок 1 — Кабели, проложенные открыто в лотке")

    heading(doc, "Материалы и изделия")
    para(doc, "Для открытой прокладки применяют кабели с медными жилами в негорючей оболочке "
              "с низким дымовыделением — например, ВВГнг-LS или NYM. Сечение выбирают по нагрузке "
              "и проверяют по допустимому току; для групповых линий освещения и розеток "
              "в жилых помещениях обычно достаточно 1,5–2,5 мм².")
    para(doc, "Крепёж подбирают по основанию: в бетон и кирпич — дюбели и шурупы, в гипсокартон — "
              "дюбели для пустотелых конструкций, в дерево — шурупы. Для коробов и гофры "
              "используют штатные клипсы и скобы, для лотков — консоли, подвесы и профиль.")
    para(doc, "Розетки, выключатели и распределительные коробки при открытой проводке применяют "
              "в исполнении для наружной установки: они крепятся на поверхность стены и не требуют "
              "подрозетника, заделанного в стену.")

    heading(doc, "Инструмент и приспособления")
    para(doc, "Для разметки нужны рулетка, уровень, отвес и маркер. Отверстия сверлят "
              "перфоратором или дрелью, крепёж заворачивают шуруповёртом. Кабель режут "
              "бокорезами или ножом, изоляцию снимают стриппером, жилы обжимают пресс-клещами.")
    para(doc, "Для работы на высоте применяют устойчивую стремянку или подмости, а не "
              "случайные предметы. Перед началом работ проверяют исправность инструмента "
              "и наличие средств защиты, а рабочее место освобождают от лишних предметов.")

    heading(doc, "Требования к прокладке")
    para(doc, "Трассы прокладывают по кратчайшему пути, но с учётом удобства обслуживания. "
              "Кабель не должен провисать: шаг крепления принимают по инструкции изготовителя, "
              "как правило не более 0,5 м на горизонтальных участках и 0,3–0,4 м на вертикальных.")
    para(doc, "Расстояния до трубопроводов, отопительных приборов и других коммуникаций "
              "принимают по ПУЭ и требованиям изготовителей. При пересечении с трубами кабель "
              "прокладывают в защитной гильзе; через стены и перекрытия его пропускают в гильзе "
              "с заделкой зазора негорючим материалом.")
    para(doc, "Открытую проводку нельзя крепить непосредственно на горючие основания: применяют "
              "подкладку из негорючего материала или металлическую трубу. В местах, доступных "
              "для посторонних, проводку защищают от механических повреждений коробом или трубой.")

    heading(doc, "Особенности монтажа в деревянных домах")
    para(doc, "В деревянном доме открытая проводка — основной способ монтажа, поскольку "
              "скрытая прокладка в горючих конструкциях ограничена. Кабель прокладывают "
              "по негорючей подкладке, в металлорукаве или трубе, а розетки и выключатели "
              "применяют в исполнении для наружной установки.")
    para(doc, "Металлические короба и трубы заземляют, вводы в конструкции выполняют через "
              "гильзы, а линии защищают устройством защитного отключения. Соединения выполняют "
              "только в коробках, доступных для осмотра.")

    table(
        doc,
        "Таблица 1 — Способы открытой прокладки электропроводки",
        ["Способ", "Изделия и крепёж", "Где применяют", "Особенности"],
        [
            ["По основанию", "Скобы, клипсы, хомуты", "Подсобные помещения, чердаки",
             "Простота; нужна защита от повреждений"],
            ["В коробах и каналах", "Пластиковые или металлические короба",
             "Офисы, квартиры, торговые залы", "Защита кабеля, возможность замены"],
            ["В трубах и гофре", "Гофротруба, металлорукав, жёсткая труба",
             "Производственные помещения, сырые зоны", "Защита от среды и повреждений"],
            ["На лотках", "Лотки, консоли, подвесы", "Цеха, склады, магистральные линии",
             "Доступ по всей длине, много кабелей"],
            ["На тросу", "Трос, натяжные устройства, подвесы", "Цеха и склады с высокими потолками",
             "Не требует крепления к стенам"],
        ],
        [Cm(3.4), Cm(4.6), Cm(4.6), Cm(4.4)],
    )

    heading(doc, "Порядок монтажа")
    para(doc, "Работы начинают с разметки трасс и мест установки коробок, розеток и аппаратов. "
              "Разметку сверяют с проектом: трасса не должна пересекать дверные проёмы под углом, "
              "проходить ближе допустимого к трубам и нагревательным приборам.")
    para(doc, "Затем крепят элементы проводки: короба, лотки, гофру, коробки и подрозетники "
              "наружной установки. После этого прокладывают кабель, оставляя запас в коробках "
              "для разделки, и крепят его с принятым шагом.")
    para(doc, "Далее выполняют разделку жил и подключение: соединения — только опрессовкой, "
              "сваркой, пайкой или зажимами, с изоляцией, равноценной изоляции жилы. В коробках "
              "жилы укладывают компактно, чтобы крышка закрывалась без натяжения.")
    figure(doc, "wiring.jpg", 10.5, "Рисунок 2 — Открытая проводка по потолку торгового зала")

    heading(doc, "Контроль и типичные ошибки")
    para(doc, "После монтажа проверяют крепление и целостность оболочки кабеля, отсутствие "
              "пережимов и острых кромок, надёжность контактов и маркировку. Затем измеряют "
              "сопротивление изоляции, проверяют работу защитных аппаратов и целостность цепей "
              "заземления.")
    para(doc, "Частые ошибки: прокладка кабеля вплотную к горячим трубам, крепление на горючее "
              "основание без подкладки, недостаточный шаг крепления и провисание, соединения "
              "скруткой в коробке, отсутствие защиты там, где кабель доступен для прикосновения.")

    heading(doc, "Краткий вывод")
    para(doc, "Открытая электропроводка проще скрытой по монтажу и удобнее в обслуживании, "
              "но требует защиты кабеля от механических повреждений и правильного выбора "
              "способа прокладки. Короб, труба или лоток не просто «прячут» провод — они "
              "обеспечивают её долговечность и безопасность, а соблюдение требований ПУЭ "
              "делает проводку пригодной к приёмке.")

    heading(doc, "Вопросы для самопроверки")
    for i, q in enumerate([
        "Чем открытая электропроводка отличается от скрытой?",
        "В каких случаях применяют прокладку в коробах, а в каких — на лотках?",
        "Почему кабель нельзя крепить непосредственно на горючее основание?",
        "Как выполняют проход кабеля через стену?",
        "Какие проверки выполняют после монтажа открытой проводки?",
    ], 1):
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        p.paragraph_format.left_indent = Cm(0.75)
        p.paragraph_format.first_line_indent = Cm(-0.75)
        p.paragraph_format.space_after = Pt(1)
        p.paragraph_format.line_spacing = 1.05
        rich(p, f"{i}.\t{q}")

    os.makedirs(os.path.dirname(OUT), exist_ok=True)
    doc.save(OUT)
    print("saved:", OUT)


if __name__ == "__main__":
    build()
