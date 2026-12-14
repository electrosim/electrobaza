# -*- coding: utf-8 -*-
"""Лекция «Квартирные электрические щиты» (1МЭ-25, МДК 05.02): Word + HTML + схема."""

import os
import re
import shutil
import subprocess
import tempfile
import time
import uuid

from PIL import Image
from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

BASE = r"D:\Electrobaza\content\groups\1me-25\mdk-05-02\7-kvartirnye-elektricheskie-shchity"
IMG = os.path.join(BASE, "images")
DOCS = os.path.join(BASE, "docs")
OUT_DOCX = os.path.join(DOCS, "Лекция — Квартирные электрические щиты.docx")
OUT_HTML = os.path.join(BASE, "Лекция.html")
FONT = "Times New Roman"
CHROME = r"C:\Program Files\Google\Chrome\Application\chrome.exe"
SRC = r"C:\Users\user\AppData\Local\Temp\ex"


# --------------------------------------------------------------------------
# Однолинейная схема (SVG -> PNG)
# --------------------------------------------------------------------------
def scheme_svg():
    W, H = 1100, 540
    e = [f'<svg xmlns="http://www.w3.org/2000/svg" width="{W}" height="{H}" viewBox="0 0 {W} {H}" '
         f'font-family="Arial, Helvetica, sans-serif">']
    e.append(f'<rect width="{W}" height="{H}" fill="#ffffff"/>')

    def t(x, y, s, size=15, bold=False, fill="#1a1a1a", anchor="middle"):
        w = ' font-weight="bold"' if bold else ""
        return (f'<text x="{x}" y="{y}" font-size="{size}"{w} fill="{fill}" '
                f'text-anchor="{anchor}">{s}</text>')

    def box(x1, y1, x2, y2, txt1, txt2="", fill="#f0f7f2", stroke="#2f7d5b", size=15):
        out = [f'<rect x="{x1}" y="{y1}" width="{x2-x1}" height="{y2-y1}" rx="7" '
               f'fill="{fill}" stroke="{stroke}" stroke-width="2"/>']
        cx = (x1 + x2) / 2
        cy = (y1 + y2) / 2
        if txt2:
            out.append(t(cx, cy - 2, txt1, size, True))
            out.append(t(cx, cy + 17, txt2, size - 1))
        else:
            out.append(t(cx, cy + 6, txt1, size, True))
        return out

    # ввод
    e.append(t(16, 26, "Однофазный ввод 220 В  (L, N, PE)", 17, True, anchor="start"))
    e.append(f'<line x1="62" y1="72" x2="42" y2="72" stroke="#1a1a1a" stroke-width="2.5"/>')
    # счётчик
    e += box(42, 42, 250, 102, "Счётчик", "электроэнергии, kWh")
    e.append('<line x1="250" y1="72" x2="282" y2="72" stroke="#1a1a1a" stroke-width="2.5"/>')
    e += box(282, 42, 500, 102, "QF1", "2P 80 А, C")
    e.append('<line x1="500" y1="72" x2="530" y2="72" stroke="#1a1a1a" stroke-width="2.5"/>')
    e += box(530, 42, 800, 102, "УЗО1", "2P 80 А / 300 мА", "#eef4fc", "#3f6fa8")
    # выход УЗО1 -> шина
    e.append('<polyline points="800,72 1050,72 1050,140 40,140" fill="none" '
             'stroke="#1a1a1a" stroke-width="3" stroke-linejoin="round"/>')
    e.append(t(1058, 136, "L", 16, True, anchor="start"))
    e.append(t(40, 130, "фаза (шина L)", 13, False, anchor="start", fill="#555"))

    cxs = [90, 274, 458, 642, 826, 1010]
    groups = ["Г1 Освещение", "Г2 Розетки", "Г3 Кухня", "Г4 Санузел", "Г5 Плита", "Г6 Кондиционер"]
    cables = ["3×1,5 мм²", "3×2,5 мм²", "3×2,5 мм²", "3×2,5 мм²", "3×4 мм²", "3×2,5 мм²"]
    breakers = ["6 А (B)", "16 А (C)", "20 А (C)", "16 А (C)", "25 А (C)", "16 А (C)"]
    rcds = [None, "УЗО2 30 мА", "УЗО2 30 мА", "УЗО3 10 мА", "УЗО2 30 мА", "УЗО2 30 мА"]

    for i, cx in enumerate(cxs):
        e.append(f'<line x1="{cx}" y1="140" x2="{cx}" y2="162" stroke="#1a1a1a" stroke-width="2.5"/>')
        e += box(cx - 72, 162, cx + 72, 204, breakers[i], fill="#eef7f0", stroke="#2f7d5b", size=16)
        if rcds[i]:
            e.append(f'<line x1="{cx}" y1="204" x2="{cx}" y2="216" stroke="#1a1a1a" stroke-width="2.5"/>')
            e += box(cx - 72, 216, cx + 72, 256, rcds[i], fill="#eef4fc", stroke="#3f6fa8", size=14)
            y0 = 256
        else:
            y0 = 204
        e.append(f'<line x1="{cx}" y1="{y0}" x2="{cx}" y2="286" stroke="#1a1a1a" stroke-width="2.5"/>')
        e.append(f'<circle cx="{cx}" cy="286" r="4.5" fill="#1a1a1a"/>')
        e.append(t(cx, 312, groups[i], 15, True))
        e.append(t(cx, 333, cables[i], 14))

    # шины N и PE
    e.append('<line x1="40" y1="392" x2="1050" y2="392" stroke="#2c63aa" stroke-width="4"/>')
    e.append(t(46, 382, "Шина N", 13, True, anchor="start", fill="#2c63aa"))
    e.append('<line x1="40" y1="424" x2="1050" y2="424" stroke="#2e7d32" stroke-width="4"/>')
    e.append(t(46, 444, "Шина PE", 13, True, anchor="start", fill="#2e7d32"))
    e.append(t(550, 480, "PEN-проводник разделён на вводе на N и PE; после разделения соединять N и PE нельзя.", 15, False, fill="#444"))
    e.append(t(550, 506, "Для упрощения показана только фаза: нулевые проводники групп идут к шине N, защитные — к шине PE.", 13, False, fill="#666"))
    e.append("</svg>")
    return "\n".join(e)


def make_scheme():
    os.makedirs(IMG, exist_ok=True)
    svg = scheme_svg()
    html = ("<!DOCTYPE html><html lang=\"ru\"><head><meta charset=\"utf-8\">"
            "<style>html,body{margin:0;padding:0;background:#fff}svg{display:block}</style></head><body>"
            + svg + "</body></html>")
    hp = os.path.join(IMG, "_scheme.html")
    open(hp, "w", encoding="utf-8").write(html)
    png = os.path.join(IMG, "scheme.png")
    prof = os.path.join(tempfile.gettempdir(), "chr-scheme-" + uuid.uuid4().hex[:8])
    subprocess.run([CHROME, "--headless=old", "--disable-gpu", "--hide-scrollbars",
                    "--force-device-scale-factor=2", "--window-size=1100,540",
                    "--screenshot=" + png, "--user-data-dir=" + prof,
                    "file:///" + hp.replace("\\", "/")],
                   stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
    for _ in range(30):
        if os.path.exists(png) and os.path.getsize(png) > 1000:
            break
        time.sleep(0.5)
    os.remove(hp)
    return png


def prepare_photos():
    os.makedirs(IMG, exist_ok=True)
    # Фото 1 — щит в доме старой постройки (общественное достояние, Wikimedia Commons)
    shutil.copyfile(os.path.join(SRC, "ussr-after.jpg"), os.path.join(IMG, "figure-1.jpg"))
    # Фото 2 — современный щит с модульными аппаратами (общественное достояние, Wikimedia Commons)
    im = Image.open(os.path.join(SRC, "meter-breakers.jpg")).convert("RGB")
    im.thumbnail((1400, 1400), Image.LANCZOS)
    im.save(os.path.join(IMG, "figure-2.jpg"), "JPEG", quality=88)


# --------------------------------------------------------------------------
# Содержание
# --------------------------------------------------------------------------
INTRO = ("Квартирный электрический щит — это распределительный пункт квартиры: от него отходят "
         "групповые линии освещения, розеток, кухни, санузла, плиты и кондиционера. В щите "
         "устанавливают вводной аппарат, счётчик, автоматические выключатели, УЗО и шины N и PE. "
         "От того, как собран щит, зависят электробезопасность и пожарная безопасность квартиры.")

BLOCKS = [
    ("h2", "Назначение и классификация щитов"),
    ("p", "По месту в системе электроснабжения различают несколько видов устройств."),
    ("ul", [
        "**ВРУ (вводно-распределительное устройство)** — общий щит здания: принимает питание от "
        "внешней сети и распределяет его по стоякам и этажам.",
        "**ВУ (вводное устройство)** — узел на вводе; может быть отдельным шкафом или входить "
        "в состав ВРУ.",
        "**ЩР (щит распределительный)** — групповой щит, который делит входящую линию на группы. "
        "Квартирный щит — это щит распределительный; его также называют квартирным щитком или "
        "ЩУР — щитом учёта и распределения.",
        "**Этажный щит** — устанавливается на лестничной площадке; в домах старой постройки от него "
        "питаются несколько квартир, а счётчики стоят на этаже (рисунок 1).",
    ]),
    ("p", "По исполнению квартирные щиты бывают встраиваемыми (в нишу стены) и навесными; "
          "с пластиковым или металлическим корпусом; однофазными (220 В) и трёхфазными (380 В); "
          "на 12, 18, 24 или 36 модулей. При выборе корпуса оставляют 20–30 % свободных модулей — "
          "для новых линий и реле напряжения. В сухом помещении корпус должен иметь степень защиты "
          "не ниже IP20, во влажных зонах — выше."),
    ("figure", "figure-1.jpg", 8.4,
     "Рисунок 1 — Этажный щит в доме старой постройки: три счётчика на квартиры"),

    ("h2", "Состав квартирного щита"),
    ("p", "Типовой однофазный квартирный щит включает следующие элементы."),
    ("ul", [
        "**Вводной автоматический выключатель** — двухполюсный для однофазного ввода; отключает "
        "всю квартиру и защищает вводной кабель от перегрузки и короткого замыкания.",
        "**Счётчик электроэнергии** — включается на вводе, его клеммы пломбируют.",
        "**Шины N и PE** — нулевая рабочая и нулевая защитная. Совмещённый PEN-проводник в системе "
        "TN-C-S делят на N и PE; после разделения соединять N и PE нельзя.",
        "**Групповые автоматические выключатели** — по одному на каждую группу: освещение, "
        "розетки, кухня, санузел, плита, кондиционер.",
        "**УЗО и дифавтоматы** — защита от токов утечки: на вводе — противопожарное УЗО 300 мА, "
        "на розеточные группы — 30 мА, на санузел — 10 мА.",
        "**Реле напряжения** — отключает питание при аварийном отклонении напряжения; ставят по "
        "заданию заказчика.",
        "**Монтажная часть** — DIN-рейка 35 мм, клеммники, кабельные вводы, маркировка.",
    ]),
    ("p", "Аппараты на DIN-рейке ставят в один ряд, чтобы каждый был доступен для обслуживания. "
          "Группы и кабели подписывают: номер, назначение, номинал."),
    ("figure", "figure-2.jpg", 8.2,
     "Рисунок 2 — Современный электрощит с модульными аппаратами на DIN-рейке"),

    ("h2", "Однолинейная схема и маркировка групп"),
    ("p", "Однолинейная схема показывает путь тока по цепям и порядок включения аппаратов: "
          "ввод — счётчик — вводной автомат — УЗО — групповые автоматы (рисунок 3). От групповых "
          "аппаратов линии идут к нагрузке; нулевые и защитные проводники подключаются к шинам N и PE."),
    ("p", "На схеме и на дверце щита подписывают группы: **Г1 — освещение**, **Г2 — розетки жилых "
          "комнат**, **Г3 — кухня**, **Г4 — санузел**, **Г5 — плита**, **Г6 — кондиционер**. Каждый "
          "кабель маркируют у клемм: номер группы, назначение и сечение."),
    ("figure", "scheme.png", 16.2,
     "Рисунок 3 — Однолинейная схема квартирного щита (пример)"),
    ("p", "Обозначения на схеме: **QF** — автоматический выключатель, **УЗО** — устройство защитного "
          "отключения, **ВРУ** — вводно-распределительное устройство, **ЩР** — щит распределительный, "
          "**N** — нулевой рабочий проводник, **PE** — нулевой защитный проводник, **PEN** — совмещённый "
          "нулевой проводник."),

    ("h2", "Выбор номиналов: пример расчёта"),
    ("p", "Расчётный ток группы определяют по формуле"),
    ("formula", "I~расч~ = P~расч~ · 1000 / (U · cos φ)"),
    ("p", "При U = 220 В и cos φ = 1: I~расч~ = P~расч~ · 1000 / 220. Номинал автоматического "
          "выключателя выбирают из условия"),
    ("formula", "I~расч~ ≤ I~ном~ ≤ I~доп~"),
    ("p", "где I~доп~ — допустимый ток кабеля. Номинал берут ближайшим большим к расчётному току, "
          "но не больше I~доп~. Для освещения применяют характеристику B, для розеток, кухни и "
          "двигателей — C. Вводной автомат выбирают селективным: его номинал больше номиналов "
          "групповых автоматов."),
    ("p", "В таблице 1 приведён расчёт для однофазной квартиры с электрической плитой: для каждой "
          "группы указаны P~расч~, I~расч~, кабель, автомат и УЗО."),
    ("table", "Таблица 1 — Расчёт групп квартирного щита (U = 220 В, cos φ = 1)",
     ["Группа", "Pрасч, кВт", "Iрасч, А", "Кабель", "Автомат", "УЗО"],
     [
         ["Г1 — Освещение", "0,38", "1,73", "3×1,5", "6 А, B", "—"],
         ["Г2 — Розетки жилых комнат", "3,00", "13,6", "3×2,5", "16 А, C", "30 мА"],
         ["Г3 — Кухня, розетки", "4,40", "20,0", "3×2,5", "20 А, C", "30 мА"],
         ["Г4 — Санузел", "3,20", "14,5", "3×2,5", "16 А, C", "10 мА"],
         ["Г5 — Плита электрическая", "4,50", "20,5", "3×4", "25 А, C", "30 мА"],
         ["Г6 — Кондиционер", "1,50", "6,8", "3×2,5", "16 А, C", "30 мА"],
         ["Ввод (ЩР)", "16,98", "77,2", "3×16", "80 А, C", "300 мА"],
     ]),
    ("p", "Проверка для Г2: I~расч~ = 3,00 · 1000 / 220 = 13,6 А; ближайший номинал — 16 А; кабель "
          "3×2,5 мм² имеет I~доп~ = 27 А, условие 13,6 ≤ 16 ≤ 27 выполняется. Для ввода: "
          "16,98 · 1000 / 220 = 77,2 А; принимаем автомат 80 А и кабель 3×16 мм² (I~доп~ = 85 А), УЗО 300 мА."),

    ("h2", "Монтаж, требования ПУЭ и безопасность"),
    ("ul", [
        "Щит устанавливают в прихожей или коридоре, в доступном для обслуживания месте; в санузле "
        "его размещать нельзя. Дверца должна открываться свободно.",
        "Монтаж ведут только при снятом напряжении: отключают вводной автомат, проверяют отсутствие "
        "напряжения указателем, вывешивают плакат «Не включать — работают люди», применяют "
        "изолированный инструмент и СИЗ. В действующей электроустановке работы выполняют по "
        "наряду-допуску или распоряжению.",
        "В щите разделяют PEN на N и PE, подключают PE к шине PE и к корпусу щита; все металлические "
        "части заземляют.",
        "Кабели заводят через гермовводы, жилы подключают к клеммам или автоматам без скруток; "
        "зажимы затягивают равномерно. Нули разных УЗО не соединяют между собой.",
        "После сборки проверяют соответствие схеме, сопротивление изоляции, срабатывание УЗО кнопкой "
        "«Тест», протяжку контактов; при приёмке измеряют петлю «фаза — ноль» и сопротивление заземления.",
    ]),

    ("h2", "Последовательность сборки щита"),
    ("ol", [
        "Изучают однолинейную схему и перечень групп, подбирают аппараты по расчётному току и сечению кабеля.",
        "Размечают место установки, закрепляют корпус, устанавливают DIN-рейку и шины N и PE.",
        "Монтируют вводной автомат, счётчик, УЗО, групповые автоматы и реле напряжения в порядке схемы.",
        "Подключают ввод: фазу и N — через вводной автомат, PE — на шину PE; при системе TN-C-S разделяют PEN.",
        "Заводят групповые кабели через гермовводы, зачищают и подключают жилы к автоматам, шинам N и PE.",
        "Устанавливают клеммники, маркируют группы и кабели, крепят таблицу групп на дверцу щита.",
        "Проверяют сопротивление изоляции, непрерывность PE, срабатывание УЗО и затяжку контактов.",
        "Закрывают щит, оформляют протокол и передают щит в эксплуатацию.",
    ]),

    ("h2", "Типичные ошибки и проверка"),
    ("ul", [
        "Соединение N и PE после разделения PEN — ложные срабатывания УЗО и опасность поражения током.",
        "Автомат завышенного номинала на тонком кабеле: например, 25 А на 3×1,5 мм²; условие "
        "I~ном~ ≤ I~доп~ не выполняется.",
        "Отсутствие УЗО на розеточных группах или неверная уставка: 30 мА вместо 10 мА в санузле.",
        "Нули разных групп, объединённые после УЗО; подключение нагрузки до УЗО.",
        "Неподписанные группы и кабели: при аварии трудно найти линию.",
        "Работа под напряжением, без проверки его отсутствия и без плаката.",
    ]),
    ("p", "Перед вводом в эксплуатацию проверяют: соответствие схеме, надёжность контактов, "
          "целостность изоляции, срабатывание УЗО кнопкой «Тест», сопротивление изоляции мегаомметром "
          "и петлю «фаза — ноль». Результаты оформляют протоколом."),

    ("h2", "Проверка и измерения"),
    ("ul", [
        "**Внешний осмотр** — целостность корпуса и аппаратов, маркировка, отсутствие оголённых жил, "
        "надёжность крепления.",
        "**Сопротивление изоляции** — мегаомметром 500 В между фазой, нулём и PE; не менее 0,5 МОм.",
        "**Непрерывность PE** — от шины PE до корпуса щита и металлических частей оборудования.",
        "**Петля «фаза — ноль»** — измеряют ток однофазного короткого замыкания и проверяют время "
        "отключения автомата.",
        "**УЗО** — кнопкой «Тест» и прибором проверяют ток утечки и время срабатывания.",
        "**Затяжка контактов** — протягивают винты клемм динамометрической отвёрткой по паспорту аппарата.",
        "**Маркировка** — сверяют подписи групп со схемой и таблицей на дверце щита.",
    ]),
    ("p", "На дверце щита размещают однолинейную схему, таблицу групп и предупреждающий знак "
          "«Осторожно! Электрическое напряжение». Результаты проверок оформляют протоколом; кнопку "
          "«Тест» УЗО нажимают ежемесячно, осмотр и протяжку контактов выполняют по графику."),

    ("h2", "Краткий вывод"),
    ("p", "Квартирный щит — главный распределительный узел квартиры. Его собирают по однолинейной "
          "схеме: ввод, счётчик, вводной автомат, УЗО, групповые автоматы и шины N и PE. Номиналы "
          "выбирают по расчётным токам с проверкой I~расч~ ≤ I~ном~ ≤ I~доп~, а УЗО — по назначению "
          "групп. Монтаж ведут при снятом напряжении, а после сборки щит проверяют измерениями и "
          "кнопкой «Тест»."),

    ("h2", "Вопросы для самопроверки"),
    ("ol", [
        "Чем ВРУ отличается от квартирного щита и зачем нужен этажный щит?",
        "Какие аппараты входят в состав квартирного щита?",
        "Как разделяют PEN-проводник и почему нельзя соединять N и PE после разделения?",
        "Какое условие используют для выбора номинала автоматического выключателя?",
        "Какое УЗО ставят на розеточные группы, санузел и ввод?",
        "Перечислите последовательность безопасного монтажа щита.",
        "Найдите ошибку: автомат 25 А установлен на кабель 3×1,5 мм².",
    ]),
]


# --------------------------------------------------------------------------
# Word
# --------------------------------------------------------------------------
def _rfonts(rpr):
    rf = rpr.find(qn("w:rFonts"))
    if rf is None:
        rf = OxmlElement("w:rFonts")
        rpr.insert(0, rf)
    for a in ("w:asciiTheme", "w:hAnsiTheme", "w:eastAsiaTheme", "w:cstheme"):
        if rf.get(qn(a)) is not None:
            del rf.attrib[qn(a)]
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
    for tok in re.split(r"(\*\*[^*]+\*\*|\^[^\^]+\^|~[^~]+~|\*[^*]+\*)", text):
        if not tok:
            continue
        if tok.startswith("**") and tok.endswith("**") and len(tok) > 4:
            r = p.add_run(tok[2:-2]); _rfonts(r._element.get_or_add_rPr()); r.bold = True
        elif tok.startswith("^") and tok.endswith("^") and len(tok) > 2:
            r = p.add_run(tok[1:-1]); _rfonts(r._element.get_or_add_rPr()); r.font.superscript = True
        elif tok.startswith("~") and tok.endswith("~") and len(tok) > 2:
            r = p.add_run(tok[1:-1]); _rfonts(r._element.get_or_add_rPr()); r.font.subscript = True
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


def para(doc, text, indent=0.8, after=2):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    if indent:
        p.paragraph_format.first_line_indent = Cm(indent)
    p.paragraph_format.space_after = Pt(after)
    p.paragraph_format.line_spacing = 1.07
    rich(p, text)


def heading(doc, text):
    p = doc.add_paragraph(style="Heading 1")
    rich(p, text)


def bullet(doc, text):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p.paragraph_format.left_indent = Cm(0.75)
    p.paragraph_format.first_line_indent = Cm(-0.4)
    p.paragraph_format.space_after = Pt(1.5)
    p.paragraph_format.line_spacing = 1.05
    rich(p, "— " + text, size=10.5)


def numbered(doc, idx, text):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p.paragraph_format.left_indent = Cm(0.75)
    p.paragraph_format.first_line_indent = Cm(-0.45)
    p.paragraph_format.space_after = Pt(1.5)
    p.paragraph_format.line_spacing = 1.05
    rich(p, f"{idx}. " + text, size=10.5)


def formula(doc, text):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(2)
    p.paragraph_format.space_after = Pt(3)
    rich(p, text, size=11.5, italic=True)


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


def set_cell_shading(cell, fill):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd"); shd.set(qn("w:val"), "clear"); shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), fill); tcPr.append(shd)


def add_table(doc, caption, headers, rows):
    cp = doc.add_paragraph()
    cp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    cp.paragraph_format.space_before = Pt(4)
    cp.paragraph_format.space_after = Pt(2)
    cp.paragraph_format.keep_with_next = True
    rich(cp, caption, size=9.5, bold=True)

    t = doc.add_table(rows=1 + len(rows), cols=len(headers))
    t.style = "Table Grid"
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    widths = [5.4, 1.8, 1.6, 1.8, 2.2, 1.7]
    for i, h in enumerate(headers):
        c = t.cell(0, i); c.text = ""
        p = c.paragraphs[0]; p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_after = Pt(0)
        rich(p, h, size=9, bold=True)
        set_cell_shading(c, "E8F0EA")
    for r_i, row in enumerate(rows, 1):
        for c_i, val in enumerate(row):
            c = t.cell(r_i, c_i); c.text = ""
            p = c.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER if c_i else WD_ALIGN_PARAGRAPH.LEFT
            p.paragraph_format.space_after = Pt(0)
            p.paragraph_format.line_spacing = 1.0
            rich(p, val, size=9)
    for r in t.rows:
        for i, c in enumerate(r.cells):
            c.width = Cm(widths[i])
    # повтор шапки при переносе
    trPr = t.rows[0]._tr.get_or_add_trPr()
    th = OxmlElement("w:tblHeader"); th.set(qn("w:val"), "true"); trPr.append(th)


def build_docx():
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
    h1.paragraph_format.space_before = Pt(4)
    h1.paragraph_format.space_after = Pt(2)
    h1.paragraph_format.line_spacing = 1.05
    h1.paragraph_format.keep_with_next = True

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_after = Pt(4)
    rich(p, "Квартирные электрические щиты", size=14, bold=True)

    para(doc, INTRO)

    for b in BLOCKS:
        kind = b[0]
        if kind == "h2":
            heading(doc, b[1])
        elif kind == "p":
            para(doc, b[1])
        elif kind == "ul":
            for x in b[1]:
                bullet(doc, x)
        elif kind == "ol":
            for i, x in enumerate(b[1], 1):
                numbered(doc, i, x)
        elif kind == "formula":
            formula(doc, b[1])
        elif kind == "figure":
            figure(doc, b[1], b[2], b[3])
        elif kind == "table":
            add_table(doc, b[1], b[2], b[3])

    os.makedirs(DOCS, exist_ok=True)
    doc.save(OUT_DOCX)
    print("saved docx:", OUT_DOCX)


# --------------------------------------------------------------------------
# HTML
# --------------------------------------------------------------------------
def to_html(text):
    text = text.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")
    text = re.sub(r"\*\*(.+?)\*\*", r"<strong>\1</strong>", text)
    text = re.sub(r"\*(.+?)\*", r"<em>\1</em>", text)
    text = re.sub(r"\^(.+?)\^", r"<sup>\1</sup>", text)
    text = re.sub(r"~(.+?)~", r"<sub>\1</sub>", text)
    return text


def build_html():
    out = []
    out.append("  <p>" + to_html(INTRO) + "</p>")
    in_sec = False
    for b in BLOCKS:
        kind = b[0]
        if kind == "h2":
            if in_sec:
                out.append("</section>")
            out.append("<section>")
            out.append("  <h2>" + to_html(b[1]) + "</h2>")
            in_sec = True
        elif kind == "p":
            out.append("  <p>" + to_html(b[1]) + "</p>")
        elif kind == "ul":
            out.append("  <ul>")
            for x in b[1]:
                out.append("    <li>" + to_html(x) + "</li>")
            out.append("  </ul>")
        elif kind == "ol":
            out.append("  <ol>")
            for x in b[1]:
                out.append("    <li>" + to_html(x) + "</li>")
            out.append("  </ol>")
        elif kind == "formula":
            out.append('  <p class="formula">' + to_html(b[1]) + "</p>")
        elif kind == "figure":
            src = "content/groups/1me-25/mdk-05-02/7-kvartirnye-elektricheskie-shchity/images/" + b[1]
            alt = to_html(b[3]).replace('"', "&quot;")
            out.append("  <figure>")
            out.append(f'    <img src="{src}" alt="{alt}" loading="lazy" />')
            out.append("    <figcaption>" + to_html(b[3]) + "</figcaption>")
            out.append("  </figure>")
        elif kind == "table":
            out.append("  <table>")
            out.append("    <caption>" + to_html(b[1]) + "</caption>")
            out.append("    <thead>")
            out.append("      <tr>" + "".join("<th>" + to_html(h) + "</th>" for h in b[2]) + "</tr>")
            out.append("    </thead>")
            out.append("    <tbody>")
            for row in b[3]:
                out.append("      <tr>" + "".join("<td>" + to_html(v) + "</td>" for v in row) + "</tr>")
            out.append("    </tbody>")
            out.append("  </table>")
    if in_sec:
        out.append("</section>")
    out.append("")
    out.append('<p><a href="content/groups/1me-25/mdk-05-02/7-kvartirnye-elektricheskie-shchity/docs/Лекция — Квартирные электрические щиты.docx">Скачать лекцию в Word (.docx)</a></p>')
    os.makedirs(BASE, exist_ok=True)
    open(OUT_HTML, "w", encoding="utf-8").write("\n".join(out) + "\n")
    print("saved html:", OUT_HTML)


if __name__ == "__main__":
    prepare_photos()
    make_scheme()
    build_docx()
    build_html()
