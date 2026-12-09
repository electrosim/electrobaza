# -*- coding: utf-8 -*-
"""Публикация семестровой работы по электротехнике (1А-25 / 3А-26, ОП.03)."""

import os
import re
import shutil

import docx

TOPIC = r"D:\Electrobaza\content\groups\1a-25-3a-26-11\op-03\5-semestrovaya-rabota"
SRC = r"C:\Users\user\Desktop\Семестровая_работа_Электротехника.docx"
DOCX = os.path.join(TOPIC, "docs", "Семестровая работа — Электротехника и электроника.docx")
HTML = os.path.join(TOPIC, "Семестровая работа.html")
REL = "content/groups/1a-25-3a-26-11/op-03/5-semestrovaya-rabota"


def esc(t):
    return t.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")


def build():
    os.makedirs(os.path.dirname(DOCX), exist_ok=True)
    if not os.path.exists(DOCX):
        shutil.copyfile(SRC, DOCX)

    d = docx.Document(DOCX)

    variants = []
    for table in d.tables:
        for cell in table.rows[0].cells:
            lines = [p.text.strip() for p in cell.paragraphs if p.text.strip()]
            if not lines:
                continue
            title = lines[0]
            questions = []
            for line in lines[1:]:
                line = re.sub(r"^\d+\.\s*", "", line).strip()
                if line:
                    questions.append(line)
            variants.append((title, questions))

    lines = []
    for title, questions in variants:
        lines.append("<section>")
        lines.append(f"  <h2>{esc(title)}</h2>")
        lines.append("  <ol>")
        for q in questions:
            lines.append(f"    <li>{esc(q)}</li>")
        lines.append("  </ol>")
        lines.append("</section>")

    link = (f'<p><a href="{REL}/docs/Семестровая работа — Электротехника и электроника.docx">'
            "Скачать работу в Word (.docx)</a></p>")
    with open(HTML, "w", encoding="utf-8", newline="\n") as fh:
        fh.write("\n".join(lines) + "\n\n" + link + "\n")
    print("saved:", HTML, "variants:", len(variants))
    for title, qs in variants:
        print(" ", title, len(qs))


if __name__ == "__main__":
    build()
