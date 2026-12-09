"""Сборка короткого отчета (лабораторная, реферат без титула) в .docx по ГОСТ 7.32-2017.

Использование:
    uv run --python 3.12 --with python-docx build_lab_report.py --number 2 \
        --topic "Тема работы" --content content/lr02.txt --out "Отчет.docx" \
        [--author "Иванов И. И." --group "Группа"]

Формат файла содержания: строки, начинающиеся с "# ", задают заголовок раздела,
пустая строка разделяет абзацы. Шапка (номер работы, тема, автор, группа)
строится из аргументов и ставится по центру перед текстом.
"""

import argparse
import sys
from pathlib import Path

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt


def set_run(run, size=14, bold=False):
    run.font.name = "Times New Roman"
    run.font.size = Pt(size)
    run.bold = bold
    run._element.rPr.rFonts.set(qn("w:eastAsia"), "Times New Roman")


def add_page_number(paragraph):
    run = paragraph.add_run()
    field_begin = OxmlElement("w:fldChar")
    field_begin.set(qn("w:fldCharType"), "begin")
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = "PAGE"
    field_end = OxmlElement("w:fldChar")
    field_end.set(qn("w:fldCharType"), "end")
    run._r.append(field_begin)
    run._r.append(instr)
    run._r.append(field_end)
    set_run(run)


def build(number, topic, content_path, out_path, author, group):
    doc = Document()

    section = doc.sections[0]
    section.page_width = Cm(21)
    section.page_height = Cm(29.7)
    section.left_margin = Cm(3)
    section.right_margin = Cm(1.5)
    section.top_margin = Cm(2)
    section.bottom_margin = Cm(2)

    normal = doc.styles["Normal"]
    normal.font.name = "Times New Roman"
    normal.font.size = Pt(14)
    normal.element.rPr.rFonts.set(qn("w:eastAsia"), "Times New Roman")
    fmt = normal.paragraph_format
    fmt.line_spacing_rule = WD_LINE_SPACING.ONE_POINT_FIVE
    fmt.space_before = Pt(0)
    fmt.space_after = Pt(0)
    fmt.first_line_indent = Cm(1.25)
    fmt.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY

    # Номер страницы в правом верхнем углу, на первой странице не ставится.
    section.different_first_page_header_footer = True
    header_par = section.header.paragraphs[0]
    header_par.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    add_page_number(header_par)

    # Блок заголовка: по центру, без отступа первой строки.
    header_lines = [
        ("Лабораторная работа № {}".format(number), True),
        (topic, True),
    ]
    if author or group:
        if author and group:
            header_lines.append(("{}, группа {}".format(author, group), False))
        else:
            header_lines.append((author or "группа {}".format(group), False))
    for text, bold in header_lines:
        par = doc.add_paragraph()
        par.paragraph_format.first_line_indent = Cm(0)
        par.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
        par.paragraph_format.space_after = Pt(0)
        set_run(par.add_run(text), bold=bold)

    doc.add_paragraph()

    for raw in Path(content_path).read_text(encoding="utf-8").split("\n"):
        line = raw.strip()
        if not line:
            continue
        if line.startswith("# "):
            par = doc.add_paragraph()
            par.paragraph_format.first_line_indent = Cm(0)
            par.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
            par.paragraph_format.space_before = Pt(12)
            par.paragraph_format.space_after = Pt(6)
            set_run(par.add_run(line[2:].strip()), bold=True)
        else:
            par = doc.add_paragraph()
            set_run(par.add_run(line))

    Path(out_path).parent.mkdir(parents=True, exist_ok=True)
    doc.save(out_path)
    words = len(Path(content_path).read_text(encoding="utf-8").split())
    print("saved: {} ({} words)".format(out_path, words))


if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    parser.add_argument("--number", required=True)
    parser.add_argument("--topic", required=True)
    parser.add_argument("--content", required=True)
    parser.add_argument("--out", required=True)
    parser.add_argument("--author", default="")
    parser.add_argument("--group", default="")
    args = parser.parse_args()
    if not Path(args.content).exists():
        sys.exit("no content file: " + args.content)
    build(args.number, args.topic, args.content, args.out, args.author, args.group)
