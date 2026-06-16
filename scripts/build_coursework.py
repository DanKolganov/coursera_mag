"""
Сборка курсовой работы в .docx из markdown-глав (docs/coursework/*.md).

Использование:
    python scripts/build_coursework.py

Создаёт: docs/coursework/курсовая_работа.docx

Форматирование (русский академический стандарт):
  - Times New Roman 14pt, полуторный интервал
  - Поля: левое 30 мм, правое 15 мм, верх/низ 20 мм
  - Красная строка 1.25 см, А4
  - Титульный лист по образцу НИУ ВШЭ
"""
from __future__ import annotations

import re
from pathlib import Path

from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
from docx.shared import Cm, Mm, Pt, RGBColor

ROOT = Path(__file__).resolve().parent.parent
SRC = ROOT / "docs" / "coursework"
OUT = SRC / "курсовая_работа.docx"

CHAPTER_FILES = [
    "01_введение.md",
    "02_обзор_литературы.md",
    "03_метод.md",
    "04_эксперименты.md",
    "05_заключение.md",
    "06_список_литературы.md",
]

# Данные титульного листа (поменять при необходимости)
TITLE_RU = "«Аудио-визуальное распознавание речи в реальном времени»"
TITLE_EN = "«Real-Time Audio-Visual Speech Recognition»"
STUDENT = "Колганов Даниил"
SUPERVISOR = "Досов Санжар Музаффарович"
CITY_YEAR = "Нижний Новгород, 2026"


# =============================================================================
# Документ и стили
# =============================================================================

def _set_tnr(style_or_run, size: int, bold: bool = False) -> None:
    f = style_or_run.font
    f.name = "Times New Roman"
    f.size = Pt(size)
    f.bold = bold
    f.color.rgb = RGBColor(0, 0, 0)


def setup_document() -> Document:
    doc = Document()
    s = doc.sections[0]
    s.page_height, s.page_width = Mm(297), Mm(210)
    s.top_margin = s.bottom_margin = Mm(20)
    s.left_margin, s.right_margin = Mm(30), Mm(15)

    normal = doc.styles["Normal"]
    _set_tnr(normal, 14)
    rpr = normal.element.get_or_add_rPr()
    rfonts = rpr.find(qn("w:rFonts"))
    if rfonts is None:
        rfonts = OxmlElement("w:rFonts")
        rpr.append(rfonts)
    for attr in ("w:ascii", "w:hAnsi", "w:cs"):
        rfonts.set(qn(attr), "Times New Roman")
    pf = normal.paragraph_format
    pf.first_line_indent = Cm(1.25)
    pf.line_spacing = 1.5
    pf.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    pf.space_after = Pt(0)

    for lvl, size in ((1, 16), (2, 14)):
        st = doc.styles[f"Heading {lvl}"]
        _set_tnr(st, size, bold=True)
        st.paragraph_format.first_line_indent = Cm(0)
        st.paragraph_format.space_before = Pt(12)
        st.paragraph_format.space_after = Pt(12)
        st.paragraph_format.line_spacing = 1.5
    return doc


# =============================================================================
# Примитивы
# =============================================================================

def add_para(doc, text="", *, bold=False, italic=False, indent=True,
             center=False, size=None) -> None:
    p = doc.add_paragraph()
    if not indent:
        p.paragraph_format.first_line_indent = Cm(0)
    if center:
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run(text)
    run.bold, run.italic = bold, italic
    if size:
        run.font.size = Pt(size)


def add_rich_para(doc, text: str, *, indent=True, center=False) -> None:
    """Абзац с поддержкой **bold**, *italic*, `code` внутри строки."""
    p = doc.add_paragraph()
    if not indent:
        p.paragraph_format.first_line_indent = Cm(0)
    if center:
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    for token in re.split(r"(\*\*.+?\*\*|\*.+?\*|`.+?`)", text):
        if not token:
            continue
        if token.startswith("**") and token.endswith("**"):
            p.add_run(token[2:-2]).bold = True
        elif token.startswith("*") and token.endswith("*"):
            p.add_run(token[1:-1]).italic = True
        elif token.startswith("`") and token.endswith("`"):
            r = p.add_run(token[1:-1])
            r.font.name = "Courier New"
            r.font.size = Pt(12)
        else:
            p.add_run(token)


def add_heading(doc, text, level, *, page_break=False) -> None:
    p = doc.add_paragraph(text, style=f"Heading {level}")
    if page_break:
        p.paragraph_format.page_break_before = True


def add_page_break(doc) -> None:
    doc.add_paragraph().add_run().add_break(WD_BREAK.PAGE)


def add_code_block(doc, lines: list[str]) -> None:
    for line in lines:
        p = doc.add_paragraph()
        p.paragraph_format.first_line_indent = Cm(0)
        p.paragraph_format.line_spacing = 1.0
        r = p.add_run(line)
        r.font.name = "Courier New"
        r.font.size = Pt(8)


def add_table(doc, headers: list[str], rows: list[list[str]]) -> None:
    table = doc.add_table(rows=1 + len(rows), cols=len(headers))
    table.style = "Table Grid"
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    for i, h in enumerate(headers):
        cell = table.rows[0].cells[i]
        cell.text = ""
        p = cell.paragraphs[0]
        p.paragraph_format.first_line_indent = Cm(0)
        p.paragraph_format.line_spacing = 1.0
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r = p.add_run(h)
        r.bold = True
        r.font.size = Pt(12)
    for ri, row in enumerate(rows, 1):
        for ci, val in enumerate(row):
            cell = table.rows[ri].cells[ci]
            cell.text = ""
            p = cell.paragraphs[0]
            p.paragraph_format.first_line_indent = Cm(0)
            p.paragraph_format.line_spacing = 1.0
            r = p.add_run(val)
            r.font.size = Pt(12)
    doc.add_paragraph().paragraph_format.line_spacing = 1.0


# =============================================================================
# Титульный лист (по образцу НИУ ВШЭ)
# =============================================================================

def build_title_page(doc) -> None:
    add_para(doc, "Федеральное государственное автономное образовательное "
                  "учреждение высшего образования",
             bold=True, indent=False, center=True)
    add_para(doc, "«Национальный исследовательский университет",
             bold=True, indent=False, center=True)
    add_para(doc, "«Высшая школа экономики»", bold=True, indent=False, center=True)
    add_para(doc, indent=False)
    add_para(doc, "Факультет компьютерных наук", bold=True, indent=False, center=True)
    add_para(doc, "Магистерская программа «Интеллектуальный анализ данных»",
             bold=True, indent=False, center=True)
    for _ in range(3):
        add_para(doc, indent=False)
    add_para(doc, "КУРСОВАЯ РАБОТА", bold=True, indent=False, center=True)
    add_para(doc, indent=False)
    add_para(doc, f"На тему (рус.) {TITLE_RU}", indent=False, center=True)
    add_para(doc, f"На тему (англ.) {TITLE_EN}", indent=False, center=True)
    for _ in range(3):
        add_para(doc, indent=False)
    add_para(doc, "Студент", indent=False)
    add_para(doc, STUDENT, indent=False)
    add_para(doc, "___________________________", indent=False)
    add_para(doc, "(Ф.И.О., подпись)", indent=False, size=10)
    add_para(doc, indent=False)
    add_para(doc, "Руководитель КР", indent=False)
    add_para(doc, SUPERVISOR, indent=False)
    add_para(doc, "___________________________", indent=False)
    add_para(doc, "(должность, звание, Ф.И.О, подпись)", indent=False, size=10)
    add_para(doc, indent=False)
    add_para(doc, CITY_YEAR, indent=False, center=True)
    add_page_break(doc)


# =============================================================================
# Оглавление (текстовое)
# =============================================================================

def build_toc(doc, toc_entries: list[tuple[int, str]]) -> None:
    add_heading(doc, "Оглавление", 1)
    for level, title in toc_entries:
        add_para(doc, ("    " * (level - 1)) + title, indent=False)
    add_page_break(doc)


# =============================================================================
# Markdown → docx
# =============================================================================

def collect_toc(files: list[Path]) -> list[tuple[int, str]]:
    entries = []
    for f in files:
        for line in f.read_text(encoding="utf-8").splitlines():
            if line.startswith("# "):
                entries.append((1, line[2:].strip()))
            elif line.startswith("## "):
                entries.append((2, line[3:].strip()))
    return entries


def render_markdown(doc, md_text: str) -> None:
    lines = md_text.splitlines()
    i, first_h1 = 0, True
    while i < len(lines):
        line = lines[i]

        # Картинка: ![подпись](путь) — путь относительно папки coursework
        m_img = re.match(r"!\[(.*?)\]\((.+?)\)", line.strip())
        if m_img:
            cap, rel = m_img.group(1), m_img.group(2)
            img_path = SRC / rel
            try:
                doc.add_picture(str(img_path), width=Cm(15))
                doc.paragraphs[-1].alignment = WD_ALIGN_PARAGRAPH.CENTER
            except Exception as e:
                add_para(doc, f"[не удалось вставить рисунок {rel}: {e}]", italic=True)
            if cap:
                add_rich_para(doc, cap, indent=False, center=True)
            i += 1
            continue

        if line.startswith("```"):
            block = []
            i += 1
            while i < len(lines) and not lines[i].startswith("```"):
                block.append(lines[i])
                i += 1
            add_code_block(doc, block)
            i += 1
            continue

        if line.startswith("|"):
            tbl = []
            while i < len(lines) and lines[i].startswith("|"):
                cells = [c.strip() for c in lines[i].strip().strip("|").split("|")]
                if not all(re.fullmatch(r":?-+:?", c) for c in cells):
                    tbl.append(cells)
                i += 1
            if tbl:
                add_table(doc, tbl[0], tbl[1:])
            continue

        if line.startswith("# "):
            add_heading(doc, line[2:].strip(), 1, page_break=not first_h1)
            first_h1 = False
            i += 1
            continue
        if line.startswith("## "):
            add_heading(doc, line[3:].strip(), 2)
            i += 1
            continue

        if re.match(r"^\d+\. ", line):           # источник в списке литературы
            p = doc.add_paragraph()
            p.paragraph_format.first_line_indent = Cm(0)
            p.paragraph_format.left_indent = Cm(0.75)
            p.add_run(line)
            i += 1
            continue

        if line.strip().startswith("**Рис"):     # подпись к рисунку
            add_rich_para(doc, line.strip(), indent=False, center=True)
            i += 1
            continue

        if line.strip():                          # обычный абзац (склейка строк)
            buf = [line.strip()]
            while i + 1 < len(lines) and lines[i + 1].strip() and \
                    not re.match(r"^(#|\||```|\d+\. )", lines[i + 1]) and \
                    not lines[i + 1].strip().startswith("**Рис"):
                i += 1
                buf.append(lines[i].strip())
            add_rich_para(doc, " ".join(buf))
        i += 1


def main() -> None:
    files = [SRC / f for f in CHAPTER_FILES]
    doc = setup_document()
    build_title_page(doc)
    build_toc(doc, collect_toc(files))
    for f in files:
        render_markdown(doc, f.read_text(encoding="utf-8"))
    doc.save(OUT)
    print(f"OK: {OUT}")


if __name__ == "__main__":
    main()
