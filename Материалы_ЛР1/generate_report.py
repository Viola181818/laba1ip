from __future__ import annotations

import re
from pathlib import Path
from typing import Sequence
from zipfile import ZIP_DEFLATED, ZipFile

from lxml import etree
from PIL import Image, ImageFont
from docx import Document
from docx.document import Document as _Document
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT, WD_TAB_LEADER
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt
from docx.table import Table, _Cell
from docx.text.paragraph import Paragraph

ROOT = Path(__file__).resolve().parent.parent
MATERIALS = Path(__file__).resolve().parent
TEMPLATE = MATERIALS / "Шаблон" / "Отчет_ЛР7_Вариант_4_Анализ_качества_кода.docx"
OUTPUT = ROOT / "Отчет_ЛР1_Вариант_4_Git.docx"
FIG = MATERIALS / "Иллюстрации"

# Ширина текстовой области: 21.0 - 3.0 - 1.5 = 16.5 см (как в отчёте ЛР №7).
TEXT_WIDTH_CM = 16.5
CODE_WIDTH_CM = 16.0
PAGE_BODY_HEIGHT_PT = (29.7 - 2.0 - 2.0) * 28.3465  # 728.5 pt


# ---------------------------------------------------------------------------
# Низкоуровневое форматирование (совпадает со стилем отчёта ЛР №7)
# ---------------------------------------------------------------------------

def set_run_font(run, name="Times New Roman", size=14, bold=None, italic=None):
    run.font.name = name
    run.font.size = Pt(size)
    if bold is not None:
        run.bold = bold
    if italic is not None:
        run.italic = italic
    rpr = run._element.get_or_add_rPr()
    rfonts = rpr.rFonts
    if rfonts is None:
        rfonts = OxmlElement("w:rFonts")
        rpr.insert(0, rfonts)
    for key in ("ascii", "hAnsi", "eastAsia", "cs"):
        rfonts.set(qn(f"w:{key}"), name)


def replace_paragraph(paragraph, text, *, size=14, bold=None, italic=None, align=None):
    paragraph.clear()
    run = paragraph.add_run(text)
    set_run_font(run, size=size, bold=bold, italic=italic)
    if align is not None:
        paragraph.alignment = align
    return paragraph


def set_cell_shading(cell, fill):
    tc_pr = cell._tc.get_or_add_tcPr()
    shd = tc_pr.find(qn("w:shd"))
    if shd is None:
        shd = OxmlElement("w:shd")
        tc_pr.append(shd)
    shd.set(qn("w:fill"), fill)


def set_table_borders(table, color="7F8C93", size="6"):
    tbl_pr = table._tbl.tblPr
    borders = tbl_pr.find(qn("w:tblBorders"))
    if borders is None:
        borders = OxmlElement("w:tblBorders")
        tbl_pr.append(borders)
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        tag = f"w:{edge}"
        el = borders.find(qn(tag))
        if el is None:
            el = OxmlElement(tag)
            borders.append(el)
        el.set(qn("w:val"), "single")
        el.set(qn("w:sz"), size)
        el.set(qn("w:space"), "0")
        el.set(qn("w:color"), color)


def set_repeat_table_header(row):
    tr_pr = row._tr.get_or_add_trPr()
    tbl_header = OxmlElement("w:tblHeader")
    tbl_header.set(qn("w:val"), "true")
    tr_pr.append(tbl_header)


def set_cell_text(cell, text, *, bold=False, size=12, align=WD_ALIGN_PARAGRAPH.LEFT, mono=False):
    cell.text = ""
    p = cell.paragraphs[0]
    p.alignment = align
    pf = p.paragraph_format
    pf.first_line_indent = Cm(0)
    pf.left_indent = Cm(0)
    pf.space_before = Pt(1)
    pf.space_after = Pt(1)
    pf.line_spacing = Pt(18)
    r = p.add_run(str(text))
    set_run_font(r, name="Consolas" if mono else "Times New Roman", size=size, bold=bold)
    cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
    return p


def add_table(doc, headers: Sequence[str], rows: Sequence[Sequence[str]],
              widths_cm: Sequence[float] | None = None, *, font_size=12, mono_cols: set[int] | None = None):
    mono_cols = mono_cols or set()
    table = doc.add_table(rows=1, cols=len(headers))
    table.style = "Table Grid"
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    set_table_borders(table)
    hdr = table.rows[0]
    set_repeat_table_header(hdr)
    for j, text in enumerate(headers):
        set_cell_text(hdr.cells[j], text, bold=True, size=font_size, align=WD_ALIGN_PARAGRAPH.CENTER)
        set_cell_shading(hdr.cells[j], "DDE7EC")
    for row in rows:
        cells = table.add_row().cells
        for j, value in enumerate(row):
            align = WD_ALIGN_PARAGRAPH.CENTER if j in mono_cols and len(str(value)) <= 12 else WD_ALIGN_PARAGRAPH.LEFT
            set_cell_text(cells[j], value, size=font_size, align=align, mono=j in mono_cols)
    if widths_cm:
        for row in table.rows:
            for j, width in enumerate(widths_cm):
                row.cells[j].width = Cm(width)
    for row in table.rows:
        tr_pr = row._tr.get_or_add_trPr()
        tr_pr.append(OxmlElement("w:cantSplit"))
    # После таблицы добавим небольшой интервал перед следующим абзацем.
    spacer = doc.add_paragraph(style="Normal")
    spf = spacer.paragraph_format
    spf.space_before = Pt(0)
    spf.space_after = Pt(0)
    spf.line_spacing = Pt(4)
    r = spacer.add_run("")
    set_run_font(r, size=4)
    return table


def add_body(doc, text, *, bold_prefix: str | None = None, first_line=True,
             align=WD_ALIGN_PARAGRAPH.JUSTIFY, size=14):
    p = doc.add_paragraph(style="Normal")
    p.alignment = align
    pf = p.paragraph_format
    pf.first_line_indent = Cm(1.25) if first_line else Cm(0)
    pf.left_indent = Cm(0)
    pf.right_indent = Cm(0)
    pf.space_before = Pt(0)
    pf.space_after = Pt(0)
    pf.line_spacing = 1.15
    pf.widow_control = True
    if bold_prefix and text.startswith(bold_prefix):
        r1 = p.add_run(bold_prefix)
        set_run_font(r1, size=size, bold=True)
        r2 = p.add_run(text[len(bold_prefix):])
        set_run_font(r2, size=size)
    else:
        r = p.add_run(text)
        set_run_font(r, size=size)
    return p


def add_heading1(doc, text):
    p = doc.add_paragraph(style="Heading 1")
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pf = p.paragraph_format
    pf.first_line_indent = Cm(0)
    pf.left_indent = Cm(0)
    pf.space_before = Pt(0)
    pf.space_after = Pt(12)
    pf.line_spacing = 1.15
    pf.keep_with_next = True
    pf.keep_together = True
    r = p.add_run(text)
    set_run_font(r, size=14, bold=True)
    return p


def add_heading2(doc, text):
    p = doc.add_paragraph(style="Heading 2")
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    pf = p.paragraph_format
    pf.first_line_indent = Cm(1.25)
    pf.left_indent = Cm(0)
    pf.space_before = Pt(9)
    pf.space_after = Pt(6)
    pf.line_spacing = 1.15
    pf.keep_with_next = True
    pf.keep_together = True
    r = p.add_run(text)
    set_run_font(r, size=14, bold=True)
    return p


def add_label(doc, text, *, align=WD_ALIGN_PARAGRAPH.LEFT, size=12, bold=False, keep_next=True):
    p = doc.add_paragraph(style="Normal")
    p.alignment = align
    pf = p.paragraph_format
    pf.first_line_indent = Cm(0)
    pf.left_indent = Cm(0)
    pf.space_before = Pt(6)
    pf.space_after = Pt(4)
    pf.line_spacing = 1.0
    pf.keep_with_next = keep_next
    r = p.add_run(text)
    set_run_font(r, size=size, bold=bold)
    return p


def add_figure(doc, path: Path, caption: str, width_cm=15.8):
    p = doc.add_paragraph(style="Normal")
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pf = p.paragraph_format
    pf.first_line_indent = Cm(0)
    pf.space_before = Pt(6)
    pf.space_after = Pt(2)
    pf.line_spacing = 1.0
    pf.keep_with_next = True
    p.add_run().add_picture(str(path), width=Cm(width_cm))
    cap = doc.add_paragraph(style="Normal")
    cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
    cpf = cap.paragraph_format
    cpf.first_line_indent = Cm(0)
    cpf.space_before = Pt(0)
    cpf.space_after = Pt(8)
    cpf.line_spacing = 1.0
    cpf.keep_together = True
    cr = cap.add_run(caption)
    set_run_font(cr, size=12)
    return p, cap


def add_code_block(doc, title, code, *, font_size=8):
    add_label(doc, title, align=WD_ALIGN_PARAGRAPH.LEFT, size=12, keep_next=True)
    table = doc.add_table(rows=1, cols=1)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    table.columns[0].width = Cm(CODE_WIDTH_CM)
    cell = table.cell(0, 0)
    cell.width = Cm(CODE_WIDTH_CM)
    set_cell_shading(cell, "F4F5F7")
    cell.text = ""
    p = cell.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    pf = p.paragraph_format
    pf.first_line_indent = Cm(0)
    pf.left_indent = Cm(0.15)
    pf.right_indent = Cm(0.1)
    pf.space_before = Pt(2)
    pf.space_after = Pt(2)
    pf.line_spacing = 1.0
    lines = code.rstrip().splitlines()
    for i, line in enumerate(lines):
        r = p.add_run(line if line else " ")
        set_run_font(r, name="Consolas", size=font_size)
        if i < len(lines) - 1:
            r.add_break()
    set_table_borders(table, color="C4C4C4", size="4")
    tr_pr = table.rows[0]._tr.get_or_add_trPr()
    tr_pr.append(OxmlElement("w:cantSplit"))
    spacer = doc.add_paragraph(style="Normal")
    spf = spacer.paragraph_format
    spf.space_before = Pt(0)
    spf.space_after = Pt(0)
    spf.line_spacing = Pt(6)
    r = spacer.add_run("")
    set_run_font(r, size=6)
    return table


def add_page_break(doc):
    p = doc.add_paragraph(style="Normal")
    pf = p.paragraph_format
    pf.space_before = Pt(0)
    pf.space_after = Pt(0)
    pf.first_line_indent = Cm(0)
    pf.line_spacing = 1.0
    p.add_run().add_break(__import__("docx").enum.text.WD_BREAK.PAGE)
    return p


def configure_document(doc):
    section = doc.sections[0]
    section.page_width = Cm(21.0)
    section.page_height = Cm(29.7)
    section.top_margin = Cm(2.0)
    section.bottom_margin = Cm(2.0)
    section.left_margin = Cm(3.0)
    section.right_margin = Cm(1.5)
    section.header_distance = Cm(1.27)
    section.footer_distance = Cm(1.27)
    section.different_first_page_header_footer = True
    normal = doc.styles["Normal"]
    normal.font.name = "Times New Roman"
    normal.font.size = Pt(14)
    normal._element.rPr.rFonts.set(qn("w:eastAsia"), "Times New Roman")
    normal.paragraph_format.space_before = Pt(0)
    normal.paragraph_format.space_after = Pt(0)
    normal.paragraph_format.line_spacing = 1.15
    doc.core_properties.title = "Отчёт по лабораторной работе №1, вариант 4"
    doc.core_properties.subject = "Основы работы с системой контроля версий Git"
    doc.core_properties.author = ""
    doc.core_properties.keywords = "лабораторная работа, Git, Variant4Repo, git init, git commit, git log"


def prune_unused_images(docx_path: Path):
    doc_rel_ns = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    with ZipFile(docx_path, "r") as source:
        files = {name: source.read(name) for name in source.namelist()}
    document = etree.fromstring(files["word/document.xml"])
    used_ids = set(document.xpath(
        ".//a:blip/@r:embed",
        namespaces={"a": "http://schemas.openxmlformats.org/drawingml/2006/main", "r": doc_rel_ns},
    ))
    rels = etree.fromstring(files["word/_rels/document.xml.rels"])
    removed_targets = set()
    for rel in list(rels):
        if rel.get("Type", "").endswith("/image") and rel.get("Id") not in used_ids:
            removed_targets.add("word/" + rel.get("Target", "").lstrip("/"))
            rels.remove(rel)
    files["word/_rels/document.xml.rels"] = etree.tostring(
        rels, xml_declaration=True, encoding="UTF-8", standalone=True
    )
    tmp = docx_path.with_suffix(".tmp.docx")
    with ZipFile(tmp, "w", compression=ZIP_DEFLATED) as target:
        for name, data in files.items():
            if name not in removed_targets:
                target.writestr(name, data)
    tmp.replace(docx_path)


# ---------------------------------------------------------------------------
# Содержание отчёта
# ---------------------------------------------------------------------------

TOC_TITLES = [
    ("ВВЕДЕНИЕ", False),
    ("ГЛАВА 1 ТЕОРЕТИЧЕСКИЕ СВЕДЕНИЯ", False),
    ("1.1 Назначение и виды систем контроля версий", True),
    ("1.2 Архитектура Git и состояния файлов", True),
    ("1.3 Основные команды Git в командной строке", True),
    ("1.4 Организация истории, ветки и работа с GitHub", True),
    ("ГЛАВА 2 ПРАКТИЧЕСКАЯ ЧАСТЬ", False),
    ("2.1 Подготовка и первоначальная настройка Git", True),
    ("2.2 Создание локального репозитория Variant4Repo", True),
    ("2.3 Последовательная фиксация трёх версий файла notes.txt", True),
    ("2.4 Просмотр истории и анализ незафиксированных изменений", True),
    ("2.5 Подключение удалённого репозитория и проверка настроек", True),
    ("ЗАКЛЮЧЕНИЕ", False),
    ("СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ", False),
    ("ПРИЛОЖЕНИЕ А", False),
]


def build_document(page_map: dict[str, int]) -> _Document:
    doc = Document(TEMPLATE)
    configure_document(doc)

    p = doc.paragraphs
    replace_paragraph(p[11], "по лабораторной работе №1", bold=True, align=WD_ALIGN_PARAGRAPH.CENTER)
    replace_paragraph(
        p[15],
        "на тему: «Основы работы с системой контроля версий Git»",
        align=WD_ALIGN_PARAGRAPH.CENTER,
    )
    replace_paragraph(p[17], "Вариант 4", align=WD_ALIGN_PARAGRAPH.CENTER)

    # Титульный лист: сохраняем пустые поля группы и Ф.И.О. точно как в образце ЛР №7.
    toc_lines = [f"{title}\t{page_map.get(title, 0)}" for title, _ in TOC_TITLES]
    toc_paragraphs = p[36:51]
    for par, (line, (_, is_sub)) in zip(toc_paragraphs, zip(toc_lines, TOC_TITLES)):
        replace_paragraph(par, line, size=14)
        pf = par.paragraph_format
        pf.space_before = Pt(0)
        pf.space_after = Pt(2)
        pf.line_spacing = 1.15
        pf.tab_stops.clear_all()
        pf.tab_stops.add_tab_stop(Cm(16.5), WD_TAB_ALIGNMENT.RIGHT, WD_TAB_LEADER.DOTS)
        pf.first_line_indent = Cm(0.65) if is_sub else Cm(0)

    page_break_paragraph = p[51]
    body = doc._element.body
    found = False
    for child in list(body):
        if child is page_break_paragraph._p:
            found = True
            continue
        if found and child.tag != qn("w:sectPr"):
            body.remove(child)

    # ----------------------------- ВВЕДЕНИЕ -----------------------------
    add_heading1(doc, "ВВЕДЕНИЕ")
    add_body(doc, "Тема: основы работы с системой контроля версий Git.", bold_prefix="Тема:")
    add_body(
        doc,
        "Цель работы: изучить назначение и архитектуру распределённой системы контроля версий Git, "
        "освоить базовый цикл работы в командной строке Windows: первоначальную настройку, создание "
        "локального репозитория, индексацию и фиксацию изменений, просмотр истории коммитов, сравнение "
        "версий файла и подключение удалённого репозитория на платформе GitHub.",
        bold_prefix="Цель работы:",
    )
    add_body(
        doc,
        "Задание варианта 4: создать локальный репозиторий Variant4Repo и файл notes.txt; "
        "последовательно добавить три строки («Строка 1», «Строка 2», «Строка 3»), фиксируя каждое "
        "изменение отдельным коммитом; проверить историю командой git log --oneline; дописать "
        "проверочную строку без коммита и сопоставить рабочий каталог с историей; настроить "
        "удалённое подключение origin.",
        bold_prefix="Задание варианта 4:",
    )
    add_body(
        doc,
        "Работа выполнена в ОС Windows в командной строке cmd.exe в каталоге "
        "C:\\Users\\Виола\\Variant4Repo. Для проверки использованы данные архива Variant4Repo.zip "
        "(объекты, ссылки и журнал HEAD в каталоге .git) и снимок экрана командной строки."
    )
    add_body(doc, "Задачи работы:", bold_prefix="Задачи работы:")
    for item in [
        "1) рассмотреть виды систем контроля версий, модель хранения и состояния файлов в Git;",
        "2) настроить имя пользователя и адрес электронной почты автора коммитов;",
        "3) инициализировать репозиторий Variant4Repo и изучить элементы каталога .git;",
        "4) создать три последовательных коммита для notes.txt и проанализировать ветку master;",
        "5) исследовать незафиксированные изменения (git status, git diff) и проверить настройку origin.",
    ]:
        add_body(doc, item)
    add_body(
        doc,
        "Используемое программное обеспечение: Git for Windows (командная строка cmd.exe), "
        "текстовый файл notes.txt в кодировке CP866, веб-платформа GitHub.",
        bold_prefix="Используемое программное обеспечение:",
    )

    # ----------------------------- ГЛАВА 1 -----------------------------
    add_page_break(doc)
    add_heading1(doc, "ГЛАВА 1 ТЕОРЕТИЧЕСКИЕ СВЕДЕНИЯ")
    add_heading2(doc, "1.1 Назначение и виды систем контроля версий")
    add_body(
        doc,
        "Система контроля версий (Version Control System, VCS) — программное средство для регистрации "
        "изменений в файлах проекта с возможностью возврата к любому ранее сохранённому состоянию. "
        "Такая система фиксирует, кто, когда и какие правки внёс, позволяет сравнивать версии, "
        "восстанавливать случайно удалённые данные и вести параллельную разработку нескольких "
        "функциональных возможностей без потери результатов работы [1]."
    )
    add_body(
        doc,
        "По способу хранения истории различают локальные (RCS), централизованные (CVS, Subversion) и "
        "распределённые (Git, Mercurial) системы. В централизованных системах история хранится на "
        "едином сервере, поэтому операции с ней требуют сети. В распределённых системах полная копия "
        "репозитория находится у каждого участника: коммиты, просмотр журнала и переключение веток "
        "выполняются локально, а обмен с коллективом идёт через удалённый сервер. Git, созданный "
        "Линусом Торвальдсом в 2005 году, стал промышленным стандартом благодаря скорости, контролю "
        "целостности данных и удобному ветвлению [1; 2]."
    )

    add_heading2(doc, "1.2 Архитектура Git и состояния файлов")
    add_body(
        doc,
        "В отличие от систем, хранящих цепочку различий (дельт), Git сохраняет историю как "
        "последовательность снимков (snapshots) проекта. Неизменённые файлы представляются ссылкой "
        "на уже сохранённый объект, а каждый объект адресуется хешем SHA-1 от своего содержимого, "
        "что позволяет обнаружить любое повреждение данных [1; 2]."
    )
    add_body(
        doc,
        "Локальная работа охватывает три области: рабочий каталог (Working Directory) с файлами на "
        "диске, область подготовления (Staging Area, индекс .git/index), где формируется будущий "
        "коммит, и локальный репозиторий (.git) с базой объектов и указателями веток. При совместной "
        "работе добавляется удалённый репозиторий на сервере, например GitHub (рисунок 1.1)."
    )
    add_figure(
        doc,
        FIG / "Рисунок_1_1_Состояния_файлов_Git.png",
        "Рисунок 1.1 – Области хранения Git и жизненный цикл состояний файла",
        width_cm=13.6,
    )

    add_heading2(doc, "1.3 Основные команды Git в командной строке")
    add_body(
        doc,
        "Файл может быть неотслеживаемым (Untracked), подготовленным (Staged), неизменённым "
        "(Unmodified) или изменённым (Modified). Команды приведены в таблице 1.1 [1]."
    )
    add_label(doc, "Таблица 1.1 – Основные команды Git, применяемые в работе")
    add_table(
        doc,
        ["Команда", "Назначение"],
        [
            ["git config --global", "Настройка имени и почты автора"],
            ["git init", "Создание локального репозитория (.git)"],
            ["git status", "Состояние рабочего каталога и индекса"],
            ["git add <файл>", "Добавление изменений в индекс"],
            ["git commit -m \"текст\"", "Фиксация подготовленных изменений"],
            ["git log --oneline", "Краткая история коммитов ветки"],
            ["git diff", "Сравнение рабочего каталога с индексом"],
            ["git branch -M <имя>", "Переименование текущей ветки"],
            ["git remote add / set-url", "Добавление или смена адреса сервера"],
            ["git push -u origin <ветка>", "Отправка коммитов и настройка слежения"],
        ],
        [6.3, 10.2],
        font_size=12,
    )

    add_heading2(doc, "1.4 Организация истории, ветки и работа с GitHub")
    add_body(
        doc,
        "Объект коммита содержит ссылку на дерево файлов проекта, ссылку на родительский коммит "
        "(у первого коммита родителя нет), имя и адрес электронной почты автора, отметку времени и "
        "сообщение. Ветка в Git — лёгкий перемещаемый указатель на один из коммитов: файл "
        ".git/refs/heads/master хранит 40-символьный хеш последнего коммита ветки. Специальный "
        "указатель HEAD в файле .git/HEAD показывает, на какой ветке находится пользователь [1; 2]."
    )
    add_body(
        doc,
        "Помимо текущих ссылок Git ведёт журнал перемещений HEAD (reflog) в файле .git/logs/HEAD. "
        "В нём фиксируются все локальные операции: создание коммитов, переключение и переименование "
        "веток. Журнал позволяет восстановить последовательность действий даже при отсутствии внешних "
        "снимков экрана."
    )
    add_body(
        doc,
        "Для публикации локальной истории на GitHub создаётся пустой удалённый репозиторий (без "
        "автоматически генерируемых README и .gitignore, чтобы избежать расхождения несвязанных историй), "
        "после чего локальный репозиторий связывается с ним командой git remote add origin <URL>, а "
        "команда git push -u origin master отправляет коммиты и устанавливает связь отслеживания "
        "(upstream). Получение изменений выполняется командами git fetch (загрузка без слияния) и "
        "git pull (загрузка со слиянием) [4]."
    )
    add_body(
        doc,
        "При работе в Windows учитываются две особенности. Во-первых, классическая консоль cmd.exe "
        "по умолчанию использует однобайтовую кодировку CP866, поэтому перенаправление echo создаёт "
        "файл именно в этой кодировке. Во-вторых, в Windows приняты окончания строк CRLF, тогда как "
        "в Unix-подобных системах — LF; параметр core.autocrlf управляет автоматическим преобразованием "
        "окончаний строк при записи в репозиторий и извлечении в рабочий каталог [5]."
    )

    # ----------------------------- ГЛАВА 2 -----------------------------
    add_page_break(doc)
    add_heading1(doc, "ГЛАВА 2 ПРАКТИЧЕСКАЯ ЧАСТЬ")
    add_heading2(doc, "2.1 Подготовка и первоначальная настройка Git")
    add_body(
        doc,
        "Перед началом работы с официального сайта [3] устанавливается дистрибутив Git for Windows. "
        "При установке оставляются стандартные компоненты, обеспечивающие доступ к команде git как из "
        "оболочки Git Bash, так и из стандартной командной строки Windows (cmd.exe). Корректность "
        "установки проверяется командой git --version."
    )
    add_body(
        doc,
        "Затем задаются глобальные параметры идентификации автора — user.name и user.email. Они "
        "записываются в глобальный файл конфигурации пользователя и включаются в метаданные каждого "
        "создаваемого коммита. Фактические параметры среды, подтверждённые содержимым архива "
        "Variant4Repo.zip и снимком экрана, сведены в таблицу 2.1."
    )
    add_label(doc, "Таблица 2.1 – Параметры среды выполнения работы")
    add_table(
        doc,
        ["Параметр", "Значение"],
        [
            ["Операционная система и оболочка", "Windows, командная строка cmd.exe"],
            ["Рабочий каталог", "C:\\Users\\Виола\\Variant4Repo"],
            ["Автор коммитов (user.name)", "Виола"],
            ["Электронная почта (user.email)", "koreniha123@gmail.com"],
            ["Основная ветка", "master"],
            ["Отслеживаемый файл", "notes.txt (кодировка CP866)"],
        ],
        [6.3, 10.2],
        font_size=12,
    )
    setup_cmds = "\n".join([
        "git --version",
        'git config --global user.name "Виола"',
        'git config --global user.email "koreniha123@gmail.com"',
        "git config --global core.autocrlf true",
        "git config --global --list",
    ])
    add_code_block(doc, "Листинг 2.1 – Команды первоначальной настройки Git", setup_cmds)
    add_body(
        doc,
        "Соответствие настроек подтверждается заголовками всех трёх коммитов репозитория, в которых "
        "поле автора имеет вид: Author: Виола <koreniha123@gmail.com>."
    )

    add_page_break(doc)
    add_heading2(doc, "2.2 Создание локального репозитория Variant4Repo")
    add_body(
        doc,
        "В домашнем каталоге пользователя создана папка Variant4Repo, после перехода в которую "
        "выполнена команда git init. Команда создаёт скрытый служебный подкаталог .git, в котором "
        "размещаются база объектов, индекс и ссылки. Сам рабочий каталог на этом этапе ещё пуст, "
        "поэтому команда git status сообщает об отсутствии коммитов и файлов для фиксации (листинг 2.2)."
    )
    init_code = "\n".join([
        "C:\\Users\\Виола>mkdir Variant4Repo",
        "C:\\Users\\Виола>cd Variant4Repo",
        "C:\\Users\\Виола\\Variant4Repo>git init",
        "Initialized empty Git repository in C:/Users/Виола/Variant4Repo/.git/",
        "",
        "C:\\Users\\Виола\\Variant4Repo>git status",
        "On branch master",
        "",
        "No commits yet",
        "",
        "nothing to commit (create/copy files and use \"git add\" to track)",
    ])
    add_code_block(doc, "Листинг 2.2 – Создание папки и инициализация репозитория", init_code)
    add_body(
        doc,
        "Исследование каталога .git из архива Variant4Repo.zip после завершения работы показывает "
        "следующее назначение его ключевых элементов:"
    )
    git_dir_code = "\n".join([
        ".git/",
        "  HEAD              -> ref: refs/heads/master (текущая ветка)",
        "  config            -> параметры репозитория и адрес origin",
        "  index             -> область подготовления (staged-снимок)",
        "  COMMIT_EDITMSG    -> \"Добавлена третья строка\"",
        "  FETCH_HEAD        -> пустой (обмен с сервером не выполнен)",
        "  objects/          -> 9 объектов: 3 коммита, 3 дерева, 3 версии файла",
        "  refs/heads/master -> 18249271f92b34b42d71fe63fbc4810a980d70a4",
        "  logs/HEAD         -> журнал операций (reflog): 3 коммита и rename ветки",
    ])
    add_code_block(
        doc,
        "Листинг 2.3 – Состав служебного каталога .git по данным архива Variant4Repo.zip",
        git_dir_code,
    )
    add_body(
        doc,
        "Обратим внимание, что три версии файла notes.txt действительно породили ровно три blob-объекта "
        "(89192ad, 8e97ba1, b1a3ee5) — по одному на каждое состояние с одной, двумя и тремя строками."
    )

    add_page_break(doc)
    add_heading2(doc, "2.3 Последовательная фиксация трёх версий файла notes.txt")
    add_body(
        doc,
        "Для наглядного отслеживания истории каждая новая строка добавлялась в файл notes.txt и "
        "фиксировалась отдельным коммитом. Перенаправление > создаёт файл заново, а >> дописывает "
        "строку в конец существующего файла. После каждого изменения выполнялась пара команд "
        "git add notes.txt (перенос текущей версии в индекс) и git commit -m (создание снимка в "
        "репозитории). Последовательность команд и ответы Git приведены в листинге 2.4."
    )
    commits_code = "\n".join([
        "C:\\Users\\Виола\\Variant4Repo>echo Строка 1 > notes.txt",
        "C:\\Users\\Виола\\Variant4Repo>git add notes.txt",
        'C:\\Users\\Виола\\Variant4Repo>git commit -m "Добавлена первая строка"',
        "[master (root-commit) fa82fd5] Добавлена первая строка",
        " 1 file changed, 1 insertion(+)",
        " create mode 100644 notes.txt",
        "",
        "C:\\Users\\Виола\\Variant4Repo>echo Строка 2 >> notes.txt",
        "C:\\Users\\Виола\\Variant4Repo>git add notes.txt",
        'C:\\Users\\Виола\\Variant4Repo>git commit -m "Добавлена вторая строка"',
        "[master 94d6e26] Добавлена вторая строка",
        " 1 file changed, 1 insertion(+)",
        "",
        "C:\\Users\\Виола\\Variant4Repo>echo Строка 3 >> notes.txt",
        "C:\\Users\\Виола\\Variant4Repo>git add notes.txt",
        'C:\\Users\\Виола\\Variant4Repo>git commit -m "Добавлена третья строка"',
        "[master 1824927] Добавлена третья строка",
        " 1 file changed, 1 insertion(+)",
    ])
    add_code_block(doc, "Листинг 2.4 – Создание трёх последовательных коммитов", commits_code)
    add_body(
        doc,
        "Метаданные сформированных коммитов, извлечённые из базы объектов репозитория командой "
        "git log --stat, представлены в таблице 2.2."
    )
    add_label(doc, "Таблица 2.2 – Хронология коммитов ветки master")
    add_table(
        doc,
        ["Хеш", "Дата и время", "Сообщение коммита", "Изменение"],
        [
            ["fa82fd5", "20.10.2026 12:18:18", "Добавлена первая строка", "создан notes.txt (+1)"],
            ["94d6e26", "20.10.2026 12:19:07", "Добавлена вторая строка", "notes.txt (+1 строка)"],
            ["1824927", "22.11.2026 22:25:11", "Добавлена третья строка", "notes.txt (+1 строка)"],
        ],
        [2.1, 4.1, 5.8, 4.5],
        font_size=12,
        mono_cols={0},
    )

    add_page_break(doc)
    add_body(
        doc,
        "Коммиты образуют линейную цепочку в ветке master: fa82fd5 является корневым (root-commit), "
        "94d6e26 ссылается на него, 1824927 — на 94d6e26. Указатели HEAD и master указывают на "
        "1824927. Связь коммитов и рабочего каталога показана на рисунке 2.1."
    )
    add_figure(
        doc,
        FIG / "Рисунок_2_1_Граф_коммитов.png",
        "Рисунок 2.1 – Граф истории коммитов ветки master и незафиксированное изменение",
        width_cm=15.8,
    )

    add_heading2(doc, "2.4 Просмотр истории и анализ незафиксированных изменений")
    add_body(
        doc,
        "После третьего коммита в notes.txt дописана строка «Новая строка для проверки» без "
        "git add и git commit. Вывод команд git log --oneline и type notes.txt показан на рисунке 2.2."
    )
    add_figure(
        doc,
        FIG / "Рисунок_2_2_История_и_содержимое.png",
        "Рисунок 2.2 – Вывод команд git log --oneline и type notes.txt в cmd.exe",
        width_cm=15.5,
    )

    add_page_break(doc)
    add_body(
        doc,
        "Сравнение двух выводов на рисунке 2.2 наглядно демонстрирует различие между репозиторием и "
        "рабочим каталогом. Команда git log --oneline читает только базу зафиксированных коммитов и "
        "выводит их в обратном хронологическом порядке: 1824927 (HEAD -> master), 94d6e26, fa82fd5. "
        "Команда type notes.txt читает файл непосредственно с диска, поэтому отображает все четыре "
        "строки, включая ещё не зафиксированную."
    )
    add_body(
        doc,
        "Для проверки статуса незафиксированной правки на копии репозитория из архива Variant4Repo.zip "
        "выполнены команды git status и git diff. Их фактический вывод представлен в листинге 2.5."
    )
    status_diff_code = "\n".join([
        "$ git status",
        "On branch master",
        "Changes not staged for commit:",
        '  (use "git add <file>..." to update what will be committed)',
        '  (use "git restore <file>..." to discard changes in working directory)',
        "        modified:   notes.txt",
        "",
        "no changes added to commit (use \"git add\" and/or \"git commit -a\")",
        "",
        "$ git diff --ignore-cr-at-eol",
        "diff --git a/notes.txt b/notes.txt",
        "index b1a3ee5..da1466a 100644",
        "--- a/notes.txt",
        "+++ b/notes.txt",
        "@@ -1,3 +1,4 @@",
        " Строка 1",
        " Строка 2",
        " Строка 3",
        "+Новая строка для проверки",
    ])
    add_code_block(
        doc,
        "Листинг 2.5 – Проверка состояния рабочего каталога и отличий от HEAD (архив Variant4Repo.zip)",
        status_diff_code,
    )
    add_body(
        doc,
        "Git относит notes.txt к категории «Changes not staged for commit»: файл отслеживается и "
        "изменён относительно индекса и последнего коммита, однако в область подготовления новая "
        "версия ещё не помещена."
    )
    add_body(
        doc,
        "В объектах первых трёх коммитов строки завершаются символом LF, а в рабочей копии после "
        "редактирования в Windows — парой CRLF. Поэтому обычный git diff без нормализации помечает "
        "все строки, а git diff --ignore-cr-at-eol выделяет только добавленную четвёртую строку. "
        "Параметр core.autocrlf = true устраняет такие ложные различия в Windows [5]."
    )
    add_body(
        doc,
        "Для фиксации проверочной строки выполняются git add notes.txt и git commit -m \"Добавлена "
        "проверочная строка\"; для отмены правки — git restore notes.txt. В архиве изменение "
        "намеренно оставлено незафиксированным."
    )

    add_page_break(doc)
    add_heading2(doc, "2.5 Подключение удалённого репозитория и проверка настроек")
    add_body(
        doc,
        "Журнал .git/logs/HEAD показывает, что выполнялось переименование ветки (git branch -M "
        "master), а в .git/config добавлено подключение origin (листинг 2.6)."
    )
    remote_code = "\n".join([
        "Фрагмент файла .git/config:",
        '[remote "origin"]',
        "        url = https://github.com/Viola181818/Variant4Repo.gi",
        "        fetch = +refs/heads/*:refs/remotes/origin/*",
        "$ git remote -v",
        "origin  https://github.com/Viola181818/Variant4Repo.gi (fetch)",
        "origin  https://github.com/Viola181818/Variant4Repo.gi (push)",
        "$ git branch -vv",
        "* master 1824927 Добавлена третья строка",
    ])
    add_code_block(doc, "Листинг 2.6 – Конфигурация удалённого репозитория и ветки master", remote_code)
    add_body(
        doc,
        "В URL указано .gi вместо .git (.../Variant4Repo.gi), из-за чего GitHub отвечает "
        "«repository not found»: файл .git/FETCH_HEAD пуст, а у master нет связи [origin/master]."
    )
    add_body(
        doc,
        "Пересоздавать репозиторий не требуется: после создания пустого репозитория Variant4Repo "
        "на GitHub адрес исправляется командой git remote set-url, затем история отправляется "
        "на сервер (листинг 2.7)."
    )
    fix_remote_code = "\n".join([
        "git remote set-url origin https://github.com/Viola181818/Variant4Repo.git",
        "git remote -v",
        "git push -u origin master",
    ])
    add_code_block(
        doc,
        "Листинг 2.7 – Исправление адреса origin и публикация истории на GitHub",
        fix_remote_code,
    )
    add_body(
        doc,
        "Команда git push передаёт только коммиты fa82fd5, 94d6e26 и 1824927; незакоммиченная "
        "четвёртая строка останется локальной. Итоги проверки приведены в таблице 2.3."
    )
    add_label(doc, "Таблица 2.3 – Результаты проверки репозитория Variant4Repo")
    add_table(
        doc,
        ["Проверяемый этап", "Полученный результат"],
        [
            ["Автор коммитов", "Виола <koreniha123@gmail.com>"],
            ["История master", "3 коммита: fa82fd5 → 94d6e26 → 1824927 (HEAD)"],
            ["Версия в HEAD", "notes.txt: 3 строки («Строка 1» … «Строка 3»)"],
            ["Рабочий каталог", "4 строки; notes.txt modified, not staged"],
            ["Подключение origin", "Опечатка .gi в URL; исправляется git remote set-url"],
        ],
        [4.8, 11.7],
        font_size=12,
    )

    # ----------------------------- ЗАКЛЮЧЕНИЕ -----------------------------
    add_page_break(doc)
    add_heading1(doc, "ЗАКЛЮЧЕНИЕ")
    add_body(
        doc,
        "В ходе выполнения лабораторной работы изучены назначение распределённых систем контроля "
        "версий, модель хранения снимков в Git, назначение рабочего каталога, области подготовления "
        "и локального репозитория, а также жизненный цикл состояний файла."
    )
    add_body(
        doc,
        "В практической части по варианту 4 выполнена первоначальная настройка автора коммитов и "
        "создан локальный репозиторий Variant4Repo в командной строке Windows. В файле notes.txt "
        "последовательно зафиксированы три версии отдельными коммитами: fa82fd5 «Добавлена первая "
        "строка», 94d6e26 «Добавлена вторая строка» и 1824927 «Добавлена третья строка». "
        "Исследована внутренняя структура каталога .git: объекты, индекс, указатель ветки master "
        "и журнал перемещений HEAD."
    )
    add_body(
        doc,
        "На примере добавления четвёртой проверочной строки без коммита показано принципиальное "
        "различие между содержимым рабочего каталога (type notes.txt выводит четыре строки) и "
        "зафиксированной историей (git log --oneline выводит три коммита). С помощью команд "
        "git status и git diff --ignore-cr-at-eol подтверждён статус неподготовленного изменения, "
        "а также рассмотрено влияние окончаний строк LF и CRLF при работе в Windows."
    )
    add_body(
        doc,
        "Дополнительно проверена конфигурация удалённого подключения origin: обнаружена опечатка "
        "в адресе (.gi вместо .git) и предложена последовательность команд git remote set-url и "
        "git push -u origin master для корректной публикации истории на GitHub. Таким образом, "
        "цель работы достигнута, практические навыки базового управления версиями в Git получены."
    )

    # ----------------------------- ИСТОЧНИКИ -----------------------------
    add_page_break(doc)
    add_heading1(doc, "СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ")
    sources = [
        "1) Chacon S., Straub B. Pro Git. – 2nd ed. – New York: Apress, 2014. – 458 p. – Режим доступа: https://git-scm.com/book/ru/v2. – Дата доступа: 06.12.2026.",
        "2) Git – Reference (Документация по командам Git) [Электронный ресурс]. – Режим доступа: https://git-scm.com/docs. – Дата доступа: 06.12.2026.",
        "3) Git – Download for Windows (Git for Windows) [Электронный ресурс]. – Режим доступа: https://git-scm.com/download/win. – Дата доступа: 06.12.2026.",
        "4) Managing remote repositories [Электронный ресурс] // GitHub Docs. – Режим доступа: https://docs.github.com/en/get-started/getting-started-with-git/managing-remote-repositories. – Дата доступа: 06.12.2026.",
        "5) Configuring Git to handle line endings [Электронный ресурс] // GitHub Docs. – Режим доступа: https://docs.github.com/en/get-started/getting-started-with-git/configuring-git-to-handle-line-endings. – Дата доступа: 06.12.2026.",
        "6) Настройка среды разработки: Visual Studio, VS Code или JetBrains Rider, интеграция с Git: методические указания к лабораторным работам по дисциплине «Инструменты и платформы проектирования и разработки программного обеспечения». – Пинск: ПолесГУ, 2026.",
    ]
    for source in sources:
        p = add_body(doc, source, first_line=False, align=WD_ALIGN_PARAGRAPH.JUSTIFY, size=12)
        p.paragraph_format.space_after = Pt(6)
        p.paragraph_format.line_spacing = 1.15

    # ----------------------------- ПРИЛОЖЕНИЕ А -----------------------------
    add_page_break(doc)
    add_heading1(doc, "ПРИЛОЖЕНИЕ А")
    add_body(
        doc,
        "Ниже приведён полный воспроизводимый сценарий выполнения индивидуального задания варианта 4 "
        "в командной строке Windows. Перед публикацией на GitHub в учётной записи должен быть создан "
        "пустой репозиторий Variant4Repo без начальных файлов README, .gitignore и лицензии."
    )
    appendix_code = "\n".join([
        ":: 1. Глобальная настройка автора коммитов и окончаний строк",
        'git config --global user.name "Виола"',
        'git config --global user.email "koreniha123@gmail.com"',
        "git config --global core.autocrlf true",
        "",
        ":: 2. Создание и инициализация локального репозитория",
        "cd C:\\Users\\Виола",
        "mkdir Variant4Repo",
        "cd Variant4Repo",
        "git init",
        "git branch -M master",
        "",
        ":: 3. Первая версия файла и первый (корневой) коммит",
        "echo Строка 1 > notes.txt",
        "git add notes.txt",
        'git commit -m "Добавлена первая строка"',
        "",
        ":: 4. Вторая версия файла и второй коммит",
        "echo Строка 2 >> notes.txt",
        "git add notes.txt",
        'git commit -m "Добавлена вторая строка"',
        "",
        ":: 5. Третья версия файла и третий коммит",
        "echo Строка 3 >> notes.txt",
        "git add notes.txt",
        'git commit -m "Добавлена третья строка"',
        "",
        ":: 6. Проверочная строка без фиксации и контроль состояния",
        "echo Новая строка для проверки >> notes.txt",
        "git log --oneline",
        "type notes.txt",
        "git status",
        "git diff",
        "",
        ":: 7. Подключение GitHub и отправка зафиксированной истории",
        "git remote add origin https://github.com/Viola181818/Variant4Repo.git",
        ":: Если origin уже был добавлен с ошибкой, исправить адрес:",
        "git remote set-url origin https://github.com/Viola181818/Variant4Repo.git",
        "git remote -v",
        "git push -u origin master",
    ])
    add_code_block(
        doc,
        "Листинг А.1 – Сценарий командной строки для воспроизведения работы варианта 4",
        appendix_code,
    )
    return doc


# ---------------------------------------------------------------------------
# Оценка разбиения на страницы по метрикам Times New Roman (Tinos)
# для точного заполнения номеров страниц в СОДЕРЖАНИИ.
# ---------------------------------------------------------------------------

FONT_REG = "/tmp/fonts/Tinos-Regular.ttf"
FONT_BOLD = "/tmp/fonts/Tinos-Bold.ttf"


def _font(size_pt: float, bold: bool = False, mono: bool = False) -> ImageFont.FreeTypeFont:
    if mono:
        return ImageFont.truetype("/usr/share/fonts/truetype/dejavu/DejaVuSansMono.ttf", max(1, round(size_pt * 10 * 0.93)))
    path = FONT_BOLD if bold and Path(FONT_BOLD).exists() else FONT_REG
    if not Path(path).exists():
        path = "/usr/share/fonts/truetype/dejavu/DejaVuSerif-Bold.ttf" if bold else "/usr/share/fonts/truetype/dejavu/DejaVuSerif.ttf"
    return ImageFont.truetype(path, max(1, round(size_pt * 10)))


def _wrap_lines(text: str, first_width_pt: float, width_pt: float, size_pt: float, bold=False, mono=False) -> int:
    if not text.strip():
        return 1
    font = _font(size_pt, bold=bold, mono=mono)
    # Word использует кернинг; лёгкая поправка на пробелы в ширине строки.
    lines = 1
    cur = 0.0
    limit = first_width_pt
    space_w = font.getlength(" ") / 10.0
    for word in text.split(" "):
        ww = font.getlength(word) / 10.0
        if cur == 0.0:
            if ww <= limit:
                cur = ww
            else:
                # Очень длинный токен переносится по символам.
                chars_per_line = max(1, int(limit / max(1.0, (font.getlength("W") / 10.0))))
                extra = max(0, (len(word) - chars_per_line + int(limit / 8)) // max(1, int(width_pt / 8)))
                lines += extra
                cur = min(ww, width_pt * 0.5)
        elif cur + space_w + ww <= limit + 0.5:
            cur += space_w + ww
        else:
            lines += 1
            limit = width_pt
            cur = ww if ww <= limit else width_pt * 0.5
    return lines


def iter_block_items(parent):
    body = parent.element.body
    for child in body.iterchildren():
        if child.tag == qn("w:p"):
            yield Paragraph(child, parent)
        elif child.tag == qn("w:tbl"):
            yield Table(child, parent)


def estimate_pages(doc: _Document) -> tuple[dict[str, int], list[tuple[int, float, str]]]:
    page = 1
    y = 0.0
    heading_pages: dict[str, int] = {}
    page_log: list[tuple[int, float, str]] = []

    # Объединим элементы с учётом keep_with_next (заголовок/подпись не отрываются от следующего блока).
    blocks = list(iter_block_items(doc))
    heights: list[float] = []
    page_breaks: list[bool] = []
    keeps: list[bool] = []
    labels: list[str] = []

    # Соответствие встроенных картинок -> размеры в pt.
    part = doc.part
    for b in blocks:
        if isinstance(b, Paragraph):
            xml = b._p.xml
            has_page_break = 'w:type="page"' in xml
            page_breaks.append(has_page_break)
            keeps.append(bool(b.paragraph_format.keep_with_next))
            labels.append(b.text[:60])
            if has_page_break:
                heights.append(0.0)
                continue
            blips = b._p.findall(".//" + qn("a:blip"))
            if blips:
                rid = blips[0].get(qn("r:embed"))
                image_part = part.related_parts[rid]
                with Image.open(__import__("io").BytesIO(image_part.blob)) as im:
                    px_w, px_h = im.size
                # Ширина рисунка задана явно при вставке — определим из wp:extent.
                extents = b._p.findall(".//" + qn("wp:extent"))
                if extents:
                    cx_emu = int(extents[0].get("cx"))
                    w_pt = cx_emu / 12700.0
                    h_pt = w_pt * px_h / px_w
                else:
                    h_pt = px_h * 72.0 / 150.0
                pf = b.paragraph_format
                sb = pf.space_before.pt if pf.space_before else 0
                sa = pf.space_after.pt if pf.space_after else 0
                heights.append(h_pt + sb + sa)
                continue

            pf = b.paragraph_format
            runs = [r for r in b.runs if r.text]
            if runs:
                size = runs[0].font.size.pt if runs[0].font.size else 14.0
                bold = bool(runs[0].bold)
            else:
                size = 14.0
                bold = False
            ls = pf.line_spacing
            if isinstance(ls, float):
                line_h = size * 1.15 * ls
            elif ls is not None:
                line_h = ls.pt
            else:
                line_h = size * 1.15 * 1.15
            first_indent = pf.first_line_indent.pt if pf.first_line_indent else 0.0
            n = _wrap_lines(b.text, TEXT_WIDTH_CM * 28.3465 - first_indent, TEXT_WIDTH_CM * 28.3465, size, bold=bold)
            sb = pf.space_before.pt if pf.space_before else 0.0
            sa = pf.space_after.pt if pf.space_after else 0.0
            heights.append(n * line_h + sb + sa)
        else:
            page_breaks.append(False)
            keeps.append(False)
            labels.append("[Таблица]")
            total_h = 0.0
            for row in b.rows:
                row_h = 0.0
                for cell in row.cells:
                    tcw = cell._tc.tcPr.find(qn("w:tcW"))
                    w_pt = (int(tcw.get(qn("w:w"))) / 20.0) if tcw is not None else TEXT_WIDTH_CM * 28.3465 / len(row.cells)
                    inner_w = w_pt - 0.3 * 28.3465
                    cell_h = 0.0
                    for cp in cell.paragraphs:
                        cruns = [r for r in cp.runs if r.text]
                        if not cruns:
                            cell_h += 6.0
                            continue
                        r0 = cruns[0]
                        sz = r0.font.size.pt if r0.font.size else 12.0
                        is_mono = (r0.font.name == "Consolas")
                        bld = bool(r0.bold)
                        left_ind = cp.paragraph_format.left_indent.pt if cp.paragraph_format.left_indent else 0.0
                        right_ind = cp.paragraph_format.right_indent.pt if cp.paragraph_format.right_indent else 0.0
                        avail = inner_w - left_ind - right_ind
                        if is_mono:
                            # В листинге переносы заданы явно через w:br.
                            n_lines = max(1, len(cp.text.split("\n")))
                            over = 0
                            fmono = _font(sz, mono=True)
                            for seg in cp.text.split("\n"):
                                seg_w = fmono.getlength(seg.expandtabs(4)) / 10.0
                                if seg_w > avail:
                                    over += int(seg_w // avail)
                            n_lines += over
                            lh = sz * 1.15
                        else:
                            n_lines = _wrap_lines(cp.text, avail, avail, sz, bold=bld)
                            cls = cp.paragraph_format.line_spacing
                            lh = cls.pt if cls is not None and not isinstance(cls, float) else sz * 1.15 * (cls or 1.15)
                        sb = cp.paragraph_format.space_before.pt if cp.paragraph_format.space_before else 0.0
                        sa = cp.paragraph_format.space_after.pt if cp.paragraph_format.space_after else 0.0
                        cell_h += n_lines * lh + sb + sa
                    cell_h += 4.0  # поля ячейки и границы
                    row_h = max(row_h, cell_h)
                total_h += row_h
            heights.append(total_h + 4.0)

    # Пропускаем титульный лист до первого page break (он всегда стр. 1) и содержание (стр. 2).
    seen_breaks = 0
    i = 0
    n_blocks = len(blocks)
    while i < n_blocks:
        b = blocks[i]
        if page_breaks[i]:
            seen_breaks += 1
            page += 1
            page_log.append((page - 1, y, "КОНЕЦ СТРАНИЦЫ"))
            y = 0.0
            i += 1
            continue
        if seen_breaks < 2:
            # Титульный лист и содержание заведомо занимают по одной странице.
            i += 1
            continue

        # Соберём цепочку keep_with_next, но не более 1 следующего блока для длинных абзацев,
        # и всю цепочку для заголовков/подписей/картинок.
        group_h = heights[i]
        j = i
        while keeps[j] and j + 1 < n_blocks and not page_breaks[j + 1]:
            nxt_h = heights[j + 1]
            if group_h + nxt_h > PAGE_BODY_HEIGHT_PT * 1.05:
                # Если вся связка больше страницы (напр., заголовок + очень большой блок),
                # переносить нечего — проверяем только сам заголовок с ~2 строками следующего.
                group_h = heights[i] + min(nxt_h, 40.0)
                break
            group_h += nxt_h
            j += 1
            if not keeps[j]:
                break

        if y > 0 and y + group_h > PAGE_BODY_HEIGHT_PT:
            page_log.append((page, y, "КОНЕЦ СТРАНИЦЫ (автоперенос)"))
            page += 1
            y = 0.0

        if isinstance(b, Paragraph) and b.style.name in ("Heading 1", "Heading 2"):
            heading_pages[b.text.strip()] = page
            labels[i] = f"=== {b.text.strip()} (стр. {page}) ==="

        y += heights[i]
        page_log.append((page, y, f"{heights[i]:6.1f} pt | {labels[i]}"))
        i += 1

    return heading_pages, page_log


def main():
    if not TEMPLATE.exists():
        raise FileNotFoundError(f"Не найден шаблон: {TEMPLATE}")

    page_map: dict[str, int] = {}
    for attempt in range(4):
        doc = build_document(page_map)
        measured, page_log = estimate_pages(doc)
        if measured == page_map:
            break
        page_map = measured

    # Сохраняем окончательную версию с заполненными номерами страниц.
    doc = build_document(page_map)
    measured, page_log = estimate_pages(doc)
    if measured != page_map:
        doc = build_document(measured)
        page_map = measured
        _, page_log = estimate_pages(doc)

    doc.save(OUTPUT)
    prune_unused_images(OUTPUT)

    # Печатаем сводку по страницам и заголовкам для контроля вёрстки.
    by_page: dict[int, float] = {}
    for pg, yy, msg in page_log:
        by_page[pg] = max(by_page.get(pg, 0.0), yy)
    print(f"Saved {OUTPUT}")
    print("\nЗаполнение страниц (лимит {:.1f} pt):".format(PAGE_BODY_HEIGHT_PT))
    for pg in sorted(by_page):
        print(f"  стр. {pg:2d}: {by_page[pg]:6.1f} pt ({by_page[pg] / PAGE_BODY_HEIGHT_PT * 100:5.1f} %)")
    print("\nНомера страниц в содержании:")
    for title, _ in TOC_TITLES:
        print(f"  {page_map.get(title, '?'):>2}  {title}")
    log_path = MATERIALS / "layout_check.txt"
    log_path.write_text(
        "\n".join(f"[стр. {pg:2d} | y={yy:6.1f}] {msg}" for pg, yy, msg in page_log),
        encoding="utf-8",
    )


if __name__ == "__main__":
    main()
