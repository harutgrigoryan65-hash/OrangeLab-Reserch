#!/usr/bin/env python3
"""
build_tz_form.py — единый генератор пары «ТЗ + Excel-форма»
(docx с техническим заданием + xlsx с пустой формой под сбор данных)
из одного JSON.

Использование:
    python3 build_tz_form.py <input.json> <output_dir>

Печатает в stdout JSON вида {"docx": "...", "xlsx": "..."} с путями к
результату.

Смысл существования этого скрипта — тот же, что у build_final_report.py,
только для ДРУГОЙ пары документов. build_final_report.py собирает финальный
отчёт ПО ИТОГАМ ресёрча; этот скрипт собирает документы, с которых ресёрч
НАЧИНАЕТСЯ: ТЗ на согласование и пустую Excel-форму к нему (правило
«сначала форма — потом ресёрч» из ../SKILL.md). Структура пары один раз
зафиксирована в коде — от задачи к задаче меняются только данные (JSON),
а не то, как они раскладываются в файлы.

Схема input.json описана в ../references/tz-form-format.md, рабочий пример
лежит рядом в example_tz_input.json.
"""
import json
import re
import sys
from pathlib import Path

from _archive import archive_matches

from docx import Document
from docx.shared import RGBColor

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

# Единая палитра скилла — та же, что в build_final_report.py, чтобы ТЗ,
# форма и финальный отчёт выглядели как документы одного проекта.
ACCENT = "ED7D31"        # баннеры листов формы
ACCENT_DARK = "C55A11"   # заголовки разделов в docx
HEADER_FILL = "404040"   # шапка таблиц формы
HEADER_TEXT = "FFFFFF"
GAP_MARK = "требует уточнения"
GAP_FILL = "FCE4D6"
GAP_TEXT = "9C3A0C"

DOCX_TABLE_STYLE = "Light Grid Accent 6"


# --------------------------------------------------------------------------
# Общие утилиты
# --------------------------------------------------------------------------

def date_display(iso):
    """'2026-07-14' -> '14.07.2026'; всё остальное — как есть."""
    m = re.fullmatch(r"(\d{4})-(\d{2})-(\d{2})", str(iso or "").strip())
    return f"{m.group(3)}.{m.group(2)}.{m.group(1)}" if m else str(iso or "")


def safe_filename(text):
    return re.sub(r"\s+", " ", re.sub(r'[/\\:*?"<>|]', "-", text)).strip()


def build_filenames(data, output_dir):
    """Имена пары повторяют эталонную пару в корне проекта:
    «ТЗ <тема> <версия>.docx» и «Excel-форма к ТЗ <тема>.xlsx».
    ТЗ — живой версионируемый документ (раздел «История версий» внутри),
    поэтому версия в имени docx здесь уместна — в отличие от финальных
    отчётов, где вместо версий метка времени."""
    topic = safe_filename(data["topic"])
    version = safe_filename(data.get("version", "v1"))
    out = Path(output_dir)
    out.mkdir(parents=True, exist_ok=True)
    return (out / f"ТЗ {topic} {version}.docx",
            out / f"Excel-форма к ТЗ {topic}.xlsx")


def is_gap(value):
    return isinstance(value, str) and GAP_MARK in value.lower()


# --------------------------------------------------------------------------
# DOCX — техническое задание
# --------------------------------------------------------------------------

def _add_runs(paragraph, text, bold_all=False):
    """Мини-разметка: **жирные** сегменты внутри абзаца."""
    for i, part in enumerate(re.split(r"\*\*(.+?)\*\*", text)):
        if not part:
            continue
        run = paragraph.add_run(part)
        run.bold = bold_all or bool(i % 2)


def _heading(doc, text):
    h = doc.add_heading(text, level=1)
    for run in h.runs:
        run.font.color.rgb = RGBColor.from_string(ACCENT_DARK)
    return h


def _table(doc, block):
    cols = block["columns"]
    rows = block.get("rows", [])
    table = doc.add_table(rows=1 + len(rows), cols=len(cols))
    table.style = DOCX_TABLE_STYLE
    for j, title in enumerate(cols):
        cell = table.rows[0].cells[j]
        cell.text = ""
        _add_runs(cell.paragraphs[0], str(title), bold_all=True)
    for i, row in enumerate(rows, start=1):
        for j, value in enumerate(row[:len(cols)]):
            table.rows[i].cells[j].text = ""
            _add_runs(table.rows[i].cells[j].paragraphs[0], str(value))


def build_docx(data, path, xlsx_name):
    doc = Document()

    doc.add_heading(data.get("doc_title", "ТЕХНИЧЕСКОЕ ЗАДАНИЕ"), level=0)
    p = doc.add_paragraph()
    _add_runs(p, data["subtitle"], bold_all=True)

    meta = (f"Версия: {data.get('version', 'v1')} от "
            f"{date_display(data.get('date', ''))}. "
            f"Статус: {data.get('status', 'на согласование')}. "
            "Документ живой и обновляемый — все новые вводные фиксируются "
            "здесь, в истории версий.")
    _add_runs(doc.add_paragraph(), meta)

    sheets = data.get("form", {}).get("sheets", [])
    if sheets:
        listing = ", ".join(f"«{s['name']}»" for s in sheets)
        _add_runs(doc.add_paragraph(),
                  f"**Сопроводительный файл: «{xlsx_name}»** — "
                  f"листы «ТЗ (свод)», {listing}.")

    for extra in data.get("intro", []):
        _add_runs(doc.add_paragraph(), extra)

    for section in data.get("sections", []):
        _heading(doc, section["heading"])
        for block in section.get("blocks", []):
            btype = block.get("type", "text")
            if btype == "text":
                for para in block.get("paragraphs", []):
                    _add_runs(doc.add_paragraph(), para)
            elif btype == "bullets":
                for item in block.get("items", []):
                    _add_runs(doc.add_paragraph(style="List Bullet"), item)
            elif btype == "numbered":
                for item in block.get("items", []):
                    _add_runs(doc.add_paragraph(style="List Number"), item)
            elif btype == "table":
                _table(doc, block)
            else:
                raise ValueError(f"Неизвестный тип блока: {btype!r}")

    doc.save(path)


# --------------------------------------------------------------------------
# XLSX — форма под сбор данных
# --------------------------------------------------------------------------

def build_xlsx(data, path, docx_name):
    thin = Side(style="thin", color="BFBFBF")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    banner_font = Font(bold=True, color=HEADER_TEXT, size=12)
    banner_fill = PatternFill("solid", fgColor=ACCENT)
    header_font = Font(bold=True, color=HEADER_TEXT)
    header_fill = PatternFill("solid", fgColor=HEADER_FILL)
    wrap = Alignment(wrap_text=True, vertical="top")

    form = data.get("form", {})
    wb = Workbook()

    # ---- лист «ТЗ (свод)» — обложка формы -------------------------------
    ws = wb.active
    ws.title = "ТЗ (свод)"
    ws.sheet_view.showGridLines = False
    for col, width in (("A", 3), ("B", 28), ("C", 100)):
        ws.column_dimensions[col].width = width

    ws.merge_cells("B2:C2")
    cell = ws["B2"]
    cell.value = (f"Excel-форма к ТЗ «{data['subtitle']}» — "
                  f"{data.get('version', 'v1')} от "
                  f"{date_display(data.get('date', ''))}, "
                  f"статус: {data.get('status', 'на согласование')}")
    cell.font = banner_font
    cell.fill = banner_fill
    cell.alignment = Alignment(wrap_text=True, vertical="center")
    ws.row_dimensions[2].height = 34

    sheets = form.get("sheets", [])
    auto_items = [
        ("Источник правил",
         f"Документ «{docx_name}» — форма вторична к ТЗ; любые изменения "
         "структуры (столбцы, строки, листы) сначала фиксируются в ТЗ."),
        ("Листы формы",
         "; ".join(f"«{s['name']}» — {s['banner'].split('.')[0]}"
                   for s in sheets)),
    ]
    row = 4
    for label, value in auto_items + [tuple(i) for i in
                                      form.get("cover", {}).get("items", [])]:
        ws.cell(row=row, column=2, value=label).font = Font(bold=True)
        ws.cell(row=row, column=2).alignment = wrap
        ws.cell(row=row, column=3, value=value).alignment = wrap
        row += 2

    # ---- листы данных ----------------------------------------------------
    for spec in sheets:
        ws = wb.create_sheet(spec["name"][:31])
        columns = [c if isinstance(c, dict) else {"title": c}
                   for c in spec["columns"]]
        ncols = len(columns)

        ws.merge_cells(start_row=1, start_column=1,
                       end_row=1, end_column=ncols)
        cell = ws.cell(row=1, column=1, value=spec["banner"])
        cell.font = banner_font
        cell.fill = banner_fill
        cell.alignment = Alignment(wrap_text=True, vertical="center")
        ws.row_dimensions[1].height = 34

        for j, col in enumerate(columns, start=1):
            cell = ws.cell(row=3, column=j, value=col["title"])
            cell.font = header_font
            cell.fill = header_fill
            cell.border = border
            cell.alignment = wrap
            ws.column_dimensions[get_column_letter(j)].width = (
                col.get("width", 14))

        # Предзаполненные строки-примеры; None/[] в списке — пустая
        # строка-разделитель (граница блока страны/категории, как в эталоне).
        row = 4
        for values in spec.get("rows", []):
            if not values:
                row += 1
                continue
            for j, value in enumerate(values[:ncols], start=1):
                cell = ws.cell(row=row, column=j, value=value)
                # Текст, начинающийся с «=», openpyxl сохраняет как формулу;
                # битая «формула» ломает файл (Excel просит восстановление).
                # Формулой считаем только =ИМЯФУНКЦИИ(... или =A1-ссылки.
                if (isinstance(value, str) and value.startswith("=")
                        and not re.match(r"^=[A-Za-z]+[($]|^=[A-Z]+\d", value)):
                    cell.data_type = "s"
                cell.border = border
                cell.alignment = wrap
                if is_gap(value):
                    cell.fill = PatternFill("solid", fgColor=GAP_FILL)
                    cell.font = Font(color=GAP_TEXT, italic=True)
            row += 1

        # Пустые строки с рамкой — место под сбор данных.
        for _ in range(spec.get("empty_rows", 25)):
            for j in range(1, ncols + 1):
                ws.cell(row=row, column=j).border = border
            row += 1

        ws.freeze_panes = spec.get("freeze", "C4")

    wb.save(path)


# --------------------------------------------------------------------------

def main():
    if len(sys.argv) != 3:
        sys.exit("Использование: build_tz_form.py <input.json> <output_dir>")
    data = json.loads(Path(sys.argv[1]).read_text(encoding="utf-8"))
    docx_path, xlsx_path = build_filenames(data, sys.argv[2])

    # Прежние ТЗ/форма по этой же теме (любая версия) — в архив, пока их не
    # затёрла новая пара. Особенно важно для xlsx: она пишется под
    # фиксированным именем и без этого шага молча перезаписывалась бы.
    out_dir = Path(sys.argv[2])
    topic = safe_filename(data["topic"])
    archive_dir = Path(__file__).resolve().parents[4] / "deliverables" / "архивы" / "ресёрчи"
    archive_matches(
        [out_dir / f"ТЗ {topic} *.docx", out_dir / f"Excel-форма к ТЗ {topic}.xlsx"],
        archive_dir,
    )

    build_docx(data, docx_path, xlsx_path.name)
    build_xlsx(data, xlsx_path, docx_path.name)
    print(json.dumps({"docx": str(docx_path), "xlsx": str(xlsx_path)},
                     ensure_ascii=False))


if __name__ == "__main__":
    main()
