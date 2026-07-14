#!/usr/bin/env python3
"""
build_final_report.py — единый генератор финального отчёта
(тройка файлов Excel + PDF + Markdown) из одного JSON с данными ресёрча.

Использование:
    python3 build_final_report.py <input.json> <output_dir>

Печатает в stdout JSON вида {"xlsx": "...", "pdf": "...", "md": "..."} с
путями к результату.

Смысл существования этого скрипта: Excel и PDF должны каждый раз выглядеть
и структурироваться одинаково, независимо от того, какая именно тема
исследовалась. Если формат придумывать заново на каждый запрос, он неизбежно
"плавает" от раза к разу — разные заголовки, разное форматирование, разный
порядок разделов. Этот скрипт фиксирует оформление в коде: меняются только
данные (JSON на входе), а не то, как они раскладываются в файл.

Схема input.json подробно описана в ../references/final-report-format.md,
рабочий пример лежит рядом в example_input.json.

Расширения 13.07.2026 (обратно совместимы, старые JSON работают как раньше):
- section.type: "table" (по умолчанию) | "text" | "diagram".
  "text"    — {"paragraphs": ["...", ...]} — абзацы вывода/нарратива;
  "diagram" — {"levels": [["box", ...], ...], "caption": "..."} — послойная
              схема (воронка, маршрутизация): уровни сверху вниз, стрелки
              между уровнями рисуются автоматически.
- section.sheet: имя листа Excel. Если хоть у одной секции указан sheet,
  Excel становится многолистовым: титул/вывод/пробелы/источники/рекомендация
  ложатся на первый лист «Свод», секции — на свои листы в порядке появления.
  Без поля sheet всё, как раньше, на одном листе «Отчёт».
- Третий файл вывода — Markdown (.md) с тем же именем: открывается везде,
  где нет офисных программ (мессенджеры, телефоны, git). Схемы в нём
  рендерятся текстовым блоком, таблицы — markdown-таблицами.
"""
import json
import re
import subprocess
import sys
from functools import reduce
from math import lcm
from datetime import datetime
from pathlib import Path

from _archive import archive_matches

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from reportlab.lib import colors
from reportlab.lib.enums import TA_CENTER, TA_LEFT
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.lib.units import mm
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.pdfmetrics import registerFontFamily
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.platypus import (
    HRFlowable, ListFlowable, ListItem, Paragraph, SimpleDocTemplate,
    Spacer, Table, TableStyle,
)

# Метка пробела в данных. Именно эта строка (без учёта регистра) в ячейке
# включает подсветку — общее правило "явный пробел, не ноль и не тихий
# пропуск" зафиксировано в ../SKILL.md и ../references/*.md, здесь оно же
# реализовано технически.
GAP_MARK = "требует уточнения"

# Оформление. ACCENT — тёплый оранжевый по умолчанию; если у компании
# появится официальный фирменный цвет, замените
# ACCENT/ACCENT_DARK на его HEX-код — это единственное место, где это нужно
# сделать.
ACCENT = "ED7D31"
ACCENT_DARK = "C55A11"
GAP_FILL = "FCE4D6"
GAP_TEXT = "9C3A0C"
HEADER_TEXT = "FFFFFF"
DIAG_FILL = "FDF2E9"   # заливка боксов схемы — светлее GAP_FILL, чтобы
DIAG_LINE = "E8A87C"   # пробелы и схема не путались между собой


def _find_font_dir():
    """Ищет каталог со шрифтами DejaVu: сначала стандартный линуксовый путь
    (окружение claude.ai/Cowork), затем шрифты из пакета matplotlib —
    рабочий вариант на macOS, где системного DejaVu нет."""
    candidates = ["/usr/share/fonts/truetype/dejavu"]
    try:
        import matplotlib
        candidates.append(str(Path(matplotlib.get_data_path()) / "fonts" / "ttf"))
    except ImportError:
        pass
    for d in candidates:
        # Нужны все четыре начертания: минимальный пакет fonts-dejavu-core
        # содержит только Regular/Bold — тогда идём за полным набором в
        # matplotlib (register_fonts регистрирует и Oblique).
        if (Path(d, "DejaVuSans.ttf").exists()
                and Path(d, "DejaVuSans-Oblique.ttf").exists()):
            return d
    raise FileNotFoundError(
        "Шрифты DejaVu не найдены — установите matplotlib (pip install "
        "matplotlib) или системные шрифты dejavu.")


FONT_DIR = _find_font_dir()
RECALC_SCRIPT = "/mnt/skills/public/xlsx/scripts/recalc.py"


# --------------------------------------------------------------------------
# Общие утилиты
# --------------------------------------------------------------------------

_BANNED_RE = re.compile(
    r"(?i)\b("
    r"final|финал(?:ьный|ьная|ьное)?|"
    r"итогов(?:ый|ая|ое)|итог|"
    r"послед(?:ний|няя|нее)|last|"
    r"copy|копи[яю]|"
    r"new|нов(?:ый|ая|ое)|"
    r"v\d+|версия\s*\d*"
    r")\b"
)


def slugify(text, maxlen=50):
    """Оставляет только буквы (включая кириллицу), цифры, пробелы и дефисы —
    кавычки «», скобки, запятые и т.п. в именах файлов только мешают, когда
    файл потом прикладывают к письму или загружают куда-то ещё. Заодно
    вычищает слова-мусор вроде "final"/"копия" — см. _BANNED_RE выше."""
    text = (text or "").strip()
    text = _BANNED_RE.sub("", text)
    text = re.sub(r"[^\w\s-]", "", text, flags=re.UNICODE)
    text = re.sub(r"\s+", "_", text)
    text = re.sub(r"_+", "_", text)
    return text[:maxlen].strip("_")


def build_filenames(data, output_dir):
    """Имя файла = компания_блок_тема_ДАТА-ВРЕМЯ создания. Метка времени —
    это факт генерации конкретно ЭТОГО файла, отдельно от поля data["date"]
    (это дата актуальности данных, показывается ВНУТРИ документа).
    Возвращает и prefix (компания_блок_тема, без метки времени) — по нему
    archive_matches() в main() находит прежние версии того же отчёта."""
    company = slugify(data.get("company", "Отчёт"), maxlen=25) or "Отчёт"
    block = slugify(data.get("block", ""), maxlen=30)
    topic = slugify(data.get("topic", "Отчёт"), maxlen=40) or "Отчёт"
    prefix = "_".join(p for p in [company, block, topic] if p)

    now = datetime.now()
    stamp = now.strftime("%Y-%m-%d_%H-%M")

    date_iso = data.get("date") or now.strftime("%Y-%m-%d")
    try:
        date_display = datetime.strptime(date_iso, "%Y-%m-%d").strftime("%d.%m.%Y")
    except ValueError:
        date_display = date_iso

    stem = f"{prefix}_{stamp}" if prefix else stamp
    out = Path(output_dir)
    out.mkdir(parents=True, exist_ok=True)
    return out / f"{stem}.xlsx", out / f"{stem}.pdf", out / f"{stem}.md", date_display, prefix


def is_gap(value):
    return isinstance(value, str) and value.strip().lower() == GAP_MARK


def fmt_ru_number(v):
    """1234.5 -> '1 234,50', 1200 -> '1 200'."""
    if isinstance(v, bool):
        return str(v)
    if isinstance(v, float):
        s = f"{v:,.2f}"
        return s.replace(",", "").replace(".", ",").replace("", " ")
    if isinstance(v, int):
        return f"{v:,}".replace(",", " ")
    return str(v)


def diagram_grid(levels):
    """Число колонок сетки схемы = НОК размеров уровней (макс. 12): так бокс
    каждого уровня занимает целое число колонок и уровни центрируются друг
    под другом без дробных ширин."""
    sizes = [max(1, len(lv)) for lv in levels] or [1]
    n = reduce(lcm, sizes, 1)
    return min(n, 12) or 1


def sheet_name_safe(name, used):
    """Excel: имя листа ≤31 символа, без []:*?/\\ и уникальное."""
    name = re.sub(r"[\[\]:*?/\\]", " ", str(name)).strip() or "Лист"
    name = name[:31]
    base, i = name, 2
    while name in used:
        suffix = f" ({i})"
        name = base[:31 - len(suffix)] + suffix
        i += 1
    used.add(name)
    return name


# --------------------------------------------------------------------------
# Excel
# --------------------------------------------------------------------------

def _setup_ws(ws):
    ws.sheet_view.showGridLines = False
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True


def build_excel(data, path, date_display):
    base_font = "Arial"
    thin = Side(style="thin", color="BFBFBF")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    header_fill = PatternFill("solid", fgColor=ACCENT)
    gap_fill = PatternFill("solid", fgColor=GAP_FILL)
    diag_fill = PatternFill("solid", fgColor=DIAG_FILL)
    diag_side = Side(style="medium", color=DIAG_LINE)
    diag_border = Border(left=diag_side, right=diag_side, top=diag_side, bottom=diag_side)

    sections = data.get("sections", [])
    multisheet = any(s.get("sheet") for s in sections)

    wb = Workbook()
    wb.properties.creator = data.get("company", "Отчёт")
    wb.properties.title = data.get("topic", "Отчёт")

    used_names = set()
    first_ws = wb.active
    first_ws.title = sheet_name_safe("Свод" if multisheet else "Отчёт", used_names)
    _setup_ws(first_ws)

    # Состояние по листам: текущая строка, ширины, freeze
    state = {first_ws.title: {"row": 1, "widths": {}, "freeze": None}}
    sheet_map = {}  # имя из JSON -> реальное имя листа

    def get_ws(section):
        if not multisheet or not section.get("sheet"):
            return first_ws
        wanted = str(section["sheet"])
        if wanted in sheet_map:
            return wb[sheet_map[wanted]]
        real = sheet_name_safe(wanted, used_names)
        ws = wb.create_sheet(real)
        _setup_ws(ws)
        sheet_map[wanted] = real
        state[real] = {"row": 1, "widths": {}, "freeze": None}
        ws.cell(row=1, column=1, value=wanted).font = Font(
            name=base_font, size=13, bold=True, color=ACCENT_DARK)
        state[real]["row"] = 3
        return ws

    def bump_width(ws, col, value, cap=45):
        st = state[ws.title]
        st["widths"][col] = max(st["widths"].get(col, 8), min(len(str(value)) + 2, cap))

    def write_wrapped(ws, text, font, span):
        st = state[ws.title]
        r = st["row"]
        c = ws.cell(row=r, column=1, value=text)
        c.font = font
        c.alignment = Alignment(wrap_text=True, vertical="top")
        if span > 1:
            ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=span)
        st["row"] += 1
        return c

    max_cols = max(
        [len(s.get("columns", [])) for s in sections if s.get("type", "table") == "table"]
        + [diagram_grid(s.get("levels", [])) for s in sections if s.get("type") == "diagram"]
        + [4])

    # ---- титул на первом листе ----
    st0 = state[first_ws.title]
    first_ws.cell(row=st0["row"], column=1, value=data.get("company", "")).font = Font(
        name=base_font, size=16, bold=True, color=ACCENT_DARK)
    st0["row"] += 1
    block_line, topic_line = data.get("block", ""), data.get("topic", "")
    title = f"{block_line} — {topic_line}" if block_line else topic_line
    first_ws.cell(row=st0["row"], column=1, value=title).font = Font(
        name=base_font, size=12, bold=True)
    st0["row"] += 1
    first_ws.cell(row=st0["row"], column=1,
                  value=f"Отчёт сформирован: {date_display}").font = Font(
        name=base_font, size=9, italic=True, color="808080")
    st0["row"] += 2

    summary = data.get("summary")
    if summary:
        write_wrapped(first_ws, f"Вывод: {summary}",
                      Font(name=base_font, size=10, italic=True), max_cols)
        st0["row"] += 1

    had_formula = False

    # ---- секции ----
    for section in sections:
        ws = get_ws(section)
        st = state[ws.title]
        stype = section.get("type", "table")

        if section.get("title"):
            ws.cell(row=st["row"], column=1, value=section["title"]).font = Font(
                name=base_font, size=11, bold=True)
            st["row"] += 1

        if stype == "text":
            for p in section.get("paragraphs", []):
                write_wrapped(ws, f"• {p}", Font(name=base_font, size=10), max_cols)
            st["row"] += 1
            continue

        if stype == "diagram":
            levels = section.get("levels", [])
            ncols = diagram_grid(levels)
            for li, level in enumerate(levels):
                boxes = level or [""]
                span = ncols // len(boxes)
                r = st["row"]
                ws.row_dimensions[r].height = 32
                for bi, label in enumerate(boxes):
                    c1 = bi * span + 1
                    c2 = c1 + span - 1
                    cell = ws.cell(row=r, column=c1, value=label)
                    cell.fill = diag_fill
                    cell.font = Font(name=base_font, size=10, bold=True, color=ACCENT_DARK)
                    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
                    for cc in range(c1, c2 + 1):
                        ws.cell(row=r, column=cc).border = diag_border
                        ws.cell(row=r, column=cc).fill = diag_fill
                    if c2 > c1:
                        ws.merge_cells(start_row=r, start_column=c1, end_row=r, end_column=c2)
                    bump_width(ws, c1, label, cap=30)
                st["row"] += 1
                if li < len(levels) - 1:
                    nxt = levels[li + 1] or [""]
                    nspan = ncols // len(nxt)
                    r = st["row"]
                    for bi in range(len(nxt)):
                        mid = bi * nspan + (nspan + 1) // 2
                        ac = ws.cell(row=r, column=mid, value="↓")
                        ac.font = Font(name=base_font, size=12, bold=True, color=ACCENT_DARK)
                        ac.alignment = Alignment(horizontal="center")
                    st["row"] += 1
            caption = section.get("caption")
            if caption:
                write_wrapped(ws, caption,
                              Font(name=base_font, size=9, italic=True, color="808080"), max_cols)
            st["row"] += 1
            for col in range(1, ncols + 1):
                bump_width(ws, col, " " * 18, cap=30)
            continue

        # ---- обычная таблица ----
        columns = section.get("columns", [])
        rows_data = section.get("rows", [])

        for col_idx, col_name in enumerate(columns, start=1):
            c = ws.cell(row=st["row"], column=col_idx, value=col_name)
            c.font = Font(name=base_font, size=10, bold=True, color=HEADER_TEXT)
            c.fill = header_fill
            c.border = border
            c.alignment = Alignment(vertical="center", wrap_text=True)
            bump_width(ws, col_idx, col_name)
        if st["freeze"] is None:
            st["freeze"] = st["row"] + 1
        st["row"] += 1

        data_start_row = st["row"]
        for r in rows_data:
            for col_idx, val in enumerate(r, start=1):
                c = ws.cell(row=st["row"], column=col_idx, value=val)
                c.border = border
                c.alignment = Alignment(wrap_text=True, vertical="top")
                if is_gap(val):
                    c.fill = gap_fill
                    c.font = Font(name=base_font, size=10, italic=True, color=GAP_TEXT)
                else:
                    c.font = Font(name=base_font, size=10)
                    if isinstance(val, float):
                        c.number_format = "#,##0.00"
                    elif isinstance(val, int) and not isinstance(val, bool):
                        c.number_format = "#,##0"
                bump_width(ws, col_idx, val)
            st["row"] += 1
        data_end_row = st["row"] - 1

        total_row = section.get("total_row")
        if total_row and data_end_row >= data_start_row:
            ws.cell(row=st["row"], column=1, value=total_row.get("label", "Итого")).font = Font(
                name=base_font, size=10, bold=True)
            for col_idx in total_row.get("sum_columns", []):
                col_letter = get_column_letter(col_idx)
                c = ws.cell(
                    row=st["row"], column=col_idx,
                    value=f"=SUM({col_letter}{data_start_row}:{col_letter}{data_end_row})")
                c.font = Font(name=base_font, size=10, bold=True)
                c.border = border
                c.number_format = "#,##0.00"
                had_formula = True
            st["row"] += 1

        st["row"] += 1

    # ---- пробелы/источники/рекомендация — на первом листе ----
    st0 = state[first_ws.title]
    gaps = data.get("gaps", [])
    if gaps:
        first_ws.cell(row=st0["row"], column=1, value="Требует уточнения").font = Font(
            name=base_font, size=11, bold=True, color=ACCENT_DARK)
        st0["row"] += 1
        for g in gaps:
            write_wrapped(first_ws, f"• {g}", Font(name=base_font, size=10, color=GAP_TEXT), max_cols)
        st0["row"] += 1

    sources = data.get("sources", [])
    if sources:
        first_ws.cell(row=st0["row"], column=1, value="Источники").font = Font(
            name=base_font, size=11, bold=True)
        st0["row"] += 1
        for s in sources:
            write_wrapped(first_ws, f"• {s}", Font(name=base_font, size=9, color="595959"), max_cols)
        st0["row"] += 1

    recommendation = data.get("recommendation")
    if recommendation:
        first_ws.cell(row=st0["row"], column=1, value="Рекомендация").font = Font(
            name=base_font, size=11, bold=True)
        st0["row"] += 1
        write_wrapped(first_ws, recommendation, Font(name=base_font, size=10), max_cols)

    # ---- ширины и freeze по каждому листу ----
    for ws in wb.worksheets:
        st = state.get(ws.title)
        if not st:
            continue
        for col, width in st["widths"].items():
            ws.column_dimensions[get_column_letter(col)].width = width
        if st["freeze"]:
            ws.freeze_panes = f"A{st['freeze']}"

    wb.save(path)
    return had_formula


def recalc_workbook(path):
    """Пересчитывает формулы через LibreOffice (см. xlsx skill)."""
    if not Path(RECALC_SCRIPT).exists():
        print(f"[!] recalc.py не найден ({RECALC_SCRIPT}) — откройте файл в "
              f"Excel/LibreOffice один раз, чтобы формулы пересчитались.", file=sys.stderr)
        return
    try:
        result = subprocess.run(
            ["python3", RECALC_SCRIPT, str(path.resolve())],
            capture_output=True, text=True, timeout=60,
        )
        if result.stdout.strip():
            print(f"[recalc] {result.stdout.strip()}")
        if result.returncode != 0:
            print(f"[!] recalc.py вернул ошибку:\n{result.stderr}", file=sys.stderr)
    except Exception as e:
        print(f"[!] Не удалось пересчитать формулы: {e}", file=sys.stderr)


# --------------------------------------------------------------------------
# PDF
# --------------------------------------------------------------------------

def register_fonts():
    pdfmetrics.registerFont(TTFont("DejaVuSans", f"{FONT_DIR}/DejaVuSans.ttf"))
    pdfmetrics.registerFont(TTFont("DejaVuSans-Bold", f"{FONT_DIR}/DejaVuSans-Bold.ttf"))
    pdfmetrics.registerFont(TTFont("DejaVuSans-Oblique", f"{FONT_DIR}/DejaVuSans-Oblique.ttf"))
    pdfmetrics.registerFont(TTFont("DejaVuSans-BoldOblique", f"{FONT_DIR}/DejaVuSans-BoldOblique.ttf"))
    registerFontFamily(
        "DejaVuSans", normal="DejaVuSans", bold="DejaVuSans-Bold",
        italic="DejaVuSans-Oblique", boldItalic="DejaVuSans-BoldOblique",
    )


def build_pdf(data, path, date_display):
    register_fonts()
    styles = getSampleStyleSheet()

    def style(name, **kw):
        base = dict(fontName="DejaVuSans", leading=14, alignment=TA_LEFT)
        base.update(kw)
        return ParagraphStyle(name, parent=styles["Normal"], **base)

    title_style = style("TitleRu", fontName="DejaVuSans-Bold", fontSize=18,
                         textColor=colors.HexColor("#" + ACCENT_DARK), spaceAfter=5)
    subtitle_style = style("SubtitleRu", fontName="DejaVuSans-Bold", fontSize=12,
                            leading=15, spaceAfter=4)
    meta_style = style("MetaRu", fontSize=9, textColor=colors.grey, spaceAfter=10)
    summary_style = style("SummaryRu", fontSize=10.5, spaceAfter=14, leading=15)
    h2_style = style("H2Ru", fontName="DejaVuSans-Bold", fontSize=12, spaceBefore=10, spaceAfter=6)
    body_style = style("BodyRu", fontSize=9.5, leading=13)
    gap_style = style("GapRu", fontSize=9.5, leading=13, textColor=colors.HexColor("#" + GAP_TEXT))
    source_style = style("SourceRu", fontSize=8.5, textColor=colors.HexColor("#595959"))
    caption_style = style("CaptionRu", fontSize=8.5, textColor=colors.grey,
                          spaceBefore=4, spaceAfter=6)
    box_style = style("BoxRu", fontName="DejaVuSans-Bold", fontSize=9,
                      leading=11.5, alignment=TA_CENTER,
                      textColor=colors.HexColor("#" + ACCENT_DARK))
    arrow_style = style("ArrowRu", fontName="DejaVuSans-Bold", fontSize=12,
                        alignment=TA_CENTER, textColor=colors.HexColor("#" + ACCENT_DARK))

    def diagram_flowable(section):
        """Послойная схема: уровни — строки боксов, между ними строки стрелок,
        выровненных по боксам следующего уровня."""
        levels = section.get("levels", [])
        if not levels:
            return None
        ncols = diagram_grid(levels)
        usable = A4[0] - 36 * mm
        col_w = usable / ncols

        rows, cmds, r = [], [], 0
        cmds += [
            ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
            ("TOPPADDING", (0, 0), (-1, -1), 5),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 5),
        ]
        for li, level in enumerate(levels):
            boxes = level or [""]
            span = ncols // len(boxes)
            row = []
            for bi, label in enumerate(boxes):
                row.append(Paragraph(str(label), box_style))
                row.extend([""] * (span - 1))
                c1, c2 = bi * span, bi * span + span - 1
                if c2 > c1:
                    cmds.append(("SPAN", (c1, r), (c2, r)))
                cmds.append(("BACKGROUND", (c1, r), (c2, r), colors.HexColor("#" + DIAG_FILL)))
                cmds.append(("BOX", (c1, r), (c2, r), 1, colors.HexColor("#" + DIAG_LINE)))
            rows.append(row)
            r += 1
            if li < len(levels) - 1:
                nxt = levels[li + 1] or [""]
                nspan = ncols // len(nxt)
                arrow_row = [""] * ncols
                for bi in range(len(nxt)):
                    arrow_row[bi * nspan + nspan // 2] = Paragraph("↓", arrow_style)
                rows.append(arrow_row)
                r += 1
        t = Table(rows, colWidths=[col_w] * ncols, hAlign="LEFT")
        t.setStyle(TableStyle(cmds))
        return t

    block_line, topic_line = data.get("block", ""), data.get("topic", "")
    story = [
        Paragraph(data.get("company", ""), title_style),
        Paragraph(f"{block_line} — {topic_line}" if block_line else topic_line, subtitle_style),
        Paragraph(f"Отчёт сформирован: {date_display}", meta_style),
    ]

    summary = data.get("summary")
    if summary:
        story.append(Paragraph(f"<b>Вывод:</b> {summary}", summary_style))

    for section in data.get("sections", []):
        stype = section.get("type", "table")
        if section.get("title"):
            story.append(Paragraph(section["title"], h2_style))

        if stype == "text":
            for p in section.get("paragraphs", []):
                story.append(Paragraph(f"•&nbsp;&nbsp;{p}", body_style))
                story.append(Spacer(1, 4))
            story.append(Spacer(1, 6))
            continue

        if stype == "diagram":
            t = diagram_flowable(section)
            if t is not None:
                story.append(t)
            caption = section.get("caption")
            if caption:
                story.append(Paragraph(caption, caption_style))
            story.append(Spacer(1, 10))
            continue

        columns = section.get("columns", [])
        rows_data = section.get("rows", [])
        table_rows = [columns] + [[fmt_ru_number(v) for v in r] for r in rows_data]

        gap_cell_coords = [
            (c_idx, r_idx) for r_idx, r in enumerate(rows_data, start=1)
            for c_idx, v in enumerate(r) if is_gap(v)
        ]

        total_row = section.get("total_row")
        if total_row:
            line = [""] * len(columns)
            line[0] = total_row.get("label", "Итого")
            for col_idx in total_row.get("sum_columns", []):
                i = col_idx - 1
                nums = [r[i] for r in rows_data if isinstance(r[i], (int, float))]
                complete = len(nums) == len(rows_data)
                line[i] = fmt_ru_number(round(sum(nums), 2)) if complete else GAP_MARK.capitalize()
            table_rows.append(line)

        wrapped = [table_rows[0]] + [
            [Paragraph(str(c), body_style) if len(str(c)) > 28 else c for c in row]
            for row in table_rows[1:]
        ]
        t = Table(wrapped, repeatRows=1, hAlign="LEFT")
        cmds = [
            ("FONTNAME", (0, 0), (-1, -1), "DejaVuSans"),
            ("FONTNAME", (0, 0), (-1, 0), "DejaVuSans-Bold"),
            ("FONTSIZE", (0, 0), (-1, -1), 9),
            ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#" + ACCENT)),
            ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
            ("GRID", (0, 0), (-1, -1), 0.5, colors.HexColor("#BFBFBF")),
            ("VALIGN", (0, 0), (-1, -1), "TOP"),
            ("TOPPADDING", (0, 0), (-1, -1), 4),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
        ]
        stripe_end = -2 if total_row else -1
        if rows_data:
            cmds.append(("ROWBACKGROUNDS", (0, 1), (-1, stripe_end),
                         [colors.white, colors.HexColor("#F7F7F7")]))
        if total_row:
            cmds.append(("FONTNAME", (0, -1), (-1, -1), "DejaVuSans-Bold"))
            cmds.append(("LINEABOVE", (0, -1), (-1, -1), 1, colors.HexColor("#" + ACCENT_DARK)))
        for c_idx, r_idx in gap_cell_coords:
            cmds.append(("TEXTCOLOR", (c_idx, r_idx), (c_idx, r_idx), colors.HexColor("#" + GAP_TEXT)))
        t.setStyle(TableStyle(cmds))
        story.append(t)
        story.append(Spacer(1, 10))

    gaps = data.get("gaps", [])
    if gaps:
        story.append(Paragraph("Требует уточнения", h2_style))
        story.append(ListFlowable(
            [ListItem(Paragraph(g, gap_style), bulletColor=colors.HexColor("#" + GAP_TEXT)) for g in gaps],
            bulletType="bullet"))
        story.append(Spacer(1, 8))

    sources = data.get("sources", [])
    if sources:
        story.append(Paragraph("Источники", h2_style))
        story.append(ListFlowable(
            [ListItem(Paragraph(s, source_style)) for s in sources], bulletType="bullet"))
        story.append(Spacer(1, 8))

    recommendation = data.get("recommendation")
    if recommendation:
        story.append(Paragraph("Рекомендация", h2_style))
        story.append(Paragraph(recommendation, body_style))

    footer_company = data.get("company", "").strip() or "Отчёт"

    def footer(canvas, doc):
        canvas.saveState()
        canvas.setFont("DejaVuSans", 8)
        canvas.setFillColor(colors.grey)
        canvas.drawRightString(A4[0] - 18 * mm, 12 * mm, f"{footer_company} · стр. {doc.page}")
        canvas.restoreState()

    doc = SimpleDocTemplate(
        str(path), pagesize=A4,
        topMargin=18 * mm, bottomMargin=18 * mm, leftMargin=18 * mm, rightMargin=18 * mm,
        title=f"{data.get('company', '')} — {topic_line}",
    )
    doc.build(story, onFirstPage=footer, onLaterPages=footer)


# --------------------------------------------------------------------------
# Markdown
# --------------------------------------------------------------------------

def _md_cell(v):
    """Значение ячейки для markdown-таблицы: числа в русском формате,
    вертикальная черта экранируется, чтобы не ломать разметку таблицы."""
    return fmt_ru_number(v).replace("|", "\\|").replace("\n", " ")


def build_markdown(data, path, date_display):
    """Третий файл вывода: тот же отчёт в Markdown — читается везде, где нет
    офисных программ. Схемы — текстовым блоком, таблицы — md-таблицами."""
    L = []
    company = data.get("company", "")
    block_line, topic_line = data.get("block", ""), data.get("topic", "")
    title = f"{block_line} — {topic_line}" if block_line else topic_line
    L.append(f"# {company}: {title}" if company else f"# {title}")
    L.append("")
    L.append(f"*Отчёт сформирован: {date_display}*")

    summary = data.get("summary")
    if summary:
        L += ["", f"**Вывод:** {summary}"]

    for section in data.get("sections", []):
        stype = section.get("type", "table")
        if section.get("title"):
            L += ["", f"## {section['title']}", ""]

        if stype == "text":
            for p in section.get("paragraphs", []):
                L.append(f"- {p}")
            continue

        if stype == "diagram":
            L.append("```")
            levels = section.get("levels", [])
            for li, level in enumerate(levels):
                L.append("   ".join(f"[ {b} ]" for b in level))
                if li < len(levels) - 1:
                    L.append(" " * 8 + "↓")
            L.append("```")
            caption = section.get("caption")
            if caption:
                L.append(f"*{caption}*")
            continue

        columns = section.get("columns", [])
        rows_data = section.get("rows", [])
        if columns:
            L.append("| " + " | ".join(_md_cell(c) for c in columns) + " |")
            L.append("|" + "---|" * len(columns))
            for r in rows_data:
                L.append("| " + " | ".join(_md_cell(v) for v in r) + " |")
            total_row = section.get("total_row")
            if total_row and rows_data:
                line = [""] * len(columns)
                line[0] = f"**{total_row.get('label', 'Итого')}**"
                for col_idx in total_row.get("sum_columns", []):
                    i = col_idx - 1
                    nums = [r[i] for r in rows_data if isinstance(r[i], (int, float))]
                    complete = len(nums) == len(rows_data)
                    line[i] = (f"**{fmt_ru_number(round(sum(nums), 2))}**"
                               if complete else GAP_MARK.capitalize())
                L.append("| " + " | ".join(line) + " |")

    gaps = data.get("gaps", [])
    if gaps:
        L += ["", "## Требует уточнения", ""]
        L += [f"- {g}" for g in gaps]

    sources = data.get("sources", [])
    if sources:
        L += ["", "## Источники", ""]
        L += [f"- {s}" for s in sources]

    recommendation = data.get("recommendation")
    if recommendation:
        L += ["", "## Рекомендация", "", recommendation]

    Path(path).write_text("\n".join(L) + "\n", encoding="utf-8")


# --------------------------------------------------------------------------

def main():
    if len(sys.argv) < 3:
        print("Использование: python3 build_final_report.py <input.json> <output_dir>")
        sys.exit(1)

    with open(sys.argv[1], encoding="utf-8") as f:
        data = json.load(f)

    xlsx_path, pdf_path, md_path, date_display, prefix = build_filenames(data, sys.argv[2])

    # Прежние xlsx/pdf/md по этой же теме (любая метка времени) — в архив,
    # пока не легли рядом новые. Без этого шага deliverables/ засоряется
    # версиями подряд без подсказки, какая актуальна.
    out_dir = Path(sys.argv[2])
    archive_dir = Path(__file__).resolve().parents[4] / "deliverables" / "архивы" / "ресёрчи"
    archive_matches(
        [out_dir / f"{prefix}_*.xlsx", out_dir / f"{prefix}_*.pdf", out_dir / f"{prefix}_*.md"],
        archive_dir,
    )

    had_formula = build_excel(data, xlsx_path, date_display)
    if had_formula:
        recalc_workbook(xlsx_path)
    build_pdf(data, pdf_path, date_display)
    build_markdown(data, md_path, date_display)

    print(json.dumps({"xlsx": str(xlsx_path), "pdf": str(pdf_path), "md": str(md_path)},
                     ensure_ascii=False))


if __name__ == "__main__":
    main()
