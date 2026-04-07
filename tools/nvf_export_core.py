"""
Общая логика выгрузки графика НВФ в Excel (CLI и веб-форма).
Оформление: объединения ячеек, границы и заливки по образцу Examples/Копия График НВФ.
"""
from __future__ import annotations

import json
from datetime import date, datetime, timedelta
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

ROOT = Path(__file__).resolve().parent.parent
DEFAULT_JSON = ROOT / "tools" / "nvf_normalized_sample.json"
OUTPUT_DIR = ROOT / "tools" / "output"

_MONTHS_RU = (
    "январь",
    "февраль",
    "март",
    "апрель",
    "май",
    "июнь",
    "июль",
    "август",
    "сентябрь",
    "октябрь",
    "ноябрь",
    "декабрь",
)

# Как в образце: жёлтая заливка колонки «Вид работ» (ARGB)
FILL_WORK_NAME = PatternFill(fill_type="solid", fgColor="FFFFFF00")

THIN_SIDE = Side(style="thin", color="FF000000")

BORDER_THIN = Border(
    left=THIN_SIDE,
    right=THIN_SIDE,
    top=THIN_SIDE,
    bottom=THIN_SIDE,
)

HEADER_FONT = Font(bold=True)
TITLE_FONT = Font(bold=True, size=12)


def load_rows(path: Path) -> list[dict]:
    data = json.loads(path.read_text(encoding="utf-8"))
    if not isinstance(data, list):
        raise ValueError("JSON должен быть массивом объектов")
    return data


def parse_date(s: str) -> date:
    return datetime.strptime(s.strip(), "%Y-%m-%d").date()


def iter_days(d0: date, d1: date):
    d = d0
    while d <= d1:
        yield d
        d += timedelta(days=1)


def _apply_border_grid(ws, min_row: int, max_row: int, min_col: int, max_col: int) -> None:
    for r in range(min_row, max_row + 1):
        for c in range(min_col, max_col + 1):
            ws.cell(r, c).border = BORDER_THIN


def _set_header_alignment(cell) -> None:
    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    cell.font = HEADER_FONT


def _merge_section_column(ws, rows: list[dict], data_start: int) -> None:
    """Колонка A: одна вертикальная область на каждую непрерывную группу с одинаковой секцией."""
    n = len(rows)
    i = 0
    while i < n:
        sec = rows[i].get("section")
        j = i + 1
        while j < n and rows[j].get("section") == sec:
            j += 1
        r_top = data_start + 2 * i
        r_bot = data_start + 2 * j - 1
        if r_bot > r_top:
            ws.merge_cells(start_row=r_top, start_column=1, end_row=r_bot, end_column=1)
        c = ws.cell(r_top, 1, sec)
        c.font = HEADER_FONT
        c.alignment = Alignment(horizontal="center", vertical="center")
        i = j


def _merge_capture_column(ws, rows: list[dict], data_start: int) -> None:
    """Колонка B: вертикальное объединение на каждую непрерывную пару (секция + захватка)."""
    n = len(rows)
    i = 0
    while i < n:
        sec = rows[i].get("section")
        cap = rows[i].get("capture")
        j = i + 1
        while (
            j < n
            and rows[j].get("section") == sec
            and rows[j].get("capture") == cap
        ):
            j += 1
        r_top = data_start + 2 * i
        r_bot = data_start + 2 * j - 1
        if r_bot > r_top:
            ws.merge_cells(start_row=r_top, start_column=2, end_row=r_bot, end_column=2)
        c = ws.cell(r_top, 2, cap)
        c.font = HEADER_FONT
        c.alignment = Alignment(horizontal="center", vertical="center")
        i = j


def _merge_volume_and_work_pairs(ws, rows: list[dict], data_start: int) -> None:
    """Колонки C–F: по две строки (План + Факт) на каждую позицию."""
    for i in range(len(rows)):
        r = data_start + 2 * i
        for col in (3, 4, 5, 6):
            ws.merge_cells(start_row=r, start_column=col, end_row=r + 1, end_column=col)
        ws.cell(r, 3).alignment = Alignment(horizontal="center", vertical="center")
        ws.cell(r, 4).alignment = Alignment(horizontal="center", vertical="center")
        ws.cell(r, 5).alignment = Alignment(horizontal="center", vertical="center")
        fcell = ws.cell(r, 6)
        fcell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        fcell.fill = FILL_WORK_NAME


def build_workbook(
    rows: list[dict],
    date_from: date,
    date_to: date,
) -> Workbook:
    if not rows:
        raise ValueError("Нет строк для выгрузки")

    days = list(iter_days(date_from, date_to))
    if not days:
        raise ValueError("Пустой диапазон дат")

    meta = rows[0]
    object_name = meta.get("object_name") or ""
    object_id = meta.get("object_id") or ""

    wb = Workbook()
    ws = wb.active
    ws.title = "График НВФ"

    cal_start_col = 8  # H
    num_days = len(days)
    last_col = cal_start_col + 2 * num_days - 1

    row_header = 8
    row_sub = 9
    row_res = 10
    data_start = 11

    # --- Метаданные (как в образце: подписи в A, значения в B) ---
    ws["A1"] = "Объект:"
    ws["B1"] = object_name
    ws["A2"] = "ID"
    ws["B2"] = object_id

    # Заголовок отчёта (объединение A7:C7 как в образце)
    ws.merge_cells(start_row=7, start_column=1, end_row=7, end_column=3)
    ws["A7"] = "График НВФ"
    ws["A7"].font = TITLE_FONT

    # --- Шапка: вертикальные объединения A8:A10, B8:B10, F8:F10, G8:G10; C8:E8; календарь H8 ---
    ws.merge_cells(start_row=row_header, start_column=1, end_row=10, end_column=1)
    ws.merge_cells(start_row=row_header, start_column=2, end_row=10, end_column=2)
    ws.merge_cells(start_row=row_header, start_column=3, end_row=row_header, end_column=5)
    ws.merge_cells(start_row=row_header, start_column=6, end_row=10, end_column=6)
    ws.merge_cells(start_row=row_header, start_column=7, end_row=10, end_column=7)
    ws.merge_cells(
        start_row=row_header,
        start_column=cal_start_col,
        end_row=row_header,
        end_column=last_col,
    )

    ws.cell(row_header, 1, "Секция")
    ws.cell(row_header, 2, "Захватка")
    ws.cell(row_header, 3, "Выполнение работ, м.кв.")
    ws.cell(row_header, 6, "Вид работ")
    ws.cell(row_header, 7, "План/факт")

    month_label = _MONTHS_RU[days[0].month - 1]
    ws.cell(row_header, cal_start_col, month_label.capitalize())

    ws.cell(row_sub, 3, "Итого объем, м.кв.")
    ws.cell(row_sub, 4, "Выполнено, м.кв.")
    ws.cell(row_sub, 5, "Остаток, м.кв.")

    for i, d in enumerate(days):
        c0 = cal_start_col + 2 * i
        c1 = c0 + 1
        ws.merge_cells(start_row=row_sub, start_column=c0, end_row=row_sub, end_column=c1)
        cell = ws.cell(row_sub, c0, datetime(d.year, d.month, d.day))
        cell.number_format = "DD.MM.YYYY"

    for i in range(num_days):
        c0 = cal_start_col + 2 * i
        ws.cell(row_res, c0, "Ресурс")
        ws.cell(row_res, c0 + 1, "Факт, м.кв.")

    for r in (row_header, row_sub, row_res):
        for c in range(1, last_col + 1):
            cell = ws.cell(r, c)
            if cell.value is not None:
                _set_header_alignment(cell)

    # --- Строки данных: только значения; A/B и объединения C–F — после записи ---
    r = data_start
    last_data_row = data_start - 1
    for rec in rows:
        ws.cell(r, 3, rec.get("total_volume_m2"))
        ws.cell(r, 4, rec.get("done_m2"))
        ws.cell(r, 5, rec.get("remaining_m2"))
        ws.cell(r, 6, rec.get("item_name"))
        ws.cell(r, 7, "План")
        ws.cell(r, 7).alignment = Alignment(horizontal="center", vertical="center")
        last_data_row = r
        r += 1
        ws.cell(r, 7, "Факт")
        ws.cell(r, 7).alignment = Alignment(horizontal="center", vertical="center")
        last_data_row = r
        r += 1

    _merge_section_column(ws, rows, data_start)
    _merge_capture_column(ws, rows, data_start)
    _merge_volume_and_work_pairs(ws, rows, data_start)

    # Границы: блок шапки и данных
    _apply_border_grid(ws, row_header, last_data_row, 1, last_col)
    for r in (1, 2):
        for c in (1, 2):
            ws.cell(r, c).border = BORDER_THIN

    # Ширина колонок
    ws.column_dimensions["A"].width = 10
    ws.column_dimensions["B"].width = 10
    for col in ("C", "D", "E"):
        ws.column_dimensions[col].width = 14
    ws.column_dimensions["F"].width = 22
    ws.column_dimensions["G"].width = 12
    for i in range(num_days):
        c0 = cal_start_col + 2 * i
        ws.column_dimensions[get_column_letter(c0)].width = 12
        ws.column_dimensions[get_column_letter(c0 + 1)].width = 12

    return wb
