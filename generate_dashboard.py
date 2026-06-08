"""
================================================================================
  АВТОМАТИЧЕСКИЙ ДАШБОРД — МЕСТОРОЖДЕНИЕ ЗАПАДНЫЙ АРАЛ (ТПП Устюрт)
  Скрипт генерирует Excel-книгу с тремя вкладками:
    1. "Дашборд"      — KPI-карточки, сводная таблица, графики
    2. "База данных"  — плоская таблица суточных данных всех скважин
    3. "Почасовые"    — часовые замеры (первые 500 строк на скважину)
  Требования: pip install openpyxl
  Запуск:     python generate_dashboard.py
================================================================================
"""

import re
import zipfile
import xml.etree.ElementTree as ET
from datetime import datetime, timedelta
from pathlib import Path

# ─────────────────────────────────────────────────────────────
#  ПАРАМЕТРЫ
# ─────────────────────────────────────────────────────────────
INPUT_FILE  = "ВНР_газовых_скважин_ТПП_Устюрт_ (5).xlsx"
OUTPUT_FILE = "Dashboard_Zapadny_Aral.xlsx"

# Корпоративная палитра
C_NAVY        = "1B2A4A"   # Slate Navy  — шапки
C_GREEN       = "4A7C59"   # Muted Green — акценты / положительные значения
C_RED         = "C0392B"   # Red         — предупреждения / аномалии
C_ORANGE      = "E67E22"   # Orange      — снижение тренда
C_WHITE       = "FFFFFF"
C_LIGHT_GRAY  = "F2F4F7"
C_BORDER      = "D0D5DD"
C_TEXT_DARK   = "1A1A2E"
C_TEXT_GRAY   = "667085"
C_YELLOW_BG   = "FFF8E1"   # фон KPI-карточки «предупреждение»
C_GREEN_BG    = "E8F5E9"
C_RED_BG      = "FFEBEE"

NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"


# ─────────────────────────────────────────────────────────────
#  ВСПОМОГАТЕЛЬНЫЕ ФУНКЦИИ
# ─────────────────────────────────────────────────────────────

def get_shared_strings(zf: zipfile.ZipFile) -> list:
    """Извлекает таблицу общих строк из xlsx."""
    xml_data = zf.read("xl/sharedStrings.xml").decode("utf-8")
    root = ET.fromstring(xml_data)
    result = []
    for si in root.findall(f"{{{NS}}}si"):
        t_nodes = si.findall(f".//{{{NS}}}t")
        result.append("".join(t.text or "" for t in t_nodes))
    return result


def excel_serial_to_date(serial) -> str | None:
    """Конвертирует серийный номер даты Excel в строку 'YYYY-MM-DD'."""
    try:
        s = float(serial)
        if s > 40000:
            return (datetime(1899, 12, 30) + timedelta(days=s)).strftime("%Y-%m-%d")
    except (TypeError, ValueError):
        pass
    return None


def safe_float(value) -> float | None:
    """Безопасное преобразование в float; возвращает None при ошибке."""
    try:
        f = float(value)
        return f if f > 0 else None
    except (TypeError, ValueError):
        return None


def parse_sheet(zf: zipfile.ZipFile, sheet_path: str, shared: list) -> list[dict]:
    """
    Разбирает один лист xlsx и возвращает список словарей:
      каждая строка → {col_letter: value, '_row': row_number}
    """
    xml_data = zf.read(sheet_path).decode("utf-8")
    root = ET.fromstring(xml_data)
    rows = []
    for row_el in root.findall(f".//{{{NS}}}row"):
        row_idx = int(row_el.get("r", 0))
        row_dict: dict = {"_row": row_idx}
        for cell in row_el.findall(f"{{{NS}}}c"):
            ref = cell.get("r", "")
            t   = cell.get("t", "")
            v_el = cell.find(f"{{{NS}}}v")
            if v_el is not None and v_el.text is not None:
                val = shared[int(v_el.text)] if t == "s" else v_el.text
            else:
                val = None
            col = re.sub(r"\d", "", ref)
            row_dict[col] = val
        rows.append(row_dict)
    return rows


def extract_daily_records(rows: list[dict]) -> list[dict]:
    """
    Из строк листа выбирает только суточные итоги:
    строка где A == 'Сред сут' (регистр-независимо).
    Маппинг колонок:
      B → дата (серийный номер), C → Ртр, D → Рзатр, E → Рлин,
      F → Тшл, O → Qg_day (тыс.м3/сут), P → Qg_raw, Q → Qg_uch
    """
    daily = []
    for r in rows:
        if r["_row"] < 17:
            continue
        a_val = r.get("A") or ""
        if "сред" not in str(a_val).lower():
            continue
        date_str = excel_serial_to_date(r.get("B"))
        daily.append({
            "date":   date_str,
            "Rtr":    safe_float(r.get("C")),
            "Rzatr":  safe_float(r.get("D")),
            "Rlin":   safe_float(r.get("E")),
            "Tshl":   safe_float(r.get("F")),
            "Qg_day": safe_float(r.get("O")),
            "Qg_raw": safe_float(r.get("P")),
            "Qg_uch": safe_float(r.get("Q")),
        })
    return daily


def extract_hourly_records(rows: list[dict], well_name: str) -> list[dict]:
    """
    Из строк листа выбирает почасовые замеры (A — дробное 0..23.75),
    добавляет имя скважины.
    """
    hourly = []
    current_date = None
    for r in rows:
        if r["_row"] < 17:
            continue
        a_val = r.get("A") or ""
        # Суточная заголовочная строка вида "01-02.09.25"
        if isinstance(a_val, str) and re.match(r"\d{2}-\d{2}\.", a_val):
            current_date = a_val
            continue
        # Суточный итог
        if "сред" in str(a_val).lower():
            continue
        try:
            hour_frac = float(a_val)
        except (TypeError, ValueError):
            continue
        hour_int  = int(hour_frac)
        minute    = int(round((hour_frac - hour_int) * 60))
        time_str  = f"{hour_int:02d}:{minute:02d}"
        hourly.append({
            "well":   well_name,
            "date":   current_date or "",
            "time":   time_str,
            "D_sht":  safe_float(r.get("B")),
            "Rtr":    safe_float(r.get("C")),
            "Rzatr":  safe_float(r.get("D")),
            "Rlin":   safe_float(r.get("E")),
            "Tshl":   safe_float(r.get("F")),
            "Qg_calc":safe_float(r.get("M")),
            "Qg_raw": safe_float(r.get("P")),
        })
    return hourly


def compute_well_stats(well_name: str, daily: list[dict]) -> dict:
    """Считает агрегаты по суточным данным одной скважины."""
    dated = sorted([d for d in daily if d["date"]], key=lambda x: x["date"])
    if not dated:
        return {}

    qg_list   = [d["Qg_day"] for d in dated if d["Qg_day"] and d["Qg_day"] > 0]
    rtr_list  = [d["Rtr"]    for d in dated if d["Rtr"]    and d["Rtr"]    > 5]
    rz_list   = [d["Rzatr"]  for d in dated if d["Rzatr"]  and d["Rzatr"]  > 5]
    rl_list   = [d["Rlin"]   for d in dated if d["Rlin"]   and d["Rlin"]   > 5]

    total_qg = sum(qg_list)
    avg_qg   = total_qg / len(qg_list) if qg_list else 0
    avg_rtr  = sum(rtr_list) / len(rtr_list) if rtr_list else 0
    avg_rz   = sum(rz_list)  / len(rz_list)  if rz_list  else 0
    avg_rl   = sum(rl_list)  / len(rl_list)  if rl_list  else 0
    rtr_min  = min(rtr_list) if rtr_list else 0
    rtr_max  = max(rtr_list) if rtr_list else 0

    # Аномальные сутки: дебит < 60 % от среднего
    anom_cnt = sum(1 for d in dated if d["Qg_day"] and avg_qg > 0 and d["Qg_day"] < avg_qg * 0.60)

    # Тренд: (среднее последних 30 − среднее первых 30) / первые 30
    trend_pct = 0.0
    if len(qg_list) >= 60:
        f30 = [d["Qg_day"] for d in dated[:30]  if d["Qg_day"] and d["Qg_day"] > 0]
        l30 = [d["Qg_day"] for d in dated[-30:] if d["Qg_day"] and d["Qg_day"] > 0]
        if f30 and l30:
            trend_pct = ((sum(l30)/len(l30)) - (sum(f30)/len(f30))) / (sum(f30)/len(f30)) * 100

    # Статус
    if anom_cnt > 20 or trend_pct < -40:
        status = "КРИТИЧНАЯ"
        status_color = C_RED
    elif anom_cnt > 5 or trend_pct < -15:
        status = "ВНИМАНИЕ"
        status_color = C_ORANGE
    else:
        status = "СТАБИЛЬНА"
        status_color = C_GREEN

    return {
        "name":       well_name,
        "date_from":  dated[0]["date"],
        "date_to":    dated[-1]["date"],
        "days":       len(dated),
        "total_qg":   total_qg,
        "avg_qg":     avg_qg,
        "avg_rtr":    avg_rtr,
        "avg_rz":     avg_rz,
        "avg_rl":     avg_rl,
        "rtr_min":    rtr_min,
        "rtr_max":    rtr_max,
        "anom_cnt":   anom_cnt,
        "trend_pct":  trend_pct,
        "status":     status,
        "status_color": status_color,
        "daily":      dated,
    }


# ─────────────────────────────────────────────────────────────
#  ЧТЕНИЕ ИСХОДНОГО ФАЙЛА
# ─────────────────────────────────────────────────────────────

def load_all_wells(input_path: str) -> tuple[list[dict], list[dict]]:
    """
    Загружает все листы xlsx, возвращает:
      well_stats  — список агрегатов по каждой скважине
      all_hourly  — объединённый список почасовых замеров
    """
    print(f"[1/4] Читаю файл: {input_path}")
    with zipfile.ZipFile(input_path, "r") as zf:
        shared = get_shared_strings(zf)

        # Карта rId → путь к листу
        wb_rels_xml = zf.read("xl/_rels/workbook.xml.rels").decode("utf-8")
        rel_map = {
            r.get("Id"): r.get("Target")
            for r in ET.fromstring(wb_rels_xml)
        }

        # Список листов
        wb_xml = zf.read("xl/workbook.xml").decode("utf-8")
        sheets_meta = []
        for s in ET.fromstring(wb_xml).findall(f".//{{{NS}}}sheet"):
            rid    = s.get("{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id")
            name   = s.get("name", "").strip()
            target = rel_map.get(rid, "")
            sheets_meta.append((name, target))

        well_stats = []
        all_hourly = []

        for sheet_name, sheet_target in sheets_meta:
            print(f"     ↳ {sheet_name}")
            rows   = parse_sheet(zf, f"xl/{sheet_target}", shared)
            daily  = extract_daily_records(rows)
            hourly = extract_hourly_records(rows, sheet_name)

            stats = compute_well_stats(sheet_name, daily)
            if stats:
                well_stats.append(stats)
            all_hourly.extend(hourly)

    print(f"     Загружено скважин: {len(well_stats)}, часовых замеров: {len(all_hourly)}")
    return well_stats, all_hourly


# ─────────────────────────────────────────────────────────────
#  ФОРМАТИРОВАНИЕ OPENPYXL
# ─────────────────────────────────────────────────────────────

try:
    from openpyxl import Workbook
    from openpyxl.styles import (
        PatternFill, Font, Alignment, Border, Side, numbers
    )
    from openpyxl.utils import get_column_letter
    from openpyxl.chart import BarChart, LineChart, Reference
    from openpyxl.chart.series import SeriesLabel
    from openpyxl.drawing.spreadsheet_drawing import SpreadsheetDrawing
    OPENPYXL_OK = True
except ImportError:
    OPENPYXL_OK = False
    print("[ОШИБКА] Библиотека openpyxl не установлена.")
    print("         Выполните: pip install openpyxl")
    exit(1)


def fill(hex_color: str) -> PatternFill:
    return PatternFill(fill_type="solid", fgColor=hex_color)


def font(bold=False, size=11, color=C_TEXT_DARK, italic=False) -> Font:
    return Font(bold=bold, size=size, color=color, italic=italic, name="Calibri")


def align(h="left", v="center", wrap=False) -> Alignment:
    return Alignment(horizontal=h, vertical=v, wrap_text=wrap)


def thin_border(top=True, bottom=True, left=True, right=True) -> Border:
    s = Side(style="thin", color=C_BORDER)
    n = Side(style=None)
    return Border(
        top    = s if top    else n,
        bottom = s if bottom else n,
        left   = s if left   else n,
        right  = s if right  else n,
    )


def medium_border_bottom() -> Border:
    return Border(bottom=Side(style="medium", color=C_NAVY))


def set_col_width(ws, col_letter: str, width: float):
    ws.column_dimensions[col_letter].width = width


def apply_header_row(ws, row: int, values: list, bg_color=C_NAVY, text_color=C_WHITE,
                     font_size=10, bold=True):
    """Записывает строку заголовка с заливкой."""
    for col_idx, val in enumerate(values, start=1):
        cell = ws.cell(row=row, column=col_idx, value=val)
        cell.fill      = fill(bg_color)
        cell.font      = font(bold=bold, size=font_size, color=text_color)
        cell.alignment = align(h="center", wrap=True)
        cell.border    = thin_border()


def apply_data_row(ws, row: int, values: list, bg_color=C_WHITE,
                   bold=False, number_format=None, h_align="right"):
    """Записывает строку данных."""
    for col_idx, val in enumerate(values, start=1):
        cell = ws.cell(row=row, column=col_idx, value=val)
        cell.fill      = fill(bg_color)
        cell.font      = font(bold=bold, size=10)
        cell.alignment = align(h=h_align if col_idx > 1 else "left")
        cell.border    = thin_border()
        if number_format and col_idx > 1:
            cell.number_format = number_format


# ─────────────────────────────────────────────────────────────
#  ВКЛАДКА «ДАШБОРД»
# ─────────────────────────────────────────────────────────────

def build_dashboard_sheet(wb: Workbook, well_stats: list[dict]):
    """Создаёт лист «Дашборд» с KPI-карточками, сводной таблицей и графиками."""
    print("[2/4] Создаю лист «Дашборд»")
    ws = wb.create_sheet("Дашборд")
    ws.sheet_view.showGridLines = False

    # ── Ширины колонок ─────────────────────────────────────
    col_widths = {
        "A": 3, "B": 20, "C": 16, "D": 16, "E": 14,
        "F": 14, "G": 14, "H": 14, "I": 14, "J": 14,
        "K": 14, "L": 14,
    }
    for col, w in col_widths.items():
        set_col_width(ws, col, w)

    ws.row_dimensions[1].height = 8   # верхний отступ

    # ── ШАПКА ─────────────────────────────────────────────
    ws.merge_cells("B2:L2")
    hdr = ws["B2"]
    hdr.value     = "ДАШБОРД МОНИТОРИНГА ГАЗОВЫХ СКВАЖИН — МЕСТОРОЖДЕНИЕ ЗАПАДНЫЙ АРАЛ (ТПП УСТЮРТ)"
    hdr.fill      = fill(C_NAVY)
    hdr.font      = font(bold=True, size=14, color=C_WHITE)
    hdr.alignment = align(h="center", v="center")
    ws.row_dimensions[2].height = 32

    ws.merge_cells("B3:L3")
    sub = ws["B3"]
    # Период из данных
    all_dates_from = [s["date_from"] for s in well_stats if s.get("date_from")]
    all_dates_to   = [s["date_to"]   for s in well_stats if s.get("date_to")]
    period_str = ""
    if all_dates_from and all_dates_to:
        period_str = f"Период: {min(all_dates_from)}  →  {max(all_dates_to)}"
    sub.value     = f"Автоматически сформировано  |  {period_str}  |  Скважин в работе: {len(well_stats)}"
    sub.fill      = fill(C_NAVY)
    sub.font      = font(size=10, color="A8C4E0", italic=True)
    sub.alignment = align(h="center", v="center")
    ws.row_dimensions[3].height = 18

    # ── KPI-КАРТОЧКИ (строки 5–9) ─────────────────────────
    # Считаем агрегаты по всему месторождению
    total_qg_field    = sum(s["total_qg"]  for s in well_stats)
    avg_daily_field   = sum(s["avg_qg"]    for s in well_stats)
    cnt_critical      = sum(1 for s in well_stats if s["status"] == "КРИТИЧНАЯ")
    cnt_attention     = sum(1 for s in well_stats if s["status"] == "ВНИМАНИЕ")
    cnt_stable        = sum(1 for s in well_stats if s["status"] == "СТАБИЛЬНА")
    avg_rtr_field     = (sum(s["avg_rtr"] for s in well_stats if s["avg_rtr"] > 0)
                         / max(1, sum(1 for s in well_stats if s["avg_rtr"] > 0)))

    kpi_cards = [
        ("B5:C9",  C_GREEN_BG, C_GREEN,  "📊 НАКОПЛЕННАЯ\nДОБЫЧА",
         f"{total_qg_field/1000:.2f} млн.м³",  "с начала периода"),
        ("D5:E9",  C_GREEN_BG, C_GREEN,  "⚡ СУМ.СУТ.ДЕБИТ",
         f"{avg_daily_field:.0f} тыс.м³/сут",  "суммарный по мест-ю"),
        ("F5:G9",  C_LIGHT_GRAY, C_NAVY, "🏭 СКВАЖИН\nВСЕГО",
         f"{len(well_stats)} шт.",             "активных скважин"),
        ("H5:I9",  C_RED_BG,  C_RED,    "⚠ ТРЕБУЮТ\nВНИМАНИЯ",
         f"{cnt_critical + cnt_attention} шт.", f"крит:{cnt_critical}  вним:{cnt_attention}"),
        ("J5:K9",  C_LIGHT_GRAY, C_NAVY, "📉 СР.РТР\nПО ПОЛЮ",
         f"{avg_rtr_field:.1f} атм",           "среднее трубное давл."),
    ]

    ws.row_dimensions[4].height = 6
    for merge_range, bg, accent, label, value_str, sub_str in kpi_cards:
        ws.merge_cells(merge_range)
        # Вычисляем строки/колонки из диапазона
        start_cell_ref = merge_range.split(":")[0]
        start_col = re.sub(r"\d", "", start_cell_ref)
        start_row = int(re.sub(r"\D", "", start_cell_ref))

        top_cell = ws[start_cell_ref]
        top_cell.fill      = fill(bg)
        top_cell.font      = Font(bold=True, size=11, color=accent, name="Calibri")
        top_cell.alignment = align(h="center", v="top", wrap=True)

        # Значение — рисуем через соседние строки (unmerge и re-write)
        ws.unmerge_cells(merge_range)
        end_cell_ref = merge_range.split(":")[1]
        end_col   = re.sub(r"\D", "", end_cell_ref)

        # Строка 1 — лейбл
        for r in range(start_row, start_row + 5):
            for col_l in [start_col, chr(ord(start_col) + 1)]:
                c = ws[f"{col_l}{r}"]
                c.fill   = fill(bg)
                c.border = thin_border()
        # Лейбл
        lbl_cell = ws[f"{start_col}{start_row}"]
        ws.merge_cells(f"{start_col}{start_row}:{chr(ord(start_col)+1)}{start_row+1}")
        ws[f"{start_col}{start_row}"].value     = label
        ws[f"{start_col}{start_row}"].fill      = fill(bg)
        ws[f"{start_col}{start_row}"].font      = Font(bold=True, size=9, color=accent, name="Calibri")
        ws[f"{start_col}{start_row}"].alignment = align(h="center", v="center", wrap=True)

        # Значение
        val_row = start_row + 2
        ws.merge_cells(f"{start_col}{val_row}:{chr(ord(start_col)+1)}{val_row+1}")
        ws[f"{start_col}{val_row}"].value     = value_str
        ws[f"{start_col}{val_row}"].fill      = fill(bg)
        ws[f"{start_col}{val_row}"].font      = Font(bold=True, size=13, color=accent, name="Calibri")
        ws[f"{start_col}{val_row}"].alignment = align(h="center", v="center", wrap=True)

        # Подпись
        sub_row = start_row + 4
        ws.merge_cells(f"{start_col}{sub_row}:{chr(ord(start_col)+1)}{sub_row}")
        ws[f"{start_col}{sub_row}"].value     = sub_str
        ws[f"{start_col}{sub_row}"].fill      = fill(bg)
        ws[f"{start_col}{sub_row}"].font      = Font(italic=True, size=8, color=C_TEXT_GRAY, name="Calibri")
        ws[f"{start_col}{sub_row}"].alignment = align(h="center", v="center")

    for r in range(5, 10):
        ws.row_dimensions[r].height = 18

    # ── РАЗДЕЛИТЕЛЬ ───────────────────────────────────────
    ws.row_dimensions[10].height = 12
    ws.merge_cells("B10:L10")
    sep = ws["B10"]
    sep.fill = fill(C_NAVY)

    # ── ЗАГОЛОВОК СВОДНОЙ ТАБЛИЦЫ ─────────────────────────
    ws.row_dimensions[11].height = 20
    ws.merge_cells("B11:L11")
    tbl_hdr = ws["B11"]
    tbl_hdr.value     = "СВОДНАЯ ТАБЛИЦА: ТЕХНОЛОГИЧЕСКИЕ ПАРАМЕТРЫ И ДОБЫЧА ПО СКВАЖИНАМ"
    tbl_hdr.fill      = fill(C_NAVY)
    tbl_hdr.font      = font(bold=True, size=11, color=C_WHITE)
    tbl_hdr.alignment = align(h="center", v="center")

    # ── ШАПКА СВОДНОЙ ТАБЛИЦЫ ─────────────────────────────
    ws.row_dimensions[12].height = 36
    headers_summary = [
        "Скважина", "Период работы", "Кол-во\nсуток",
        "Накопл.добыча,\nтыс.м³", "Ср.сут.дебит,\nтыс.м³/сут",
        "Ср.Ртр,\nатм", "Ср.Рзатр,\nатм", "Ср.Рлин,\nатм",
        "Аном.\nсуток", "Тренд\nдебита,%", "Статус",
    ]
    for col_idx, hdr_val in enumerate(headers_summary, start=2):
        c = ws.cell(row=12, column=col_idx, value=hdr_val)
        c.fill      = fill(C_NAVY)
        c.font      = font(bold=True, size=9, color=C_WHITE)
        c.alignment = align(h="center", v="center", wrap=True)
        c.border    = thin_border()

    # ── СТРОКИ ДАННЫХ СВОДНОЙ ТАБЛИЦЫ ─────────────────────
    row_idx = 13
    total_qg_sum = 0
    for i, s in enumerate(well_stats):
        bg = C_LIGHT_GRAY if i % 2 == 0 else C_WHITE
        trend_str = f"{s['trend_pct']:+.1f}%" if s.get("trend_pct") else "N/A"
        period_str = f"{s['date_from']} → {s['date_to']}" if s.get("date_from") else ""

        row_vals = [
            s["name"],
            period_str,
            s["days"],
            round(s["total_qg"], 1),
            round(s["avg_qg"], 1),
            round(s["avg_rtr"], 1),
            round(s["avg_rz"], 1) if s["avg_rz"] > 0 else "—",
            round(s["avg_rl"], 1),
            s["anom_cnt"],
            s.get("trend_pct", 0),
            s["status"],
        ]

        for col_idx, val in enumerate(row_vals, start=2):
            c = ws.cell(row=row_idx, column=col_idx, value=val)
            c.fill      = fill(bg)
            c.font      = font(size=9)
            c.alignment = align(h="left" if col_idx == 2 else "center", v="center")
            c.border    = thin_border()

            # Числовые форматы
            if col_idx == 5:   # Накопл.добыча
                c.number_format = '#,##0.0'
            elif col_idx in (6, 7):  # Дебит
                c.number_format = '#,##0.0'
            elif col_idx == 12:  # Тренд
                c.number_format = '+#,##0.0;-#,##0.0;0.0'

            # Цвет статуса
            if col_idx == 12:  # колонка Статус
                status_bg = {
                    "КРИТИЧНАЯ": C_RED_BG,
                    "ВНИМАНИЕ":  C_YELLOW_BG,
                    "СТАБИЛЬНА": C_GREEN_BG,
                }.get(s["status"], bg)
                c.fill = fill(status_bg)
                c.font = Font(
                    bold=True, size=9,
                    color=s.get("status_color", C_TEXT_DARK),
                    name="Calibri"
                )

            # Красим тренд
            if col_idx == 11 and isinstance(val, (int, float)):
                if val < -20:
                    c.font = Font(bold=True, size=9, color=C_RED,    name="Calibri")
                elif val < -8:
                    c.font = Font(bold=True, size=9, color=C_ORANGE, name="Calibri")
                elif val > 5:
                    c.font = Font(bold=True, size=9, color=C_GREEN,  name="Calibri")

        ws.row_dimensions[row_idx].height = 16
        total_qg_sum += s["total_qg"]
        row_idx += 1

    # ИТОГО строка
    ws.row_dimensions[row_idx].height = 18
    totals = [
        "ИТОГО МЕСТОРОЖДЕНИЕ", "", sum(s["days"] for s in well_stats),
        round(total_qg_sum, 1),
        round(sum(s["avg_qg"] for s in well_stats), 1),
        "—", "—", "—", "—", "—", "",
    ]
    for col_idx, val in enumerate(totals, start=2):
        c = ws.cell(row=row_idx, column=col_idx, value=val)
        c.fill      = fill(C_NAVY)
        c.font      = Font(bold=True, size=10, color=C_WHITE, name="Calibri")
        c.alignment = align(h="left" if col_idx == 2 else "center", v="center")
        c.border    = thin_border()
        if col_idx == 5:
            c.number_format = '#,##0.0'

    # ── ГРАФИКИ ───────────────────────────────────────────
    # Данные для графиков берём из листа «База данных»
    # Здесь создаём ссылки на него
    chart_start_row = row_idx + 3

    ws.row_dimensions[chart_start_row - 1].height = 20
    ws.merge_cells(f"B{chart_start_row - 1}:L{chart_start_row - 1}")
    gc = ws[f"B{chart_start_row - 1}"]
    gc.value     = "ГРАФИКИ ДИНАМИКИ: СУТОЧНЫЕ ПОКАЗАТЕЛИ ПО СКВАЖИНАМ"
    gc.fill      = fill(C_NAVY)
    gc.font      = font(bold=True, size=11, color=C_WHITE)
    gc.alignment = align(h="center", v="center")

    return ws, chart_start_row


# ─────────────────────────────────────────────────────────────
#  ВКЛАДКА «БАЗА ДАННЫХ»
# ─────────────────────────────────────────────────────────────

def build_database_sheet(wb: Workbook, well_stats: list[dict]) -> int:
    """
    Создаёт лист «База данных» — плоская таблица всех суточных записей.
    Возвращает количество записей (нужно для ссылок из графиков).
    """
    print("[3/4] Создаю лист «База данных»")
    ws = wb.create_sheet("База данных")
    ws.sheet_view.showGridLines = False

    # Ширины
    widths = {"A": 3, "B": 20, "C": 14, "D": 12, "E": 12,
              "F": 12, "G": 12, "H": 12, "I": 12, "J": 12,
              "K": 12, "L": 14}
    for col, w in widths.items():
        set_col_width(ws, col, w)

    # Заголовок
    ws.merge_cells("B1:L1")
    h = ws["B1"]
    h.value     = "БАЗА ДАННЫХ: СУТОЧНЫЕ ЗАМЕРЫ — МЕСТОРОЖДЕНИЕ ЗАПАДНЫЙ АРАЛ (ТПП УСТЮРТ)"
    h.fill      = fill(C_NAVY)
    h.font      = font(bold=True, size=12, color=C_WHITE)
    h.alignment = align(h="center", v="center")
    ws.row_dimensions[1].height = 28

    ws.merge_cells("B2:L2")
    info = ws["B2"]
    info.value     = ("Структура: каждая строка = 1 сутки для одной скважины. "
                      "Колонки фиксированы — используйте SUMIF/AVERAGEIF для агрегации по «Скважина».")
    info.fill      = fill(C_LIGHT_GRAY)
    info.font      = Font(italic=True, size=9, color=C_TEXT_GRAY, name="Calibri")
    info.alignment = align(h="left", v="center", wrap=True)
    ws.row_dimensions[2].height = 22

    # Шапка таблицы
    db_headers = [
        "Скважина", "Дата", "Ртр, атм", "Рзатр, атм", "Рлин, атм",
        "Тшл, °С", "Qг сут расч,\nтыс.м³/сут", "Qг сырой,\nтыс.м³",
        "Qг уч.учёта,\nтыс.м³", "Аном.флаг\n(1=да)", "Тренд скв",
    ]
    ws.row_dimensions[3].height = 32
    for col_idx, hv in enumerate(db_headers, start=2):
        c = ws.cell(row=3, column=col_idx, value=hv)
        c.fill      = fill(C_NAVY)
        c.font      = font(bold=True, size=9, color=C_WHITE)
        c.alignment = align(h="center", v="center", wrap=True)
        c.border    = thin_border()

    # Добавляем заморозку строк
    ws.freeze_panes = "C4"

    # Данные
    data_row = 4
    total_records = 0

    for s in well_stats:
        avg_qg = s["avg_qg"]
        for d in s["daily"]:
            bg = C_WHITE if data_row % 2 == 0 else C_LIGHT_GRAY
            anom_flag = 1 if (d["Qg_day"] and avg_qg > 0 and d["Qg_day"] < avg_qg * 0.60) else 0

            row_vals = [
                s["name"],
                d["date"],
                d["Rtr"]    if d["Rtr"]    else None,
                d["Rzatr"]  if d["Rzatr"]  else None,
                d["Rlin"]   if d["Rlin"]   else None,
                d["Tshl"]   if d["Tshl"]   else None,
                d["Qg_day"] if d["Qg_day"] else None,
                d["Qg_raw"] if d["Qg_raw"] else None,
                d["Qg_uch"] if d["Qg_uch"] else None,
                anom_flag,
                s["status"],
            ]

            for col_idx, val in enumerate(row_vals, start=2):
                c = ws.cell(row=data_row, column=col_idx, value=val)
                c.fill      = fill(bg)
                c.font      = font(size=9)
                c.alignment = align(h="left" if col_idx == 2 else "right", v="center")
                c.border    = thin_border()

                # Числовые форматы
                if col_idx in (4, 5, 6):   # Ртр, Рзатр, Рлин
                    c.number_format = "0.0"
                elif col_idx in (7, 8, 9): # Дебиты
                    c.number_format = "#,##0.00"
                elif col_idx == 3:         # Дата
                    c.number_format = "YYYY-MM-DD"

                # Подсветка аномалий
                if col_idx == 11 and anom_flag == 1:
                    c.fill = fill(C_RED_BG)
                    c.font = Font(bold=True, size=9, color=C_RED, name="Calibri")

            ws.row_dimensions[data_row].height = 14
            data_row += 1
            total_records += 1

    print(f"     Записей в БД: {total_records}")

    # ── ФОРМУЛЫ SUMIF/AVERAGEIF ── автоматические строки итогов
    formula_start = data_row + 2
    ws.merge_cells(f"B{formula_start}:L{formula_start}")
    fh = ws[f"B{formula_start}"]
    fh.value     = "ФОРМУЛЫ ДЛЯ АВТОМАТИЧЕСКОГО РАСЧЁТА (SUMIF / AVERAGEIF) — редактируйте диапазон при добавлении данных"
    fh.fill      = fill(C_NAVY)
    fh.font      = font(bold=True, size=10, color=C_WHITE)
    fh.alignment = align(h="left", v="center")
    ws.row_dimensions[formula_start].height = 20

    formula_row = formula_start + 1
    ws.row_dimensions[formula_row].height = 18
    fml_headers = ["Скважина", "Накопл.добыча,\nтыс.м³ (SUMIF)",
                   "Ср.Ртр,атм\n(AVERAGEIF)", "Ср.Рзатр,атм\n(AVERAGEIF)",
                   "Ср.дебит,\nтыс.м³/сут (AVG)"]
    for col_idx, fh_val in enumerate(fml_headers, start=2):
        c = ws.cell(row=formula_row, column=col_idx, value=fh_val)
        c.fill      = fill("2C3E6B")
        c.font      = Font(bold=True, size=9, color=C_WHITE, name="Calibri")
        c.alignment = align(h="center", wrap=True)
        c.border    = thin_border()

    formula_row += 1
    data_range_well  = f"$B$4:$B${data_row - 1}"
    data_range_qg    = f"$G$4:$G${data_row - 1}"
    data_range_rtr   = f"$D$4:$D${data_row - 1}"
    data_range_rzatr = f"$E$4:$E${data_row - 1}"

    for s in well_stats:
        wname = s["name"]
        row_vals_fml = [
            wname,
            f'=SUMIF({data_range_well},B{formula_row},{data_range_qg})',
            f'=AVERAGEIF({data_range_well},B{formula_row},{data_range_rtr})',
            f'=AVERAGEIF({data_range_well},B{formula_row},{data_range_rzatr})',
            f'=AVERAGEIF({data_range_well},B{formula_row},{data_range_qg})',
        ]
        for col_idx, val in enumerate(row_vals_fml, start=2):
            c = ws.cell(row=formula_row, column=col_idx, value=val)
            c.fill      = fill(C_LIGHT_GRAY)
            c.font      = font(size=9)
            c.alignment = align(h="left" if col_idx == 2 else "right")
            c.border    = thin_border()
            if col_idx in (3, 4, 5, 6):
                c.number_format = "#,##0.0"
        ws.row_dimensions[formula_row].height = 14
        formula_row += 1

    return total_records


# ─────────────────────────────────────────────────────────────
#  ВКЛАДКА «ПОЧАСОВЫЕ»
# ─────────────────────────────────────────────────────────────

def build_hourly_sheet(wb: Workbook, all_hourly: list[dict]):
    """Создаёт лист «Почасовые» с сырыми почасовыми замерами."""
    print("[3/4] Создаю лист «Почасовые»")
    ws = wb.create_sheet("Почасовые")
    ws.sheet_view.showGridLines = False

    widths = {"A": 3, "B": 18, "C": 12, "D": 10, "E": 12,
              "F": 12, "G": 12, "H": 10, "I": 14, "J": 14}
    for col, w in widths.items():
        set_col_width(ws, col, w)

    ws.merge_cells("B1:J1")
    h = ws["B1"]
    h.value     = "ПОЧАСОВЫЕ ЗАМЕРЫ — ЗАПАДНЫЙ АРАЛ (первые 500 записей на скважину)"
    h.fill      = fill(C_NAVY)
    h.font      = font(bold=True, size=12, color=C_WHITE)
    h.alignment = align(h="center", v="center")
    ws.row_dimensions[1].height = 28

    hourly_headers = [
        "Скважина", "Дата", "Время", "Д-штуц,\nмм",
        "Ртр,\nатм", "Рзатр,\nатм", "Рлин,\nатм",
        "Тшл,\n°С", "Qг расч,\nтыс.м³", "Qг сырой,\nтыс.м³",
    ]
    ws.row_dimensions[2].height = 30
    for col_idx, hv in enumerate(hourly_headers, start=2):
        c = ws.cell(row=2, column=col_idx, value=hv)
        c.fill      = fill(C_NAVY)
        c.font      = font(bold=True, size=9, color=C_WHITE)
        c.alignment = align(h="center", v="center", wrap=True)
        c.border    = thin_border()

    ws.freeze_panes = "C3"

    # Ограничиваем по 500 записей на скважину
    from collections import defaultdict
    well_counts: dict = defaultdict(int)
    MAX_PER_WELL = 500

    data_row = 3
    for rec in all_hourly:
        wname = rec["well"]
        if well_counts[wname] >= MAX_PER_WELL:
            continue
        well_counts[wname] += 1

        bg = C_WHITE if data_row % 2 == 0 else C_LIGHT_GRAY
        row_vals = [
            rec["well"], rec["date"], rec["time"],
            rec["D_sht"], rec["Rtr"], rec["Rzatr"],
            rec["Rlin"],  rec["Tshl"], rec["Qg_calc"], rec["Qg_raw"],
        ]
        for col_idx, val in enumerate(row_vals, start=2):
            c = ws.cell(row=data_row, column=col_idx, value=val)
            c.fill      = fill(bg)
            c.font      = font(size=8)
            c.alignment = align(h="left" if col_idx == 2 else "right", v="center")
            c.border    = thin_border()
            if col_idx in (6, 7, 8):
                c.number_format = "0.0"
            elif col_idx in (9, 10):
                c.number_format = "#,##0.00"

        ws.row_dimensions[data_row].height = 13
        data_row += 1

    print(f"     Почасовых записей выгружено: {data_row - 3}")


# ─────────────────────────────────────────────────────────────
#  ДОБАВЛЕНИЕ ГРАФИКОВ НА ДАШБОРД
# ─────────────────────────────────────────────────────────────

def add_charts_to_dashboard(wb: Workbook, well_stats: list[dict], chart_start_row: int):
    """
    Добавляет три графика на лист «Дашборд»:
      1. Столбчатая диаграмма накопленной добычи по скважинам
      2. Столбчатая диаграмма среднего дебита по скважинам
      3. Линейная диаграмма давлений Ртр и Рзатр по скважинам
    Данные берутся из листа «Дашборд» — из сводной таблицы (строки 13..13+N).
    """
    ws = wb["Дашборд"]
    db = wb["База данных"]

    n = len(well_stats)

    # Строки сводной таблицы — 13 .. 13+n-1
    # Колонка B (2) = имя, E(5) = накопл.добыча, F(6) = ср.дебит, G(7)=Ртр, H(8)=Рзатр

    summary_data_start = 13
    summary_data_end   = 13 + n - 1

    # ── Диаграмма 1: Накопленная добыча (столбчатая) ─────
    bar1 = BarChart()
    bar1.type       = "col"
    bar1.grouping   = "clustered"
    bar1.title      = "Накопленная добыча газа по скважинам, тыс.м³"
    bar1.y_axis.title = "Добыча, тыс.м³"
    bar1.x_axis.title = "Скважина"
    bar1.style      = 10
    bar1.width      = 22
    bar1.height     = 14

    # Данные — колонка E (5-я), строки 13..end
    data1 = Reference(ws,
                      min_col=5, max_col=5,
                      min_row=summary_data_start,
                      max_row=summary_data_end)
    cats1 = Reference(ws,
                      min_col=2, max_col=2,
                      min_row=summary_data_start,
                      max_row=summary_data_end)
    bar1.add_data(data1, titles_from_data=False)
    bar1.set_categories(cats1)
    bar1.series[0].title       = SeriesLabel(v="Накопл.добыча, тыс.м³")
    bar1.series[0].graphicalProperties.solidFill = C_NAVY
    bar1.series[0].graphicalProperties.line.solidFill = C_NAVY

    ws.add_chart(bar1, f"B{chart_start_row}")

    # ── Диаграмма 2: Средний суточный дебит (столбчатая) ─
    bar2 = BarChart()
    bar2.type       = "col"
    bar2.grouping   = "clustered"
    bar2.title      = "Средний суточный дебит газа, тыс.м³/сут"
    bar2.y_axis.title = "Дебит, тыс.м³/сут"
    bar2.x_axis.title = "Скважина"
    bar2.style      = 10
    bar2.width      = 22
    bar2.height     = 14

    data2 = Reference(ws,
                      min_col=6, max_col=6,
                      min_row=summary_data_start,
                      max_row=summary_data_end)
    cats2 = Reference(ws,
                      min_col=2, max_col=2,
                      min_row=summary_data_start,
                      max_row=summary_data_end)
    bar2.add_data(data2, titles_from_data=False)
    bar2.set_categories(cats2)
    bar2.series[0].title = SeriesLabel(v="Ср.дебит, тыс.м³/сут")
    bar2.series[0].graphicalProperties.solidFill = "4A7C59"
    bar2.series[0].graphicalProperties.line.solidFill = "4A7C59"

    ws.add_chart(bar2, f"G{chart_start_row}")

    # ── Диаграмма 3: Давления Ртр и Рзатр (линейная) ─────
    line3 = LineChart()
    line3.title      = "Средние давления по скважинам, атм"
    line3.y_axis.title = "Давление, атм"
    line3.x_axis.title = "Скважина"
    line3.style      = 10
    line3.width      = 22
    line3.height     = 14

    data_rtr = Reference(ws,
                         min_col=7, max_col=7,
                         min_row=summary_data_start,
                         max_row=summary_data_end)
    data_rz  = Reference(ws,
                         min_col=8, max_col=8,
                         min_row=summary_data_start,
                         max_row=summary_data_end)
    cats3 = Reference(ws,
                      min_col=2, max_col=2,
                      min_row=summary_data_start,
                      max_row=summary_data_end)

    line3.add_data(data_rtr, titles_from_data=False)
    line3.add_data(data_rz,  titles_from_data=False)
    line3.set_categories(cats3)
    line3.series[0].title = SeriesLabel(v="Ртр, атм")
    line3.series[0].graphicalProperties.line.solidFill = C_NAVY
    line3.series[0].graphicalProperties.line.width = 20000
    if len(line3.series) > 1:
        line3.series[1].title = SeriesLabel(v="Рзатр, атм")
        line3.series[1].graphicalProperties.line.solidFill = C_GREEN
        line3.series[1].graphicalProperties.line.width = 20000

    ws.add_chart(line3, f"B{chart_start_row + 22}")


# ─────────────────────────────────────────────────────────────
#  ДОБАВЛЕНИЕ ЛИСТА «ИНСТРУКЦИЯ»
# ─────────────────────────────────────────────────────────────

def build_instruction_sheet(wb: Workbook):
    """Создаёт лист с кратким описанием дашборда."""
    ws = wb.create_sheet("Инструкция")
    ws.sheet_view.showGridLines = False
    set_col_width(ws, "A", 3)
    set_col_width(ws, "B", 90)
    ws.column_dimensions["B"].width = 90

    lines = [
        ("ДАШБОРД ГАЗОВЫХ СКВАЖИН — ЗАПАДНЫЙ АРАЛ (ТПП УСТЮРТ)", True, 14, C_NAVY, C_WHITE),
        ("", False, 10, C_TEXT_DARK, C_WHITE),
        ("СТРУКТУРА КНИГИ", True, 12, "2C3E6B", C_WHITE),
        ("  📊  Дашборд         — KPI-карточки месторождения, сводная таблица по скважинам, три диаграммы.", False, 10, C_TEXT_DARK, C_LIGHT_GRAY),
        ("  🗄️  База данных      — Плоская таблица суточных данных всех скважин. Используйте фильтры (Ctrl+Shift+L).", False, 10, C_TEXT_DARK, C_WHITE),
        ("  ⏱️  Почасовые        — Сырые почасовые замеры (до 500 строк на скважину).", False, 10, C_TEXT_DARK, C_LIGHT_GRAY),
        ("", False, 10, C_TEXT_DARK, C_WHITE),
        ("КАК ОБНОВИТЬ ДАННЫЕ", True, 12, "2C3E6B", C_WHITE),
        ("  1. Запустите скрипт generate_dashboard.py повторно — он полностью перегенерирует файл.", False, 10, C_TEXT_DARK, C_LIGHT_GRAY),
        ("  2. Для ручного добавления строк: добавьте записи в «База данных» — формулы SUMIF пересчитаются автоматически.", False, 10, C_TEXT_DARK, C_WHITE),
        ("", False, 10, C_TEXT_DARK, C_LIGHT_GRAY),
        ("КЛЮЧЕВЫЕ ФОРМУЛЫ В ЛИСТЕ «БАЗА ДАННЫХ»", True, 12, "2C3E6B", C_WHITE),
        ("  =SUMIF($B:$B, «Имя скважины», $G:$G)        → накопленная добыча скважины, тыс.м³", False, 10, C_TEXT_DARK, C_LIGHT_GRAY),
        ("  =AVERAGEIF($B:$B, «Имя скважины», $D:$D)    → среднее Ртр скважины, атм", False, 10, C_TEXT_DARK, C_WHITE),
        ("  =AVERAGEIF($B:$B, «Имя скважины», $G:$G)    → средний суточный дебит, тыс.м³/сут", False, 10, C_TEXT_DARK, C_LIGHT_GRAY),
        ("  =COUNTIF($J:$J, 1)                           → количество аномальных суток (дебит < 60% от среднего)", False, 10, C_TEXT_DARK, C_WHITE),
        ("", False, 10, C_TEXT_DARK, C_WHITE),
        ("ЛЕГЕНДА СТАТУСОВ", True, 12, "2C3E6B", C_WHITE),
        ("  ✅ СТАБИЛЬНА  — аномальных суток ≤5 и тренд дебита > −15%", False, 10, C_GREEN,     C_GREEN_BG),
        ("  ⚠️ ВНИМАНИЕ   — аномальных суток 6–20 или тренд дебита от −40% до −15%", False, 10, C_ORANGE,    C_YELLOW_BG),
        ("  🔴 КРИТИЧНАЯ  — аномальных суток >20 или тренд дебита < −40%", False, 10, C_RED,      C_RED_BG),
        ("", False, 10, C_TEXT_DARK, C_WHITE),
        ("Аномальный день: суточный дебит < 60% от среднего дебита скважины за весь период.", False, 9, C_TEXT_GRAY, C_WHITE),
        ("Тренд: сравнение среднего дебита первых 30 суток vs последних 30 суток (в %).", False, 9, C_TEXT_GRAY, C_LIGHT_GRAY),
    ]

    for row_idx, (text, bold, size, fcolor, bgcol) in enumerate(lines, start=1):
        ws.merge_cells(f"B{row_idx}:B{row_idx}")
        c = ws.cell(row=row_idx, column=2, value=text)
        c.fill      = fill(bgcol)
        c.font      = Font(bold=bold, size=size, color=fcolor, name="Calibri")
        c.alignment = align(h="left", v="center", wrap=True)
        ws.row_dimensions[row_idx].height = 20 if bold else 16


# ─────────────────────────────────────────────────────────────
#  MAIN
# ─────────────────────────────────────────────────────────────

def main():
    print("=" * 60)
    print("  ГЕНЕРАТОР ДАШБОРДА — ЗАПАДНЫЙ АРАЛ (ТПП Устюрт)")
    print("=" * 60)

    # Ищем входной файл
    input_path = Path(INPUT_FILE)
    if not input_path.exists():
        # Попробуем найти в текущей директории
        candidates = list(Path(".").glob("*.xlsx"))
        if candidates:
            input_path = candidates[0]
            print(f"[INFO] Используется файл: {input_path}")
        else:
            print(f"[ОШИБКА] Файл не найден: {INPUT_FILE}")
            return

    # 1. Загрузка данных
    well_stats, all_hourly = load_all_wells(str(input_path))
    if not well_stats:
        print("[ОШИБКА] Данные не найдены.")
        return

    # 2. Создание книги
    wb = Workbook()
    # Удаляем лист по умолчанию
    if "Sheet" in wb.sheetnames:
        del wb["Sheet"]

    # 3. Листы
    ws_dash, chart_start_row = build_dashboard_sheet(wb, well_stats)
    build_database_sheet(wb, well_stats)
    build_hourly_sheet(wb, all_hourly)
    build_instruction_sheet(wb)

    # 4. Графики на дашборд
    print("[4/4] Добавляю графики")
    add_charts_to_dashboard(wb, well_stats, chart_start_row)

    # 5. Порядок вкладок: Дашборд первым
    wb.active = wb["Дашборд"]

    # 6. Сохранение
    output_path = Path(OUTPUT_FILE)
    wb.save(str(output_path))
    print(f"\n{'='*60}")
    print(f"  ✅ ГОТОВО! Файл сохранён: {output_path.resolve()}")
    print(f"{'='*60}")
    print(f"\n  Скважин обработано : {len(well_stats)}")
    total = sum(s['total_qg'] for s in well_stats)
    print(f"  Накопленная добыча : {total/1000:.2f} млн.м³")
    critical = [s['name'] for s in well_stats if s['status'] == 'КРИТИЧНАЯ']
    attention = [s['name'] for s in well_stats if s['status'] == 'ВНИМАНИЕ']
    if critical:
        print(f"  🔴 КРИТИЧНЫЕ скв.  : {', '.join(critical)}")
    if attention:
        print(f"  ⚠️  ВНИМАНИЕ скв.   : {', '.join(attention)}")
    print()


if __name__ == "__main__":
    main()
