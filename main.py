# -*- coding: utf-8 -*-
"""
ИТЗ — Задача 10: Пересчёт нагрузки преподавателей после переноса обычной
нагрузки и обязательной преемственности магистров.

Опирается на:
  Задача 1  — загрузка трёх исходных файлов;
  Задача 2  — формирование сводного файла текущего года (Осень + Весна);
  Задача 10 — по каждому преподавателю: назначено часов, ставки, норма, недогруз;
  Задача 11 — норма 830 ч на 1 ставку;
  Задача 12 — недогруз = норма по ставке - фактически назначено.

Запуск:  python3 zadacha10.py
"""

import xlrd
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from collections import defaultdict
import warnings
warnings.filterwarnings("ignore")

# ---------------------------------------------------------------------------
# Пути к файлам
# ---------------------------------------------------------------------------
F_PRIOR  = "нагрузка- вар2-ТиСАПРМП-2023-2024.xlsx"  # прошлый год
F_AUTUMN = "Список 15вар - осень.xls"               # текущий год, осень
F_SPRING = "Список 15вар - весна.xls"               # текущий год, весна
OUT      = "Сводная_текущий_год_Задача10.xlsx"

NORMA_NA_STAVKU = 830.0  # Задача 11: норма часов на одну ставку


def n(s):
    """Нормализация текста: убираем лишние пробелы."""
    return " ".join(str(s).split()) if s is not None else ""


def to_float(v):
    try:
        return float(v)
    except (TypeError, ValueError):
        return 0.0


# Виды нагрузки, относящиеся к дипломам и руководству (блок добалансировки).
def is_diplom_ruk(vid):
    v = vid.lower()
    if "диплом" in v:
        return True
    if v.startswith("руководство") and "кафедр" not in v:  # магистрами/аспирантами/ВКР
        return True
    return False


# ===========================================================================
# ЗАДАЧА 1. Загрузка исходных файлов
# ===========================================================================

def load_prior():
    """
    Прошлый год.
      - Лист 'Сводная ставка': фактическая ставка преподавателя ('Сейчас'), по ФИО — основной источник.
      - Лист 'Нагрузка': ставка по приказу ('Приказ'), по табельному № — резервный источник.
    """
    wb = openpyxl.load_workbook(F_PRIOR, data_only=True)

    # --- фактическая ставка 'Сейчас' по ФИО ---
    wss = wb["Сводная ставка"]
    stavka_now_by_fio = {}
    for r in range(4, wss.max_row + 1):
        fio = n(wss.cell(r, 1).value)            # A: Названия строк (ФИО)
        if not fio or "итог" in fio.lower() or fio.startswith("э-"):
            continue
        p = wss.cell(r, 16).value                # P: 'Сейчас'
        if p is not None:
            stavka_now_by_fio[fio] = to_float(p)

    # --- ставка по приказу по табельному № (резерв) ---
    ws = wb["Нагрузка"]
    stavka_prikaz_by_tab = {}
    for r in range(2, ws.max_row + 1):
        fio = n(ws.cell(r, 9).value)
        if not fio:
            continue
        tab = n(ws.cell(r, 8).value)
        prikaz = ws.cell(r, 20).value            # T: 'Приказ'
        if prikaz is not None and tab:
            stavka_prikaz_by_tab[tab] = to_float(prikaz)

    return stavka_now_by_fio, stavka_prikaz_by_tab


def load_current(path, semester):
    """Текущий год (осень/весна): читаем строки нагрузки в список словарей."""
    wb = xlrd.open_workbook(path)
    sh = wb.sheet_by_index(0)
    hdr = [n(x) for x in sh.row_values(0)]
    col = {name: i for i, name in enumerate(hdr)}
    rows = []
    for r in range(1, sh.nrows):
        fio = n(sh.cell_value(r, col["ФИО"]))
        disc = n(sh.cell_value(r, col["Дисциплина"]))
        vid = n(sh.cell_value(r, col["Вид нагрузки"]))
        # пропускаем полностью пустые служебные строки
        if not fio and not disc and not vid:
            continue
        rows.append({
            "семестр": semester,
            "Дисциплина": disc,
            "Вид нагрузки": vid,
            "Группы": n(sh.cell_value(r, col["Группы"])),
            "Нагрузка": to_float(sh.cell_value(r, col["Нагрузка"])),
            "Поток": n(sh.cell_value(r, col["Поток"])),
            "Количества часов по УП": to_float(sh.cell_value(r, col["Количества часов по УП"])),
            "Табельный №": n(sh.cell_value(r, col["Табельный №"])),
            "ФИО": fio,
            "Должность": n(sh.cell_value(r, col["Должность"])),
        })
    return rows


# ===========================================================================
# ЗАДАЧА 2. Сводный файл текущего года = Осень + Весна (без изменения структуры)
# ===========================================================================

def build_svodnaya():
    autumn = load_current(F_AUTUMN, "осень")
    spring = load_current(F_SPRING, "весна")
    svod = autumn + spring  # целиком копируем обе части
    print(f"[Задача 2] Осень: {len(autumn)} строк, Весна: {len(spring)} строк, "
          f"сводная текущего года: {len(svod)} строк")
    return svod


# ===========================================================================
# ЗАДАЧИ 10-12. Пересчёт нагрузки по каждому преподавателю
# ===========================================================================

def recompute(svod, stavka_now_by_fio, stavka_prikaz_by_tab):
    """
    Для каждого преподавателя:
      - назначено часов (всего, обычная, дипломы/руководство)  -> Задача 10
      - ставки преподавателя                                   -> Задача 10
      - норма часов = 830 * ставки                             -> Задача 11
      - недогруз = норма - назначено                           -> Задача 12
    Ставка: фактическая 'Сейчас' по ФИО, при отсутствии — 'Приказ' по табельному №.
    """
    agg = defaultdict(lambda: {"tab": "", "post": "", "all": 0.0,
                               "regular": 0.0, "dipl": 0.0})
    for row in svod:
        fio = row["ФИО"]
        if not fio:
            continue
        a = agg[fio]
        if row["Табельный №"]:
            a["tab"] = row["Табельный №"]
        if row["Должность"]:
            a["post"] = row["Должность"]
        h = row["Нагрузка"]
        a["all"] += h
        if is_diplom_ruk(row["Вид нагрузки"]):
            a["dipl"] += h
        else:
            a["regular"] += h

    result = []
    for fio, a in agg.items():
        # ставка: фактическая 'Сейчас' по ФИО, иначе 'Приказ' по табельному №
        stv = stavka_now_by_fio.get(fio)
        if stv is None:
            stv = stavka_prikaz_by_tab.get(a["tab"])
        norma = (NORMA_NA_STAVKU * stv) if stv is not None else None
        assigned = round(a["all"], 2)
        if norma is not None:
            diff = round(norma - assigned, 2)
            nedogruz = diff if diff > 0 else 0.0
            peregruz = -diff if diff < 0 else 0.0
            if nedogruz > 0:
                status = "недогруз — участвует в добалансировке"
            elif peregruz > 0:
                status = "перегруз"
            else:
                status = "норма набрана"
        else:
            nedogruz = peregruz = None
            status = "ставка не указана (нет в приказе прошлого года)"
        result.append({
            "ФИО": fio,
            "Табельный №": a["tab"],
            "Должность": a["post"],
            "Назначено часов (всего)": assigned,
            "  в т.ч. обычная нагрузка": round(a["regular"], 2),
            "  в т.ч. дипломы/руководство": round(a["dipl"], 2),
            "Ставки (факт.)": stv if stv is not None else "",
            "Норма часов (830×ставка)": round(norma, 2) if norma is not None else "",
            "Недогруз до ставки": nedogruz if nedogruz is not None else "",
            "Перегруз": peregruz if peregruz is not None else "",
            "Статус": status,
        })
    result.sort(key=lambda x: x["ФИО"])
    return result


# ===========================================================================
# Сохранение результата
# ===========================================================================

def save(svod, table):
    wb = openpyxl.Workbook()

    # --- Лист 1: Сводная текущего года (Задача 2) ---
    ws1 = wb.active
    ws1.title = "Сводная текущий год"
    cols1 = ["семестр", "Дисциплина", "Вид нагрузки", "Группы", "Нагрузка",
             "Поток", "Количества часов по УП", "Табельный №", "ФИО", "Должность"]
    ws1.append(cols1)
    for row in svod:
        ws1.append([row[c] for c in cols1])

    # --- Лист 2: Пересчёт нагрузки (Задачи 10-12) ---
    ws2 = wb.create_sheet("Пересчёт нагрузки (З.10)")
    cols2 = list(table[0].keys())
    ws2.append(cols2)
    for row in table:
        ws2.append([row[c] for c in cols2])

    # Оформление заголовков
    head_fill = PatternFill("solid", fgColor="1F4E78")
    head_font = Font(bold=True, color="FFFFFF")
    thin = Side(style="thin", color="BFBFBF")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    for ws in (ws1, ws2):
        for cell in ws[1]:
            cell.fill = head_fill
            cell.font = head_font
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            cell.border = border
        ws.freeze_panes = "A2"
    # ширины для листа пересчёта
    widths = [34, 12, 18, 22, 24, 28, 14, 22, 18, 12, 42]
    for i, w in enumerate(widths, start=1):
        ws2.column_dimensions[openpyxl.utils.get_column_letter(i)].width = w
    # подсветка недогруза
    warn = PatternFill("solid", fgColor="FCE4D6")
    nd_col = cols2.index("Недогруз до ставки") + 1
    for r in range(2, ws2.max_row + 1):
        v = ws2.cell(r, nd_col).value
        if isinstance(v, (int, float)) and v > 0:
            for c in range(1, len(cols2) + 1):
                ws2.cell(r, c).fill = warn

    wb.save(OUT)
    return OUT


# ===========================================================================
# main
# ===========================================================================

def main():
    print("[Задача 1] Загрузка исходных файлов…")
    stavka_now_by_fio, stavka_prikaz_by_tab = load_prior()
    print(f"           Прошлый год: фактических ставок ('Сейчас') — {len(stavka_now_by_fio)}, "
          f"ставок по приказу — {len(stavka_prikaz_by_tab)}")

    svod = build_svodnaya()

    print("[Задачи 10-12] Пересчёт нагрузки по преподавателям…")
    table = recompute(svod, stavka_now_by_fio, stavka_prikaz_by_tab)

    # сводная статистика
    n_under = sum(1 for t in table if isinstance(t["Недогруз до ставки"], (int, float)) and t["Недогруз до ставки"] > 0)
    n_norm = sum(1 for t in table if t["Статус"] == "норма набрана")
    n_over = sum(1 for t in table if isinstance(t["Перегруз"], (int, float)) and t["Перегруз"] > 0)
    n_nost = sum(1 for t in table if "ставка не указана" in t["Статус"])
    total_h = sum(t["Назначено часов (всего)"] for t in table)
    print(f"           Преподавателей: {len(table)} | недогруз: {n_under} | "
          f"норма: {n_norm} | перегруз: {n_over} | без ставки: {n_nost}")
    print(f"           Всего назначено часов: {round(total_h,1)}")

    path = save(svod, table)
    print(f"[Готово] Файл сохранён: {path}")
    return table


if __name__ == "__main__":
    main()