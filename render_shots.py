# -*- coding: utf-8 -*-
"""Перерендер скриншотов листов для PDF-инструкции.

CopyPicture в этой сессии игнорирует зум (окно не на переднем плане), поэтому
2-кратное разрешение получается геометрией: в памяти открытой книги удваиваются
ширины колонок, высоты строк и кегли шрифтов снимка — и Close(SaveChanges=False):
оригиналы не изменяются и на диск ничего не пишется.

ВАЖНО: временная копия через openpyxl для файлов заказов НЕГОДА — round-trip
openpyxl ломает книги с внешними ссылками (ВНЕ_* имена → ПРАЙС): файл перестаёт
открываться в Excel («Метод Open завершён неверно», проверено 20.12.2026).
Поэтому вся удвоительная механика — только через COM.

Кадры берутся из ТЕКУЩИХ файлов системы (правило ТЗ §15.2): ПРАЙС.xlsx, заказ-
пример (данные демо-заказа), агрегатор «КП Общее».

Запуск: python render_shots.py, затем python build_instruction_pdf.py.
"""
import os
import re

import win32com.client as win32
from PIL import Image, ImageGrab

HERE = os.path.dirname(os.path.abspath(__file__))
FOLDER = os.path.join(HERE, "Собранная смета")
SHOTS = os.path.join(HERE, "Инструкция пользователя", "Скриншоты")
os.makedirs(SHOTS, exist_ok=True)

# Источник → кадры (лист, диапазон, имя файла). Имена — как в md-инструкции.
SOURCES = [
    (os.path.join(FOLDER, "ПРАЙС.xlsx"), [
        ("Настройки", "A1:D28", "01_Настройки.png"),
        ("КОНВЕРТАТОР", "A1:O25", "02_Конвертатор.png"),
        ("МАТЕРИАЛЫ", "B1:N27", "03_Материалы.png"),      # титул 4, шапка 5, данные 6–27
        ("ФУРНИТУРА", "B1:O27", "04_Фурнитура.png"),
    ]),
    (os.path.join(FOLDER, "АвтоСмета_Pro_Проект 1.xlsx"), [
        ("СМЕТА", "A1:M20", "06_Смета_Позиции.png"),
        ("СМЕТА", "A56:M71", "07_Смета_Итоги.png"),       # итоги: титул 57 … ИТОГО 68, примечание 71
        ("КП", "A1:J36", "08_КП.png"),                    # шапка компании — 4 строки + клиент/дата
        ("КП МИНИ", "A1:H17", "09_КП_МИНИ.png"),
    ]),
    (os.path.join(FOLDER, "КП Общее.xlsx"), [
        ("СМЕТА ОБЩАЯ", "A1:G36", "10_Смета_общая.png"),
    ]),
]

RNG = re.compile(r"([A-Z]+)(\d+):([A-Z]+)(\d+)")


def col_to_num(s):
    n = 0
    for ch in s:
        n = n * 26 + (ord(ch) - 64)
    return n


def num_to_col(n):
    s = ""
    while n:
        n, r = divmod(n - 1, 26)
        s = chr(65 + r) + s
    return s


def double_geometry(ws, r1, r2, c1, c2):
    """Удвоить ширины колонок и высоты строк диапазона (один раз на лист —
    по объединению всех кадров листа, иначе кадры одного листа удвоились бы дважды)."""
    for c in range(col_to_num(c1), col_to_num(c2) + 1):
        ws.Columns(c).ColumnWidth *= 2
    for r in range(r1, r2 + 1):
        ws.Rows(r).RowHeight *= 2


def sheet_union(specs, sheet):
    """Объединение диапазонов кадров одного листа → (r1, r2, c1, c2)."""
    r1 = r2 = None
    c1 = c2 = None
    for sh, rng, _ in specs:
        if sh != sheet:
            continue
        a, b, c, d = RNG.match(rng).groups()
        r1 = int(b) if r1 is None else min(r1, int(b))
        r2 = int(d) if r2 is None else max(r2, int(d))
        c1 = col_to_num(a) if c1 is None else min(c1, col_to_num(a))
        c2 = col_to_num(c) if c2 is None else max(c2, col_to_num(c))
    return r1, r2, c1, c2


def double_fonts(ws, rng):
    """Удвоить кегли шрифтов ячеек диапазона (сохраняя иерархию размеров)."""
    for row in ws.Range(rng).Rows:
        for cell in row.Cells:
            sz = cell.Font.Size
            if sz:
                cell.Font.Size = sz * 2


xl = win32.DispatchEx("Excel.Application")
xl.Visible = False
xl.DisplayAlerts = False
xl.AskToUpdateLinks = False
try:
    for src, specs in SOURCES:
        wb = xl.Workbooks.Open(src)          # оригинал; правки — только в памяти
        geo_done = set()
        for sheet, rng, name in specs:
            ws = wb.Worksheets(sheet)
            ws.Activate()
            if sheet not in geo_done:        # геометрия — один раз на лист по объединению кадров
                r1, r2, c1, c2 = sheet_union(specs, sheet)
                double_geometry(ws, r1, r2, num_to_col(c1), num_to_col(c2))
                geo_done.add(sheet)
            double_fonts(ws, rng)
            ws.Range(rng).CopyPicture(Appearance=1, Format=2)   # xlScreen, xlBitmap
            img = ImageGrab.grabclipboard()
            if not isinstance(img, Image.Image):
                raise RuntimeError(f"{name}: в буфере обмена нет растрового изображения")
            path = os.path.join(SHOTS, name)
            img.save(path)
            print("рендер:", name, img.size, os.path.getsize(path), flush=True)
        wb.Close(SaveChanges=False)          # оригиналы не трогаем
finally:
    xl.Quit()
print("ГОТОВО")
