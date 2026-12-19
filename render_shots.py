# -*- coding: utf-8 -*-
"""Перерендер скриншотов листов для PDF-инструкции.

CopyPicture в этой сессии игнорирует зум (окно не на переднем плане), поэтому
2-кратное разрешение получается честно: временная копия файла с удвоенными
ширинами колонок, высотами строк и кеглями шрифтов — снимок при 100% даёт
нативные 2x-пиксели без интерполяции.

Запуск: python render_shots.py, затем python build_instruction_pdf.py.
"""
import os
import tempfile

import openpyxl
import win32com.client as win32
from openpyxl.styles import Font
from PIL import Image, ImageGrab

HERE = os.path.dirname(os.path.abspath(__file__))
SRC = os.path.join(HERE, "Собранная смета", "АвтоСмета_Pro.xlsx")
SHOTS = os.path.join(HERE, "Инструкция пользователя", "Скриншоты")
TMP_XLSX = os.path.join(tempfile.gettempdir(), "render_shots_2x.xlsx")
os.makedirs(SHOTS, exist_ok=True)

# (лист, диапазон, имя файла) — куски листов, которые показывает инструкция
SPECS = [
    ("Настройки", "A1:B17", "01_Настройки.png"),
    ("КОНВЕРТАТОР", "A1:O25", "02_Конвертатор.png"),
    ("ПРАЙС", "B1:N27", "03_Прайс_Материалы.png"),    # титул 4, шапка 5, данные 6–27
    ("ПРАЙС", "B34:O53", "04_Прайс_Фурнитура_и_Услуги.png"),   # титул 34, шапка 35, данные 36–53
    ("СМЕТА", "A1:M20", "05_Смета_Позиции.png"),
    # Итоги СМЕТЫ: титул 56 … ИТОГО 68, рамка до 69
    ("СМЕТА", "A56:M69", "06_Смета_Итоги.png"),
    ("КП", "A1:J35", "07_Коммерческое_предложение.png"),
]


def doubled_copy():
    wb = openpyxl.load_workbook(SRC)
    for ws in wb.worksheets:
        for letter, dim in list(ws.column_dimensions.items()):
            if dim.width:
                dim.width = dim.width * 2
        for r, dim in list(ws.row_dimensions.items()):
            if dim.height:
                dim.height = dim.height * 2
        ws.sheet_format.defaultRowHeight = 30
        ws.sheet_format.defaultColWidth = 16.86
        for row in ws.iter_rows():
            for cell in row:
                f = cell.font
                size = (f.size if f is not None and f.size else 11) * 2
                if f is None or f.size != size:
                    cell.font = Font(name=(f.name if f else None), size=size,
                                     bold=(f.bold if f else None),
                                     italic=(f.italic if f else None),
                                     color=(f.color if f else None))
    wb.save(TMP_XLSX)


doubled_copy()
xl = win32.Dispatch("Excel.Application")
xl.Visible = False
xl.DisplayAlerts = False
try:
    wb = xl.Workbooks.Open(TMP_XLSX)
    for sheet, rng, name in SPECS:
        ws = wb.Worksheets(sheet)
        ws.Activate()
        ws.Range(rng).CopyPicture(Appearance=1, Format=2)   # xlScreen, xlBitmap
        img = ImageGrab.grabclipboard()
        if not isinstance(img, Image.Image):
            raise RuntimeError(f"{name}: в буфере обмена нет растрового изображения")
        path = os.path.join(SHOTS, name)
        img.save(path)
        print("рендер:", name, img.size, os.path.getsize(path))
    wb.Close(False)
finally:
    xl.Quit()
    if os.path.exists(TMP_XLSX):
        os.remove(TMP_XLSX)