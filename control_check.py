# -*- coding: utf-8 -*-
"""Контрольные значения АвтоСмета_Pro.xlsx (ТЗ §9) — запускать после каждой пересборки.

Открывает книгу через Excel COM, полностью пересчитывает и сверяет:
  КОНВЕРТАТОР N6 = 603,86 ₽/м² (3500 ₽/лист ÷ 5,796 м² — ЛДСП 16 мм Egger)
  ПРАЙС       L6 = 850        (цена клиента той же плиты)
  ПРАЙС       I23 = 103,52 / L23 = 150  (ДВП 4 мм Белый)
  СМЕТА       I57 = 9 955 (мебель и фурнитура), I58 = 3 800 (услуги), I60 = 275,10 (скидка 2 %),
              I61 = 13 479,90 (со скидкой), I67 = 1 347,99 (монтаж), I68 = 21 850 (ИТОГО)
  КП          H67 = 21 850
  КП МИНИ     F3 = 13 755 (общая стоимость), F4 = −275,10 (скидка), F12 = 21 850 (ИТОГО)
Ожидаемые значения — для текущего каталога. При изменении каталога
или демо-строк СМЕТЫ (СМЕТА_ДЕМО.csv) обновить ЗДЕСЬ и в ТЗ §9 одновременно.
Запуск: python control_check.py   (код возврата 0 — значения сходятся)
"""
import os
import sys

import win32com.client as win32

HERE = os.path.dirname(os.path.abspath(__file__))
SRC = os.path.join(HERE, "АвтоСмета_Pro.xlsx")
TOL = 0.01  # допуск сверки

CHECKS = [
    ("КОНВЕРТАТОР", "N6", 603.86),
    ("ПРАЙС", "L6", 850.0),
    ("ПРАЙС", "I23", 103.52),
    ("ПРАЙС", "L23", 150.0),
    ("СМЕТА", "I57", 9955.0),
    ("СМЕТА", "I58", 3800.0),
    ("СМЕТА", "I60", 275.1),
    ("СМЕТА", "I61", 13479.9),
    ("СМЕТА", "I67", 1347.99),
    ("СМЕТА", "I68", 21850.0),
    ("КП", "H67", 21850.0),
    ("КП МИНИ", "F3", 13755.0),
    ("КП МИНИ", "F4", -275.1),
    ("КП МИНИ", "F12", 21850.0),
]


def main():
    xl = win32.Dispatch("Excel.Application")
    xl.Visible = False
    xl.DisplayAlerts = False
    fails = []
    try:
        wb = xl.Workbooks.Open(SRC)
        xl.CalculateFull()
        for sheet, addr, expected in CHECKS:
            got = wb.Worksheets(sheet).Range(addr).Value
            if got is None or abs(float(got) - expected) > TOL:
                fails.append(f"{sheet}!{addr}: ожидалось {expected}, получено {got}")
        wb.Close(False)
    finally:
        xl.Quit()
    if fails:
        print("КОНТРОЛЬНЫЕ ЗНАЧЕНИЯ — РАСХОЖДЕНИЯ:")
        for f in fails:
            print("  -", f)
        return 1
    print(f"ПРИЁМКА КОНТРОЛЬНЫХ ЗНАЧЕНИЙ ПРОЙДЕНА ({len(CHECKS)} ячеек, допуск {TOL}).")
    return 0


if __name__ == "__main__":
    sys.exit(main())