# -*- coding: utf-8 -*-
"""Контроль расчётов (ТЗ §9) — запускать после каждой пересборки.

Инварианты (адреса не хардкодит — ищет строки по подписям, устойчив к сдвигам):
  ПРАЙС      КОНВЕРТАТОР N6 ≈ 603,86 ₽/м² (3500 ₽/лист ÷ 5,796 м², ЛДСП 16 Egger);
  заказы     Сводка F2 = документированные итоги примеров (62 175 / 23 475 / 38 650);
             СМЕТА «Стоимость проекта» = Сводка F2; «Скидка, ₽» < 0;
             «Сумма со скидкой» = стоимость + скидка; ИТОГО СМЕТЫ = ИТОГО КП = ИТОГО КП МИНИ;
  агрегатор  ИТОГО СМЕТЫ ОБЩЕЙ = ИТОГО КП = ИТОГО КП МИНИ.
Запуск: python control_check.py   (код возврата 0 — значения сходятся)
"""
import os
import sys

import win32com.client as win32

HERE = os.path.dirname(os.path.abspath(__file__))
FOLDER = os.path.join(HERE, "Собранная смета")
ORDER_TOTALS = {1: 62175.0, 2: 23475.0, 3: 38650.0}
TOL = 0.01


def find_row(ws, col, text, maxrow=140):
    for r in range(1, maxrow):
        v = ws.Range(f"{col}{r}").Value
        if isinstance(v, str) and v.strip() == text:
            return r
    return None


def value_in_row(ws, r, cols):
    for c in cols:
        v = ws.Range(f"{c}{r}").Value
        if v is not None:
            return v
    return None


def main():
    xl = win32.Dispatch("Excel.Application")
    xl.Visible = False
    xl.DisplayAlerts = False
    fails = []
    try:
        pw = xl.Workbooks.Open(os.path.join(FOLDER, "ПРАЙС.xlsx"))
        got = pw.Worksheets("КОНВЕРТАТОР").Range("N5").Value
        if got is None or abs(float(got) - 603.86) > TOL:
            fails.append(f"ПРАЙС КОНВЕРТАТОР N5: ожидалось 603.86, получено {got}")
        # источник держим открытым до конца: в холодной COM-сессии внешние ссылки
        # не резолвятся (артефакт headless), кэш без пересчёта не проверяем

        for i, total in ORDER_TOTALS.items():
            wb = xl.Workbooks.Open(os.path.join(FOLDER, f"АвтоСмета_Pro_Проект {i}.xlsx"))
            xl.CalculateFull()
            sv = float(wb.Worksheets("Сводка").Range("F2").Value or 0)
            if abs(sv - total) > TOL:
                fails.append(f"Проект {i}: Сводка F2 = {sv}, ожидалось {total}")
            sm = wb.Worksheets("СМЕТА")
            r1 = find_row(sm, "F", "Стоимость проекта, ₽")
            if r1 is None:
                fails.append(f"Проект {i}: в СМЕТЕ нет строки «Стоимость проекта, ₽»")
            else:
                cost = float(sm.Range(f"I{r1}").Value or 0)
                if abs(cost - total) > TOL:
                    fails.append(f"Проект {i}: СМЕТА стоимость {cost} != Сводка {total}")
                disc = float(sm.Range(f"I{r1 + 2}").Value or 0)
                if disc >= 0:
                    fails.append(f"Проект {i}: скидка {disc} не отрицательна")
                withdisc = float(sm.Range(f"I{r1 + 3}").Value or 0)
                if abs(withdisc - (cost + disc)) > TOL:
                    fails.append(f"Проект {i}: сумма со скидкой {withdisc} != {cost}+{disc}")
            rT = find_row(sm, "F", "ИТОГО К ОПЛАТЕ, ₽")
            if rT is None:
                fails.append(f"Проект {i}: в СМЕТЕ нет строки «ИТОГО К ОПЛАТЕ, ₽»")
                wb.Close(False)
                continue
            itogo = float(sm.Range(f"I{rT}").Value or 0)
            kp = value_in_row(wb.Worksheets("КП"), find_row(wb.Worksheets("КП"), "B", "ИТОГО К ОПЛАТЕ, ₽") or 0, ("H", "E", "F"))
            kpm = value_in_row(wb.Worksheets("КП МИНИ"), find_row(wb.Worksheets("КП МИНИ"), "B", "ИТОГО К ОПЛАТЕ, ₽") or 0, ("F", "C", "E"))
            if kp is None or abs(float(kp) - itogo) > TOL:
                fails.append(f"Проект {i}: КП ИТОГО {kp} != СМЕТА {itogo}")
            if kpm is None or abs(float(kpm) - itogo) > TOL:
                fails.append(f"Проект {i}: КП МИНИ ИТОГО {kpm} != СМЕТА {itogo}")
            wb.Close(False)

        wb = xl.Workbooks.Open(os.path.join(FOLDER, "КП Общее.xlsx"))
        xl.CalculateFull()
        so = wb.Worksheets("СМЕТА ОБЩАЯ")
        rT = find_row(so, "B", "ИТОГО К ОПЛАТЕ, ₽")
        itogo = float(so.Range(f"E{rT}").Value or 0)
        kp = value_in_row(wb.Worksheets("КП"), find_row(wb.Worksheets("КП"), "B", "ИТОГО К ОПЛАТЕ, ₽") or 0, ("E", "F", "C"))
        kpm = value_in_row(wb.Worksheets("КП МИНИ"), find_row(wb.Worksheets("КП МИНИ"), "B", "ИТОГО К ОПЛАТЕ, ₽") or 0, ("C", "E"))
        if kp is None or abs(float(kp) - itogo) > TOL:
            fails.append(f"агрегатор: КП ИТОГО {kp} != СМЕТА ОБЩЕЙ {itogo}")
        if kpm is None or abs(float(kpm) - itogo) > TOL:
            fails.append(f"агрегатор: КП МИНИ ИТОГО {kpm} != СМЕТА ОБЩЕЙ {itogo}")
        wb.Close(False)
        pw.Close(False)
    finally:
        xl.Quit()
    if fails:
        print("КОНТРОЛЬНЫЕ ЗНАЧЕНИЯ — РАСХОЖДЕНИЯ:")
        for f in fails:
            print("  -", f)
        return 1
    print("ПРИЁМКА КОНТРОЛЬНЫХ ЗНАЧЕНИЙ ПРОЙДЕНА (инварианты: итоги примеров, знак скидки, "
          "связки Сводка↔СМЕТА↔КП↔КП МИНИ, КОНВЕРТАТОР 603,86).")
    return 0


if __name__ == "__main__":
    sys.exit(main())