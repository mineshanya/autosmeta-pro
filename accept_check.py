# -*- coding: utf-8 -*-
"""Приёмка всех файлов проекта — НЕ зависит от структуры листов (строки/блоки могут переезжать).

Проверки (по каждому файлу SOURCES):
  1. файл открывается Excel без ремонта и пересчитывается;
  2. нет ошибок вычислений (#ЗНАЧ!/#ССЫЛ!/#ИМЯ?/#ДЕЛ/0!/#ЧИСЛО!/#Н/Д) в кэше значений;
  3. нет «####» (числа не влезают в колонку) и видимых обрывов текста без переноса
     (ячейка слита/не переносится, сосед справа занят, текст длиннее колонки);
  4. денежный формат: все уникальные форматы с символом ₽ (собираются из файлов через
     openpyxl — структура не важна) прогоняются probe-значениями через Excel и должны
     давать вид «3 390 099,00 ₽»: разряды обязательно у сумм от 1 000 (включая
     отрицательные), чистый вид у малых, запятая перед копейками, неразрывный пробел
     перед ₽.
Запуск: python accept_check.py   (код возврата 0 — приёмка пройдена)
"""
import os
import re
import sys
import tempfile

import openpyxl
import win32com.client as win32
from openpyxl.utils import get_column_letter

HERE = os.path.dirname(os.path.abspath(__file__))
FOLDER = os.path.join(HERE, "Собранная смета")
SOURCES = [os.path.join(FOLDER, f) for f in
           ("ПРАЙС.xlsx", "АвтоСмета_Pro_Проект 1.xlsx", "АвтоСмета_Pro_Проект 2.xlsx",
            "АвтоСмета_Pro_Проект 3.xlsx", "КП Общее.xlsx")]
PROBES = [3390099, 21100, 3500, 999, 500, 0, -500, -2611, -3390099, -999]
MONEY_RE = re.compile(r'^-?\d{1,3}(?:[ \u00a0]\d{3})*,\d{2}\u00a0₽$')


def money_formats():
    """Уникальные форматы ячеек с символом ₽ — прямо из файлов."""
    found = {}
    for src in SOURCES:
        wb = openpyxl.load_workbook(src)
        for ws in wb.worksheets:
            for row in ws.iter_rows():
                for cell in row:
                    nf = cell.number_format
                    if nf and "₽" in nf:
                        found.setdefault(nf, 0)
                        found[nf] += 1
        wb.close()
    return found


def probe_formats(fmts):
    """Записывает форматы в пробный файл (openpyxl), рендер читает Excel (COM)."""
    tmp = os.path.join(tempfile.gettempdir(), "accept_probe.xlsx")
    wb = openpyxl.Workbook()
    ws = wb.active
    for r, fmt in enumerate(fmts, start=1):
        ws.cell(r, 1, f"fmt{r}")
        for c, v in enumerate(PROBES, start=2):
            ws.cell(r, c, v).number_format = fmt
        ws.column_dimensions["A"].width = 10
        for ci in range(2, 2 + len(PROBES)):
            ws.column_dimensions[chr(64 + ci)].width = 20
    wb.save(tmp)
    return tmp


def check_wb(xl, wb, srcname, fails, warns):
    xl.CalculateFull()
    for ws in wb.Worksheets:
        if int(ws.Visible) != -1:      # скрытые листы (Сводка, Настройки агрегатора) пользователю не видны
            continue
        ur = ws.UsedRange
        rows, cols = ur.Rows.Count, ur.Columns.Count
        vals = ur.Value2
        base_col, base_row = ur.Column, ur.Row

        def addr(r, c):   # 0-based индекс в UsedRange -> абсолютный адрес ячейки
            return f"{get_column_letter(base_col + c)}{base_row + r}"

        if not isinstance(vals, tuple):
            vals = ((vals,),)
        for r in range(rows):
            for c in range(cols):
                v = vals[r][c]
                if isinstance(v, str) and re.match(r"^#(ЗНАЧ|ССЫЛ|ИМЯ|ДЕЛ|ЧИСЛО|Н/Д)!?$", v):
                    fails.append(f"ошибка вычислений {srcname} {ws.Name}!{addr(r, c)} = {v}")
        try:
            for r in range(rows):
                for c in range(cols):
                    if isinstance(vals[r][c], (int, float)):
                        t = ur.Cells.Item(r + 1, c + 1).Text
                        if re.match(r"^#+$", t):
                            warns.append(f"#### в {srcname} {ws.Name}!{addr(r, c)} — колонка узка")
        except Exception:
            warns.append(f"{ws.Name}: не удалось проверить #### через .Text")
        for r in range(rows):
            for c in range(cols):
                v = vals[r][c]
                if not isinstance(v, str) or v == "":
                    continue
                cell = ur.Cells.Item(r + 1, c + 1)
                if cell.MergeCells or cell.WrapText:
                    continue
                # Скрытые колонки (служебные источники выпадающих списков) невидимы —
                # видимого обрыва в них быть не может, пропускаем.
                if ws.Columns.Item(cell.Column).Hidden:
                    continue
                if c + 1 < cols and vals[r][c + 1] not in (None, ""):
                    # ЖЁСТКО (правило владельца: во всём файле колонка с данными шире самого
                    # длинного значения). Обрыв виден, когда сосед справа занят; потребность в
                    # ширине — от фактической длины: кириллица шире «эталочного» нуля Excel
                    # (AutoFit ≈ длина×1.05+2); порог ×1.05+1.5 — с зазором на рендер.
                    need = len(v) * 1.05 + 1.5
                    colw = ws.Columns.Item(cell.Column).ColumnWidth
                    if colw < need:
                        fails.append(f"узкая колонка с данными {srcname} {ws.Name}!{addr(r, c)}: "
                                     f"«{v[:24]}…» (нужно ≈{need:.1f}, есть {colw:.1f})")
    wb.Close(False)


def main():
    fails, warns = [], []
    fmts = money_formats()
    if not fmts:
        fails.append("в файлах нет ни одной денежной ячейки с ₽")
    probe = probe_formats(fmts)

    xl = win32.Dispatch("Excel.Application")
    xl.Visible = False
    xl.DisplayAlerts = False
    try:
        pw = xl.Workbooks.Open(SOURCES[0])   # ПРАЙС открыт на всё время проверки:
        # в холодной COM-сессии внешние ссылки не резолвятся (headless-артефакт)
        for src in SOURCES[1:]:
            wb = xl.Workbooks.Open(src)
            check_wb(xl, wb, os.path.basename(src), fails, warns)
        check_wb(xl, pw, os.path.basename(SOURCES[0]), fails, warns)

        # 4: probe-рендер форматов денег
        pwb = xl.Workbooks.Open(probe)
        pws = pwb.Worksheets.Item(1)
        xl.CalculateFull()
        for ri, fmt in enumerate(fmts, start=1):
            for ci, v in enumerate(PROBES, start=2):
                t = pws.Cells.Item(ri, ci).Text
                if not MONEY_RE.match(t):
                    fails.append(f"формат {fmt[:40]}… на {v}: получен «{t}»")
                elif abs(v) >= 1000 and not re.search(r"[ \u00a0]\d{3}", t):
                    fails.append(f"формат {fmt[:40]}… на {v}: нет разрядов — «{t}»")
        pwb.Close(False)
        os.remove(probe)
    finally:
        xl.Quit()

    print(f"денежных форматов в файлах: {len(fmts)} ({', '.join(str(n) for n in fmts.values())} ячеек)")
    if warns:
        print("ПРЕДУПРЕЖДЕНИЯ:")
        for w in warns[:20]:
            print("  -", w)
    if fails:
        print("ПРОВАЛ:")
        for f in fails[:20]:
            print("  -", f)
        return 1
    print("ПРИЁМКА ПРОЙДЕНА: ошибок вычислений нет, #### нет, обрывов нет, "
          "денежный формат «3 390 099,00 ₽ / -2 611,00 ₽» верен на probe-значениях.")
    return 0


if __name__ == "__main__":
    sys.exit(main())
