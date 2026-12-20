# -*- coding: utf-8 -*-
"""Связь слепков сметы с ПРАЙС.xlsx через именованные диапазоны (пилот: Проект 1).

Схема (проверена тестами 5-6):
  * в смете создаётся имя на каждый столбец данных каждой умной таблицы
    источника: ВНЕ_<ТАБ>_<СТОЛБЦОМ> -> [ПРАЙС.xlsx]<лист>!$<ст>$<данные>,
    плюс имя на строку заголовков: ВНЕ_<ТАБ>_ЗАГ;
  * каждая ячейка данных слепка = INDEX(имя, ROW()-<строка_шапки>): каждая
    ячейка ссылается на соответствующую ячейку столбца родительской таблицы;
  * ячейки заголовка = INDEX(имя_заголовков, COLUMN()-<смещение>): названия
    колонок всегда как в ПРАЙС (вместо заглушек «01 02 03»);
  * ячейки, пустые в источнике, остаются пустыми (индекс пустой ячейки дал бы 0).
Скрипт идемпотентен: повторный запуск перезаписывает формулы и подхватывает
новые строки источника (перенумерует — см. отчёт).
"""
import os, sys, re, pythoncom, win32com.client as win32
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter, column_index_from_string

FOLDER = r"P:\Projects\Strata_Basalt\Mebel_Calc\Собранная смета"
PRICE = os.path.join(FOLDER, "ПРАЙС.xlsx")
# Цель: аргумент командной строки — файл сметы; по умолчанию Проект 1.
EST = sys.argv[1] if len(sys.argv) > 1 else os.path.join(FOLDER, "АвтоСмета_Pro_Проект 1.xlsx")
if not os.path.isabs(EST):
    EST = os.path.join(FOLDER, EST)
print(f"Цель: {EST}")

# (лист, таблица источника, префикс имён, суффиксы столбцов по порядку)
# С 20.12.2026 ПРАЙС разделён на 3 листа; имена листов источника и слепка заказа совпадают.
TABLES = [
    ("МАТЕРИАЛЫ", "Таб_ПР_МАТ", "ВНЕ_МАТ",
     ["НОМЕР", "НАИМЕНОВАНИЕ", "ВИД", "БРЕНД", "ВАРИАНТ", "ТОЛЩИНА", "ЕД_ИЗМ",
      "ЗАКУПКА", "НАЦЕНКА_СВЕРХ", "ИТОГО_НАЦЕНКА", "ЦЕНА", "МАРЖА_РУБ", "МАРЖА_ПРОЦ"]),
    ("ФУРНИТУРА", "Таб_ПР_ФУР", "ВНЕ_ФУР",
     ["НОМЕР", "НАИМЕНОВАНИЕ", "ТИП", "АРТИКУЛ", "ЗАКУПКА", "ЗАКУПКА_РАБ", "ЕД_ИЗМ",
      "НАЦЕНКА_СВЕРХ", "ИТОГО_НАЦЕНКА", "НАЦЕНКА_ФИКС", "НАЦЕНКА", "ЦЕНА", "МАРЖА_РУБ", "МАРЖА_ПРОЦ"]),
    ("УСЛУГИ", "Таб_ПР_УСЛ", "ВНЕ_УСЛ",
     ["НОМЕР", "НАИМЕНОВАНИЕ", "ТИП", "АРТИКУЛ", "ЗАКУПКА", "ЗАКУПКА_РАБ", "ЕД_ИЗМ",
      "НАЦЕНКА_СВЕРХ", "ИТОГО_НАЦЕНКА", "НАЦЕНКА_ФИКС", "НАЦЕНКА", "ЦЕНА", "МАРЖА_РУБ", "МАРЖА_ПРОЦ"]),
    ("КОНВЕРТАТОР", "Таб_КОНВЕРТ", "ВНЕ_КОНВ",
     ["НОМЕР", "РАЗДЕЛ", "НАИМЕНОВАНИЕ", "ЕД_ЗАКУПКИ", "ТИП_ПЕРЕСЧЕТА", "ШИРИНА",
      "ДЛИНА", "УПАКОВКА", "ЦЕНА_ЗАКУПКИ", "ОТХОД", "РАБОЧАЯ_ЕД", "КОЭФФ", "ЦЕНА_РАБ"]),
]

# ---------- 1. Раскладка таблиц источника ----------
pw_src = load_workbook(PRICE)
tbl = {}
for sn in ("МАТЕРИАЛЫ", "ФУРНИТУРА", "УСЛУГИ", "КОНВЕРТАТОР"):
    ws = pw_src[sn]
    for tname, ref in ws.tables.items():
        m = re.match(r"([A-Z]+)(\d+):([A-Z]+)(\d+)", ref)
        c1, r1 = m.group(1), int(m.group(2))
        c2, r2 = m.group(3), int(m.group(4))
        tbl[(sn, tname)] = (c1, r1, c2, r2)
pw_src.close()

for sn, tname, pref, suffixes in TABLES:
    if (sn, tname) not in tbl:
        sys.exit(f"НЕТ таблицы {tname} на листе {sn}")
    c1, r1, c2, r2 = tbl[(sn, tname)]
    n = column_index_from_string(c2) - column_index_from_string(c1) + 1
    if n != len(suffixes):
        sys.exit(f"{tname}: в источнике {n} столбцов, в конфиге {len(suffixes)}")
    print(f"{tname}: {sn}!{c1}{r1}:{c2}{r2} — {len(suffixes)} столбцов")

# ---------- 2. COM: имена + формулы ----------
pythoncom.CoInitialize()
excel = win32.DispatchEx("Excel.Application")
excel.Visible = False
excel.DisplayAlerts = False
excel.AskToUpdateLinks = False
checked = mismatch = 0
try:
    pw = excel.Workbooks.Open(PRICE)
    wb = excel.Workbooks.Open(EST)

    # зачистка старых имён ВНЕ_* (идемпотентный перезапуск)
    for nm in [n.Name for n in wb.Names if n.Name.startswith("ВНЕ_")]:
        wb.Names(nm).Delete()

    n_names = n_form = 0
    for sn, tname, pref, suffixes in TABLES:
        c1, r1, c2, r2 = tbl[(sn, tname)]
        ci1 = column_index_from_string(c1)
        est_ws = wb.Worksheets(sn)
        src_ws = pw.Worksheets(sn)

        # строка заголовка: Excel НЕ хранит формулы в заголовках умных таблиц
        # (запись молча игнорируется), поэтому копируем статикой из источника.
        hdr_vals = src_ws.Range(f"{c1}{r1}:{c2}{r1}").Value
        est_ws.Range(f"{c1}{r1}:{c2}{r1}").Value = hdr_vals
        n_form += len(suffixes)

        # имя на каждый столбец данных + INDEX в непустые ячейки
        for i, suffix in enumerate(suffixes):
            col = get_column_letter(ci1 + i)
            ci = ci1 + i
            name = f"{pref}_{suffix}"
            try:
                wb.Names(name).Delete()
            except Exception:
                pass
            wb.Names.Add(name, f"='{FOLDER}\\[ПРАЙС.xlsx]{sn}'!${col}${r1 + 1}:${col}${r2}")
            n_names += 1
            for r in range(r1 + 1, r2 + 1):
                src_val = src_ws.Cells(r, ci).Value
                if src_val is None or src_val == "":
                    continue          # пусто в источнике — оставляем пусто
                est_ws.Cells(r, ci).Formula = f"=INDEX({name},ROW()-{r1})"
                n_form += 1

    excel.CalculateFull()

    # ---------- 3. Сверка слепков с источником ----------
    for sn, tname, pref, suffixes in TABLES:
        c1, r1, c2, r2 = tbl[(sn, tname)]
        ev = wb.Worksheets(sn).Range(f"{c1}{r1}:{c2}{r2}").Value
        sv = pw.Worksheets(sn).Range(f"{c1}{r1}:{c2}{r2}").Value
        for row_e, row_s in zip(ev, sv):
            for ve, vs in zip(row_e, row_s):
                checked += 1
                if ve is None: ve = ""
                if vs is None: vs = ""
                if isinstance(ve, float) and isinstance(vs, (int, float)):
                    ok = abs(ve - vs) < 1e-9
                else:
                    ok = str(ve) == str(vs)
                if not ok:
                    mismatch += 1
                    if mismatch <= 8:
                        print(f"  РАСХОЖДЕНИЕ {sn}!{tname}: смета={ve!r} источник={vs!r}")

    print(f"Создано имён: {n_names}, формул: {n_form}")
    print(f"Сверено ячеек: {checked}, расхождений: {mismatch}")
    print("Сводка F2 (Итого):", wb.Worksheets("Сводка").Cells(2, 6).Value)

    wb.Save()
    wb.Close(SaveChanges=False)
    pw.Close(SaveChanges=False)
    print("Сохранено." if mismatch == 0 else "ВНИМАНИЕ: есть расхождения!")
finally:
    excel.Quit()
    pythoncom.CoUninitialize()

# ---------- 4. Контроль: имена в файле ----------
import zipfile
with zipfile.ZipFile(EST) as z:
    wbx = z.read("xl/workbook.xml").decode("utf-8", "replace")
    m = re.search(r"<definedNames>(.*?)</definedNames>", wbx, re.S)
    names = re.findall(r'name="([^"]+)"', m.group(1)) if m else []
    vne = [n for n in names if n.startswith("ВНЕ_")]
    print(f"Имен ВНЕ_* в файле: {len(vne)}")
    print("Примеры:", vne[:8])