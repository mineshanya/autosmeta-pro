# -*- coding: utf-8 -*-
"""Единый источник истины + агрегатор по гайдлайну 20.12.2026 (v2).
Часть A: «Настройки» заказов -> ссылки на ПРАЙС.xlsx!Настройки (столбец C).
Часть B: группы «КП Общее» с тестом переоткрытия после каждой:
  G0 скрытый «Настройки»: метки B, значения C (ссылки), рамка 2..20 A..D, примечание;
  G1 СМЕТА ОБЩАЯ: «База монтажа» убрана, база — в подписи «Монтаж, %» в скобках;
  G2 DV-числовые списки на ячейках правил (скидка/замер/доставка/подъём/монтаж %);
  G3 КП строка 24 = ссылка на строку 22 СМЕТЫ ОБЩЕЙ;
  G4 ширина колонки «Проект» +20% (КП, КП МИНИ, СМЕТА ОБЩАЯ);
  G5 КП МИНИ: строка клиента — жирные чёрные метки, значение кремовым;
  G6 «Данные»: три проекта.
NumberFormat через COM НЕ используем (§14 ТЗ п.13).
"""
import os, shutil, pythoncom, win32com.client as win32
FOLDER = r"P:\Projects\Strata_Basalt\Mebel_Calc\Собранная смета"
P = os.path.join(FOLDER, "КП Общее.xlsx")
GOOD = r"P:\Projects\Strata_Basalt\Mebel_Calc\_tmp_good_agg.xlsx"
BLUE = 68 + 114 * 256 + 196 * 65536
CREAM = 0xCCF2FF
BLACK = 0
SET_ROWS = [("БазоваяНаценка", 4), ("Округление", 5), ("СкидкаПоУм", 8),
            ("МонтажПоУм", 9), ("ДоставкаПоУм", 10), ("ПодъёмПоУм", 11),
            ("ЗамерПоУм", 12), ("СрокКП", 13), ("МонтажБаза", 14)]
LBL = {"БазоваяНаценка": "Базовая наценка на всё, %", "Округление": "Округлять цены до, ₽ (шаг)",
       "СкидкаПоУм": "Скидка клиента по умолчанию, %", "МонтажПоУм": "Монтаж по умолчанию, %",
       "ДоставкаПоУм": "Доставка по умолчанию, ₽", "ПодъёмПоУм": "Подъём по умолчанию, ₽",
       "ЗамерПоУм": "Замер по умолчанию, ₽", "СрокКП": "Срок действия КП, дн.",
       "МонтажБаза": "Монтаж считать от суммы"}
AMT = "0,500,1000,1500,2000,2500,3000,4000,5000,6000"

pythoncom.CoInitialize()
excel = win32.DispatchEx("Excel.Application")
excel.Visible = False; excel.DisplayAlerts = False; excel.AskToUpdateLinks = False
if os.path.exists(GOOD):
    os.remove(GOOD)


def cycle(tag, fn, path=P, backup=True):
    try:
        wb = excel.Workbooks.Open(path)
        fn(wb)
        wb.Save()
        wb.Close(SaveChanges=False)
    except Exception as e:
        print(f"  [{tag}] ГРУППА УПАЛА: {str(e)[:100]}")
        try:
            wb.Close(SaveChanges=False)
        except Exception:
            pass
        return False
    try:
        wb = excel.Workbooks.Open(path)
        wb.Close(SaveChanges=False)
    except Exception:
        print(f"  [{tag}] ПОВРЕДИЛО — откат на резерв, группа пропущена")
        if backup and os.path.exists(GOOD):
            shutil.copy(GOOD, path)
        return False
    if backup:
        shutil.copy(path, GOOD)
    print(f"  [{tag}] OK")
    return True


def ring_com(ws, r1, r2, c1, c2):
    for r in range(r1, r2 + 1):
        for c in range(c1, c2 + 1):
            if r == r1 or r == r2 or c == c1 or c == c2:
                ws.Cells(r, c).Interior.Color = BLUE


def make_order_fn(i):
    def fn(wb):
        for nm in [n.Name for n in wb.Names if n.Name.startswith("ВНЕ_НАСТ_")]:
            wb.Names(nm).Delete()
        st = wb.Worksheets("Настройки")
        for key, row in SET_ROWS:
            wb.Names.Add(f"ВНЕ_НАСТ_{key}", f"='{FOLDER}\\[ПРАЙС.xlsx]Настройки'!$C${row}")
            st.Cells(row, 3).Formula = f"=INDEX(ВНЕ_НАСТ_{key},1)"
        excel.CalculateFull()
        print(f"    Проект {i}: Настройки C7 (скидка) =", st.Cells(7, 3).Value)
    return fn


def g0(wb):
    names = [wb.Worksheets(j + 1).Name for j in range(wb.Worksheets.Count)]
    if "Настройки" in names:
        wb.Worksheets("Настройки").Delete()
    st = wb.Worksheets.Add()
    st.Name = "Настройки"
    st.Visible = False
    st.Range("A1").Value = "НАСТРОЙКИ — значения подтягиваются из ПРАЙС.xlsx"
    st.Range("A1").Font.Bold = True
    st.Range("A1").Font.Size = 14
    for idx, (key, row_src) in enumerate(SET_ROWS):
        r = row_src                      # строки как в источнике (3..20 с разделителями 7 и 15)
        st.Cells(r, 2).Value = LBL[key]
        wb.Names.Add(f"ВНЕ_НАСТ_{key}", f"='{FOLDER}\\[ПРАЙС.xlsx]Настройки'!$C${row_src}")
        st.Cells(r, 3).Formula = f"=INDEX(ВНЕ_НАСТ_{key},1)"
        wb.Names.Add(key, f"=Настройки!$C${r}")
    ring_com(st, 3, 21, 1, 4)
    for _r in (7, 15):                   # строки-разделители — синие
        st.Cells(_r, 2).Interior.Color = BLUE
        st.Cells(_r, 3).Interior.Color = BLUE
    # оформление как в ПРАЙСе: форматы + ширины + высоты строк (значения не трогаем)
    src_ws = pw.Worksheets("Настройки")
    src_ws.Range("A1:D27").Copy()
    st.Range("A1").PasteSpecial(Paste=-4122)   # xlPasteFormats
    excel.CutCopyMode = False
    for col in ("A", "B", "C", "D"):
        st.Columns(col).ColumnWidth = src_ws.Columns(col).ColumnWidth
    for _r in range(1, 28):
        st.Rows(_r).RowHeight = src_ws.Rows(_r).RowHeight
    for col in ("E", "F"):
        st.Columns(col).ColumnWidth = 22
        st.Columns(col).Hidden = True
    st.Range("A22").Value = "Как пользоваться:"
    st.Range("A23").Value = ("Значения по умолчанию берутся из ПРАЙС.xlsx (лист «Настройки»); "
                             "правила СМЕТЫ ОБЩЕЙ и КП/КП МИНИ наследуют их цепочкой ссылок.")


def g1(wb):
    so = wb.Worksheets("СМЕТА ОБЩАЯ")
    if str(so.Range("C33").Formula or "").startswith('="Монтаж, % ('):
        print("    g1: база уже в скобках — пропуск (идемпотентно)")
        return
    so.Rows("33:33").Delete()          # «База монтажа» убрана: как в файле АвтоСмета — скобки в подписи
    so.Range("C33").Formula = '="Монтаж, % ("&LOWER(МонтажБаза)&")"'
    so.Range("E34").Formula = ('=IF($B33="Нет",0,ROUND(IF(МонтажБаза="От суммы со скидкой",'
                               'E28,E25)*E33/100,2))')
    so.PageSetup.PrintArea = "A1:G36"


def g2(wb):
    so = wb.Worksheets("СМЕТА ОБЩАЯ")
    for addr, lst in (("E26", "0,2,5,10,15,20"), ("E30", AMT), ("E31", AMT),
                      ("E32", AMT), ("E33", "0,5,10,15")):
        rng = so.Range(addr)
        try:
            rng.Validation.Delete()
        except Exception:
            pass
        v = rng.Validation.Add(Type=3, AlertStyle=2, Operator=1, Formula1=lst)
        # ShowErrorMessage через COM не ставится (§14); стиль «предупреждение» — ручной ввод возможен


def g3(wb):
    kp = wb.Worksheets("КП")
    for col in ("C", "D", "E", "F"):
        kp.Range(f"{col}24").Formula = f"='СМЕТА ОБЩАЯ'!{col}22"


def g4(wb):
    for sn in ("КП", "КП МИНИ", "СМЕТА ОБЩАЯ"):
        # 30.55 -> в файле 31.285 знака = 26 + 20.3% (Excel пересчитывает единицы ширины)
        wb.Worksheets(sn).Columns("B").ColumnWidth = 30.55


def g7(wb):
    # метка строки итогов КП — как в источнике (СМЕТА ОБЩАЯ, строка 22): «ИТОГО»
    wb.Worksheets("КП").Range("B24").Value = "ИТОГО"


def g8(wb):
    # перенос строк в столбце «Проект» (колонка уже по решению владельца — текст не обрывается);
    # ширины: Данные A (наименования), D на КП/СМЕТЕ ОБЩЕЙ (заголовок «Фурнитура, ₽»)
    for sn in ("КП", "КП МИНИ", "СМЕТА ОБЩАЯ"):
        ws = wb.Worksheets(sn)
        ws.Range("B2:B60").WrapText = True
    wb.Worksheets("Данные").Columns("A").ColumnWidth = 41
    wb.Worksheets("Данные").Columns("B").ColumnWidth = 19
    for sn in ("КП", "СМЕТА ОБЩАЯ"):
        wb.Worksheets(sn).Columns("D").ColumnWidth = 15


def g5(wb):
    kpm = wb.Worksheets("КП МИНИ")
    for addr in ("B4", "B5", "B6"):
        kpm.Range(addr).Font.Bold = True
        kpm.Range(addr).Font.Size = 10
        kpm.Range(addr).Font.Color = BLACK
    kpm.Range("C4").Interior.Color = CREAM
    for addr in ("C4", "C5", "C6"):
        kpm.Range(addr).Font.Size = 10
        kpm.Range(addr).Font.Color = BLACK


def g6(wb):
    ws = wb.Worksheets("Данные")
    ws.Range("A5:F12").ClearContents()
    row = 5
    for i in (1, 2, 3):
        src = excel.Workbooks.Open(os.path.join(FOLDER, f"АвтоСмета_Pro_Проект {i}.xlsx"))
        sv = src.Worksheets("Сводка")
        for c in range(1, 7):
            ws.Cells(row, c).Value = sv.Cells(2, c).Value
        src.Close(SaveChanges=False)
        row += 1


try:
    pw = excel.Workbooks.Open(os.path.join(FOLDER, "ПРАЙС.xlsx"))
    for i in (1, 2, 3):
        cycle(f"A Проект {i} Настройки->C", make_order_fn(i),
              path=os.path.join(FOLDER, f"АвтоСмета_Pro_Проект {i}.xlsx"), backup=False)
    cycle("G0 Настройки агрегатора (C + рамка)", g0)
    cycle("G1 база монтажа -> скобки", g1)
    cycle("G2 DV-числа на правилах", g2)
    cycle("G3 КП стр.24 = ссылка", g3)
    cycle("G4 ширина Проект +20%", g4)
    cycle("G5 стиль клиента КП МИНИ", g5)
    cycle("G6 данные 3 проектов", g6)
    cycle("G7 метка ИТОГО в КП", g7)
    cycle("G8 переносы и ширины", g8)
    pw.Close(SaveChanges=False)
    wb = excel.Workbooks.Open(P)
    so = wb.Worksheets("СМЕТА ОБЩАЯ")
    kpm = wb.Worksheets("КП МИНИ")
    kp = wb.Worksheets("КП")
    print("ИТОГ: E26 =", so.Range("E26").Value, "| C33 =", so.Range("C33").Value,
          "| E34 =", so.Range("E34").Value, "| E35 =", so.Range("E35").Value,
          "| КП C24 =", kp.Range("C24").Value,
          "| КП МИНИ B4 =", kpm.Range("B4").Value, "C5 =", kpm.Range("C5").Value,
          "| ширина B КП =", kp.Columns("B").ColumnWidth)
    wb.Close(SaveChanges=False)
finally:
    excel.Quit(); pythoncom.CoUninitialize()
print("ГОТОВО")