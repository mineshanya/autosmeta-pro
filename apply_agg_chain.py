# -*- coding: utf-8 -*-
"""Полная сборка агрегатора с защитой: группы операций, после каждой —
сохранение + тест переоткрытия; при повреждении — откат на резервную копию
и пропуск группы. NumberFormat через COM НЕ используем (повреждает файл):
даты — текстом через TEXT().
"""
import os, shutil, pythoncom, win32com.client as win32
FOLDER = r"P:\Projects\Strata_Basalt\Mebel_Calc\Собранная смета"
P = os.path.join(FOLDER, "КП Общее.xlsx")
GOOD = r"P:\Projects\Strata_Basalt\Mebel_Calc\_tmp_good_agg.xlsx"
CREAM = 0xCCF2FF
SET_ROWS = [("БазоваяНаценка", 3), ("Округление", 4), ("СкидкаПоУм", 7),
            ("МонтажПоУм", 8), ("ДоставкаПоУм", 9), ("ПодъёмПоУм", 10),
            ("ЗамерПоУм", 11), ("СрокКП", 12), ("МонтажБаза", 13)]
LBL = {"БазоваяНаценка": "Базовая наценка на всё, %", "Округление": "Округлять цены до, ₽ (шаг)",
       "СкидкаПоУм": "Скидка клиента по умолчанию, %", "МонтажПоУм": "Монтаж по умолчанию, %",
       "ДоставкаПоУм": "Доставка по умолчанию, ₽", "ПодъёмПоУм": "Подъём по умолчанию, ₽",
       "ЗамерПоУм": "Замер по умолчанию, ₽", "СрокКП": "Срок действия КП, дн.",
       "МонтажБаза": "Монтаж считать от суммы"}

pythoncom.CoInitialize()
excel = win32.DispatchEx("Excel.Application")
excel.Visible = False; excel.DisplayAlerts = False; excel.AskToUpdateLinks = False
if os.path.exists(GOOD):
    os.remove(GOOD)


def cycle(tag, fn):
    try:
        wb = excel.Workbooks.Open(P)
        fn(wb)
        wb.Save()
        wb.Close(SaveChanges=False)
    except Exception as e:
        print(f"  [{tag}] ГРУППА УПАЛА: {str(e)[:90]}")
        try:
            wb.Close(SaveChanges=False)
        except Exception:
            pass
        return False
    try:
        wb = excel.Workbooks.Open(P)
        wb.Close(SaveChanges=False)
    except Exception:
        print(f"  [{tag}] ПОВРЕДИЛО — откат на резерв, группа пропущена")
        shutil.copy(GOOD, P)
        return False
    shutil.copy(P, GOOD)
    print(f"  [{tag}] OK")
    return True


def gA(wb):
    """Лист Настройки + имена + правила СМЕТЫ + значения/формулы шапки КП МИНИ."""
    st = wb.Worksheets.Add()
    st.Name = "Настройки"
    st.Visible = False
    st.Range("A1").Value = "НАСТРОЙКИ — значения подтягиваются из ПРАЙС.xlsx"
    st.Range("A1").Font.Bold = True
    st.Range("A1").Font.Size = 14
    for idx, (key, row_src) in enumerate(SET_ROWS):
        r = 3 + idx
        st.Cells(r, 1).Value = LBL[key]
        wb.Names.Add(f"ВНЕ_НАСТ_{key}", f"=[ПРАЙС.xlsx]Настройки!$B${row_src}")
        st.Cells(r, 2).Formula = f"=INDEX(ВНЕ_НАСТ_{key},1)"
        wb.Names.Add(key, f"=Настройки!$B${r}")
    so = wb.Worksheets("СМЕТА ОБЩАЯ")
    so.Range("E26").Formula = "=СкидкаПоУм"
    so.Range("E30").Formula = '=IF($B30="Нет",0,ЗамерПоУм)'
    so.Range("E31").Formula = '=IF($B31="Нет",0,ДоставкаПоУм)'
    so.Range("E32").Formula = '=IF($B32="Нет",0,ПодъёмПоУм)'
    so.Range("E33").Formula = "=МонтажБаза"
    so.Range("E34").Formula = "=МонтажПоУм"
    kpm = wb.Worksheets("КП МИНИ")
    kpm.Rows("3:6").Insert()
    kpm.Range("B1").Value = "КОММЕРЧЕСКОЕ ПРЕДЛОЖЕНИЕ"
    kpm.Range("B2").Value = "Мебельная мастерская «Дубрава»"
    kpm.Range("B3").Value = "+7 900 000-00-00  ·  info@dubrava.ru"
    kpm.Range("B4").Value = "Клиент:"
    kpm.Range("B5").Value = "Дата:"
    kpm.Range("C5").Formula = '=TEXT(TODAY(),"DD.MM.YYYY")'
    kpm.Range("B6").Value = "КП действительно до:"
    kpm.Range("C6").Formula = '=TEXT(TODAY()+СрокКП,"DD.MM.YYYY")'


def gB(wb):
    kpm = wb.Worksheets("КП МИНИ")
    kpm.Range("B1").Font.Bold = True
    kpm.Range("B1").Font.Size = 14
    kpm.Range("B2").Font.Bold = True
    kpm.Range("B2").Font.Size = 12
    kpm.Range("B3").Font.Italic = True
    kpm.Range("B3").Font.Size = 9
    kpm.Range("C4").Interior.Color = CREAM


def gC(wb):
    kpm = wb.Worksheets("КП МИНИ")
    for rng in ("B1:F1", "B2:F2"):
        try:
            kpm.Range(rng).UnMerge()
        except Exception:
            pass
    for r in (1, 2, 3):
        kpm.Range(f"B{r}:C{r}").Merge()


def gD(wb):
    wb.Worksheets("КП МИНИ").PageSetup.PrintArea = "A1:D37"


def gE(wb):
    st = wb.Worksheets("Настройки")
    st.Cells(15, 1).Value = ("Единый источник истины параметров — ПРАЙС.xlsx (лист «Настройки»). "
                             "Значения здесь подтягиваются автоматически; менять — только в ПРАЙСЕ.")
    st.Cells(15, 1).Font.Italic = True
    st.Cells(15, 1).Font.Size = 9
    st.Columns("A").ColumnWidth = 46
    st.Columns("B").ColumnWidth = 14


def gF(wb):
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
    cycle("A лист+имена+правила+шапка", gA)
    cycle("B шрифты/заливка", gB)
    cycle("C слияния шапки", gC)
    cycle("D печать КП МИНИ", gD)
    cycle("E примечание Настройки", gE)
    cycle("F данные 3 проектов", gF)
    pw.Close(SaveChanges=False)
    wb = excel.Workbooks.Open(P)
    so = wb.Worksheets("СМЕТА ОБЩАЯ")
    kpm = wb.Worksheets("КП МИНИ")
    print("ИТОГ: E26 =", so.Range("E26").Value, "| E36 =", so.Range("E36").Value,
          "| КП МИНИ C36 =", kpm.Range("C36").Value, "| C5 =", kpm.Range("C5").Value,
          "| C6 =", kpm.Range("C6").Value,
          "| Данные A5 =", wb.Worksheets("Данные").Range("A5").Value,
          "A7 =", wb.Worksheets("Данные").Range("A7").Value,
          "A8 =", wb.Worksheets("Данные").Range("A8").Value)
    wb.Close(SaveChanges=False)
finally:
    excel.Quit(); pythoncom.CoUninitialize()
print("ГОТОВО")