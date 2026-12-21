# -*- coding: utf-8 -*-
"""Точечная правка ПРАЙС.xlsx и шаблона заказа (гайдлайн 20.12.2026 v3).
  * ПРАЙС: закрепить первые 5 строк МАТЕРИАЛЫ/ФУРНИТУРА/УСЛУГИ (описание + шапка);
    дать имя каждой ячейке-значению листа Настройки (правило: ссылки только через имена).
  * Шаблон заказа: то же + шапки КП/КП МИНИ — формулы через имена (ранее висели на
    адресах Настройки!$B$15:$B$17 и после сдвига строк смотрели в пустой разделитель).
Проекты 1–3 правит apply_agg_chain (часть A) — там же ссылки компании на ПРАЙС.
"""
import os, sys, pythoncom, win32com.client as win32

ROOT = r"P:\Projects\Strata_Basalt\Mebel_Calc"
FOLDER = os.path.join(ROOT, "Собранная смета")
PRICE = os.path.join(FOLDER, "ПРАЙС.xlsx")
TPL = os.path.join(ROOT, "АвтоСмета_Pro_Проект.xlsx")

NAMES = {
    "МетодОкругления": 6,
    "НазваниеКомпании": 16,
    "ТелефонКомпании": 17,
    "ПочтаКомпании": 18,
    "ИННКомпании": 19,
    "АдресКомпании": 20,
}


# Закрепление — через freeze_surgery.py (прямая правка XML): COM FreezePanes в headless-среде
# ненадёжен (тест 20.12.2026 — закреплял по сохранённому состоянию вида, не по Selection).
def add_names(wb):
    for name, row in NAMES.items():
        try:
            wb.Names(name).Delete()
        except Exception:
            pass
        wb.Names.Add(name, f"=Настройки!$C${row}")


def fix_price(wb):
    add_names(wb)


def fix_tpl(wb):
    add_names(wb)
    for sn in ("КП", "КП МИНИ"):
        ws = wb.Worksheets(sn)
        ws.Range("B2").Formula = "=НазваниеКомпании"
        ws.Range("B3").Formula = '=ТелефонКомпании&"  ·  "&ПочтаКомпании'


def run(path, fn, label):
    pythoncom.CoInitialize()
    excel = win32.DispatchEx("Excel.Application")
    excel.Visible = False
    excel.DisplayAlerts = False
    excel.AskToUpdateLinks = False
    try:
        wb = excel.Workbooks.Open(path)
        fn(wb)
        excel.CalculateFull()
        wb.Save()
        wb.Close(SaveChanges=False)
    finally:
        excel.Quit()
        pythoncom.CoUninitialize()
    import freeze_surgery
    freeze_surgery.set_freeze(path)          # закреплённые строки — XML-равкой (файл закрыт)
    freeze_surgery.set_print_titles(path, freeze_surgery.PRINT_TITLES_5)   # повтор закреплённых при печати
    verify_freeze(path, label)
    pythoncom.CoInitialize()
    excel = win32.DispatchEx("Excel.Application")
    excel.Visible = False
    excel.DisplayAlerts = False
    excel.AskToUpdateLinks = False
    try:
        # тест переоткрытия
        wb = excel.Workbooks.Open(path)
        st = wb.Worksheets("Настройки")
        print(f"[{label}] переоткрытие OK; C16 =", st.Cells(16, 3).Value)
        if "КП" in [wb.Worksheets(j + 1).Name for j in range(wb.Worksheets.Count)]:
            kp = wb.Worksheets("КП")
            print(f"[{label}] КП B2 =", kp.Range("B2").Value, "| B3 =", kp.Range("B3").Value)
        wb.Close(SaveChanges=False)
    finally:
        excel.Quit()
        pythoncom.CoUninitialize()


def verify_freeze(path, label):
    """Контроль закреплённых строк — из XML файла (read-only, файл не меняем)."""
    import zipfile, re
    with zipfile.ZipFile(path) as z:
        wbxml = z.read("xl/workbook.xml").decode("utf-8", "replace")
        rels = z.read("xl/_rels/workbook.xml.rels").decode("utf-8", "replace")
        rid = {m.group(1): m.group(2)
               for m in re.finditer(r'Id="([^"]+)"[^>]*Target="([^"]+)"', rels)}
        for m in re.finditer(r'<sheet name="(МАТЕРИАЛЫ|ФУРНИТУРА|УСЛУГИ)"[^>]*r:id="([^"]+)"', wbxml):
            target = rid[m.group(2)].lstrip("/")
            if not target.startswith("xl/"):
                target = "xl/" + target
            sheetxml = z.read(target).decode("utf-8", "replace")
            pane = re.search(r'<pane[^>]*ySplit="(\d+)"[^>]*/>', sheetxml)
            print(f"[{label}] {m.group(1)}: ySplit =", pane.group(1) if pane else "НЕТ")


run(PRICE, fix_price, "ПРАЙС")
run(TPL, fix_tpl, "ШАБЛОН")
print("ГОТОВО")
