# -*- coding: utf-8 -*-
"""Агрегатор «КП Общее» (система из трёх файлов, ветка experimental).

Сканирует папку «Собранная смета» на файлы заказов «АвтоСмета_Pro_Проект*.xlsx»,
через Excel COM читает из каждого лист «Сводка» (живой расчёт), берёт правила
расчёта и реквизиты из ПРАЙС.xlsx («Настройки») и строит «КП Общее.xlsx»:
  • «СВОД»    — таблица проектов (3 части), итоги, доп. услуги, ИТОГО;
  • «КП»      — клиентское коммерческое предложение (общее, без закупок и маржи);
  • «КП МИНИ» — одностраничная сводка для клиента.

Правила (скидка, монтаж %, база монтажа, округление, доставка/подъём/замер)
записываются значениями из ПРАЙС; скидка/монтаж %/база — редактируемые ячейки.
Обновить список проектов: перезапустить скрипт (позже заменится на Power Query).
"""
import os
import glob
import pythoncom
import win32com.client as win32
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.worksheet.datavalidation import DataValidation

HERE = os.path.dirname(os.path.abspath(__file__))
FOLDER = os.path.join(HERE, "Собранная смета")
PRICE_FILE = os.path.join(FOLDER, "ПРАЙС.xlsx")
ORDER_GLOB = os.path.join(FOLDER, "АвтоСмета_Pro_Проект*.xlsx")
OUT = os.path.join(FOLDER, "КП Общее.xlsx")

# ---------- стили (стандартная тема Office — как в генераторе) ----------
HDR_FILL = PatternFill("solid", fgColor="4472C4")
HDR_FONT = Font(bold=True, color="FFFFFF", size=10)
IN_FILL = PatternFill("solid", fgColor="FFF2CC")
CALC_FILL = PatternFill("solid", fgColor="F2F2F2")
TOT_FILL = PatternFill("solid", fgColor="DDEBF7")
NOTE_FONT = Font(italic=True, size=9, color="808080")
TITLE = Font(bold=True, size=14)
LBL = Font(bold=True, size=10)
BIG = Font(bold=True, size=12)
thin = Side(style="thin", color="000000")
BORD = Border(left=thin, right=thin, top=thin, bottom=thin)
MONEY2 = '[>=1000000]###\u00a0###\u00a0###.00"\u00a0₽";[>=1000]###\u00a0###.00"\u00a0₽";#,##0.00"\u00a0₽"'
PCT = '0"%"'
DATEF = 'dd.mm.yyyy'
RIGHT = Alignment(horizontal="right", vertical="center")
CTR = Alignment(horizontal="center", vertical="center")


def put(ws, addr, value, fmt=None, fill=None, font=None, align=None, border=True):
    c = ws[addr]
    c.value = value
    if fmt:
        c.number_format = fmt
    if fill:
        c.fill = fill
    if font:
        c.font = font
    if align:
        c.alignment = align
    if border:
        c.border = BORD
    return c


def label_value(ws, r, label, value_addr, formula, fmt, fill, value_font=None):
    """Строка «метка (F:G) — значение (H)» как в СМЕТЕ."""
    put(ws, f"F{r}", label, font=LBL, align=RIGHT)
    ws.merge_cells(f"F{r}:G{r}")
    put(ws, value_addr, formula, fmt=fmt, fill=fill, align=RIGHT, font=value_font)
    for col in ("I", "J", "K"):
        ws[f"{col}{r}"].fill = fill if fill else ws[f"{col}{r}"].fill
    ws.merge_cells(f"H{r}:K{r}")


# ---------- 1) Правила и реквизиты из ПРАЙС.xlsx ----------
pw = load_workbook(PRICE_FILE)
st = pw["Настройки"]


def nv(addr):
    return st[addr].value


RULES = {
    "okr": nv("B3") if nv("B3") not in (None, 0) else 1,          # округление
    "skid": nv("B6") or 0,                                          # скидка, %
    "mont_proc": nv("B7") or 0,                                     # монтаж, %
    "dost": nv("B8") or 0,                                          # доставка
    "pod": nv("B9") or 0,                                           # подъём
    "zmer": nv("B10") or 0,                                         # замер
    "baza": nv("B12") or "От суммы со скидкой",                     # база монтажа
}
COMP_NAME = nv("B14") or ""
COMP_SUB = "  ·  ".join(x for x in (str(nv("B15") or ""), str(nv("B16") or "")) if x.strip())
pw.close()

# ---------- 2) Скан заказов + чтение «Сводки» через COM ----------
# Шаблон «АвтоСмета_Pro_Проект.xlsx» (точное имя без суффикса) — мастер для копирования,
# не заказ; пропускаем его. Заказы — копии с суффиксами («...Проект 1.xlsx», «... (2).xlsx»).
TEMPLATE_NAME = "АвтоСмета_Pro_Проект.xlsx"
orders = sorted(p for p in glob.glob(ORDER_GLOB)
                if os.path.basename(p) != TEMPLATE_NAME)
if not orders:
    raise SystemExit("В «Собранная смета» не найдено файлов заказов «АвтоСмета_Pro_Проект*.xlsx».")
pythoncom.CoInitialize()
excel = win32.DispatchEx("Excel.Application")
excel.Visible = False
excel.DisplayAlerts = False
projects = []
try:
    for path in orders:
        wbk = excel.Workbooks.Open(os.path.abspath(path))
        excel.CalculateFull()
        sv = wbk.Sheets("Сводка")
        projects.append({
            "file": os.path.basename(path),
            "name": sv.Range("D3").Value or os.path.basename(path),
            "client": sv.Range("D4").Value or "",
            "order": sv.Range("D5").Value or "",
            "mat": sv.Range("D7").Value or 0,
            "fur": sv.Range("D8").Value or 0,
            "usl": sv.Range("D9").Value or 0,
        })
        wbk.Close(SaveChanges=False)
finally:
    excel.Quit()
    pythoncom.CoUninitialize()

n = len(projects)

# ---------- 3) Книга «КП Общее.xlsx» ----------
wb = Workbook()

# ===== Лист СВОД =====
sw = wb.active
sw.title = "СВОД"
sw.sheet_properties.tabColor = "4472C4"
sw.sheet_view.showGridLines = False
put(sw, "B1", "КП ОБЩЕЕ — агрегатор проектов", font=TITLE, border=False)
sw.merge_cells("B1:K1")
put(sw, "B2", "Сканирует папку и собирает итоги заказов. Правила — из ПРАЙС.xlsx; "
              "скидка/монтаж %/база редактируются здесь.", font=NOTE_FONT, border=False)
sw.merge_cells("B2:K2")

HR = 4
for i, h in enumerate(["№", "Проект", "Клиент", "Материалы, ₽", "Фурнитура, ₽", "Услуги, ₽", "Итого, ₽"]):
    put(sw, f"{chr(66 + i)}{HR}", h, fill=HDR_FILL, font=HDR_FONT, align=CTR)
R0 = HR + 1
for i, p in enumerate(projects):
    r = R0 + i
    put(sw, f"B{r}", i + 1, align=CTR)
    put(sw, f"C{r}", p["name"])
    put(sw, f"D{r}", p["client"])
    put(sw, f"E{r}", p["mat"], fmt=MONEY2, align=RIGHT)
    put(sw, f"F{r}", p["fur"], fmt=MONEY2, align=RIGHT)
    put(sw, f"G{r}", p["usl"], fmt=MONEY2, align=RIGHT)
    put(sw, f"H{r}", f"=SUM(E{r}:G{r})", fmt=MONEY2, align=RIGHT, fill=CALC_FILL)
RN = R0 + n - 1
RT = RN + 1
put(sw, f"B{RT}", "ИТОГО (товар)", font=LBL, fill=TOT_FILL)
sw.merge_cells(f"B{RT}:D{RT}")
for col in ("E", "F", "G", "H"):
    put(sw, f"{col}{RT}", f"=SUM({col}{R0}:{col}{RN})", fmt=MONEY2, align=RIGHT, font=LBL, fill=TOT_FILL)
for col in ("I", "J", "K"):
    sw[f"{col}{RT}"].fill = TOT_FILL

r = RT + 2
label_value(sw, r, "Сумма до скидки, ₽", f"H{r}", f"=H{RT}", MONEY2, CALC_FILL)
SUM_DO = r
r += 1
label_value(sw, r, "Скидка клиента, %", f"H{r}", RULES["skid"], PCT, IN_FILL)
SK_P = r
r += 1
label_value(sw, r, "Скидка, ₽", f"H{r}", f"=ROUND(H{SUM_DO}*H{SK_P}/100,2)", MONEY2, CALC_FILL)
SK_R = r
r += 1
label_value(sw, r, "Сумма со скидкой, ₽", f"H{r}", f"=H{SUM_DO}-H{SK_R}", MONEY2, CALC_FILL)
SUM_POS = r
r += 1
put(sw, f"B{r}", "ДОПОЛНИТЕЛЬНЫЕ УСЛУГИ", fill=HDR_FILL, font=HDR_FONT, align=CTR)
sw.merge_cells(f"B{r}:K{r}")
r += 1
put(sw, f"E{r}", "Да", fill=IN_FILL, align=CTR)
label_value(sw, r, "Замер, ₽", f"H{r}", f'=IF($E{r}="Нет",0,{RULES["zmer"]})', MONEY2, IN_FILL)
ZMER = r
r += 1
put(sw, f"E{r}", "Да", fill=IN_FILL, align=CTR)
label_value(sw, r, "Доставка, ₽", f"H{r}", f'=IF($E{r}="Нет",0,{RULES["dost"]})', MONEY2, IN_FILL)
DOST = r
r += 1
put(sw, f"E{r}", "Да", fill=IN_FILL, align=CTR)
label_value(sw, r, "Подъём, ₽", f"H{r}", f'=IF($E{r}="Нет",0,{RULES["pod"]})', MONEY2, IN_FILL)
POD = r
r += 1
put(sw, f"F{r}", "База монтажа", font=LBL, align=RIGHT)
sw.merge_cells(f"F{r}:G{r}")
put(sw, f"H{r}", RULES["baza"], fill=IN_FILL)
sw.merge_cells(f"H{r}:K{r}")
dv = DataValidation(type="list", formula1='"От суммы со скидкой,От суммы до скидки"', allow_blank=False)
sw.add_data_validation(dv)
dv.add(f"H{r}")
BAZA = r
r += 1
put(sw, f"E{r}", "Да", fill=IN_FILL, align=CTR)
label_value(sw, r, "Монтаж, %", f"H{r}", RULES["mont_proc"], PCT, IN_FILL)
MONT_P = r
r += 1
label_value(sw, r, "Монтаж, ₽", f"H{r}",
            f'=IF($E{MONT_P}="Нет",0,ROUND(IF($H{BAZA}="От суммы со скидкой",H{SUM_POS},H{SUM_DO})*H{MONT_P}/100,2))',
            MONEY2, CALC_FILL)
MONT_R = r
r += 1
put(sw, f"F{r}", "ИТОГО К ОПЛАТЕ, ₽", font=BIG, align=RIGHT, fill=TOT_FILL)
sw.merge_cells(f"F{r}:G{r}")
put(sw, f"H{r}",
    f"=IFERROR(ROUNDUP((H{SUM_POS}+H{ZMER}+H{DOST}+H{POD}+H{MONT_R})/{RULES['okr']},0)*{RULES['okr']},"
    f"ROUND(H{SUM_POS}+H{ZMER}+H{DOST}+H{POD}+H{MONT_R},2))",
    fmt=MONEY2, font=BIG, fill=TOT_FILL, align=RIGHT)
for col in ("I", "J", "K"):
    sw[f"{col}{r}"].fill = TOT_FILL
sw.merge_cells(f"H{r}:K{r}")
TOT = r
dv2 = DataValidation(type="list", formula1='"Да,Нет"', allow_blank=True)
sw.add_data_validation(dv2)
dv2.add(f"E{ZMER}:E{DOST}")
dv2.add(f"E{MONT_P}")

for col, w in {"A": 2.5, "B": 6, "C": 26, "D": 20, "E": 14, "F": 14, "G": 14, "H": 15,
               "I": 3, "J": 3, "K": 3}.items():
    sw.column_dimensions[col].width = w

# ===== Лист КП (клиентское, общее) =====
kp = wb.create_sheet("КП")
kp.sheet_properties.tabColor = "70AD47"
kp.sheet_view.showGridLines = False
put(kp, "B1", "КОММЕРЧЕСКОЕ ПРЕДЛОЖЕНИЕ", font=TITLE, border=False)
kp.merge_cells("B1:I1")
put(kp, "B2", COMP_NAME if COMP_NAME else None, font=BIG, border=False)
kp.merge_cells("B2:I2")
if COMP_SUB:
    put(kp, "B3", COMP_SUB, font=NOTE_FONT, border=False)
    kp.merge_cells("B3:I3")
put(kp, "B4", "Общая стоимость по проектам (агрегатор)", font=NOTE_FONT, border=False)
kp.merge_cells("B4:I4")

KH = 6
for i, h in enumerate(["Проект", "Материалы, ₽", "Фурнитура, ₽", "Услуги, ₽", "Итого, ₽"]):
    put(kp, f"{chr(66 + i)}{KH}", h, fill=HDR_FILL, font=HDR_FONT, align=CTR)
KR0 = KH + 1
for i, p in enumerate(projects):
    r = KR0 + i
    sr = R0 + i  # строка на СВОДЕ
    put(kp, f"B{r}", f"=СВОД!C{sr}")
    put(kp, f"C{r}", f"=СВОД!E{sr}", fmt=MONEY2, align=RIGHT)
    put(kp, f"D{r}", f"=СВОД!F{sr}", fmt=MONEY2, align=RIGHT)
    put(kp, f"E{r}", f"=СВОД!G{sr}", fmt=MONEY2, align=RIGHT)
    put(kp, f"F{r}", f"=СВОД!H{sr}", fmt=MONEY2, align=RIGHT, fill=CALC_FILL)
KN = KR0 + n - 1
put(kp, f"B{KN + 1}", "ИТОГО (товар)", font=LBL, fill=TOT_FILL)
for col in ("C", "D", "E", "F"):
    put(kp, f"{col}{KN + 1}", f"=SUM({col}{KR0}:{col}{KN})", fmt=MONEY2, align=RIGHT, font=LBL, fill=TOT_FILL)

kr = KN + 3
for lab, src in (("Сумма до скидки, ₽", SUM_DO), ("Скидка, ₽", SK_R), ("Сумма со скидкой, ₽", SUM_POS),
                 ("Замер, ₽", ZMER), ("Доставка, ₽", DOST), ("Подъём, ₽", POD), ("Монтаж, ₽", MONT_R)):
    put(kp, f"B{kr}", lab, font=LBL, align=RIGHT)
    kp.merge_cells(f"B{kr}:E{kr}")
    put(kp, f"F{kr}", f"=СВОД!H{src}", fmt=MONEY2, fill=CALC_FILL, align=RIGHT)
    kr += 1
put(kp, f"B{kr}", "ИТОГО К ОПЛАТЕ, ₽", font=BIG, align=RIGHT, fill=TOT_FILL)
kp.merge_cells(f"B{kr}:E{kr}")
put(kp, f"F{kr}", f"=СВОД!H{TOT}", fmt=MONEY2, font=BIG, fill=TOT_FILL, align=RIGHT)
for col in ("A", "B", "C", "D", "E", "F", "G", "H", "I"):
    w = {"A": 2.5, "B": 26, "C": 15, "D": 15, "E": 15, "F": 16, "G": 14, "H": 3, "I": 3}.get(col, 10)
    kp.column_dimensions[col].width = w

# ===== Лист КП МИНИ =====
kpm = wb.create_sheet("КП МИНИ")
kpm.sheet_properties.tabColor = "70AD47"
kpm.sheet_view.showGridLines = False
put(kpm, "B1", "КП МИНИ — сводка для клиента", font=TITLE, border=False)
kpm.merge_cells("B1:F1")
if COMP_NAME:
    put(kpm, "B2", COMP_NAME, font=NOTE_FONT, border=False)
    kpm.merge_cells("B2:F2")

MH = 4
for i, h in enumerate(["Проект", "Итого, ₽"]):
    put(kpm, f"{chr(66 + i)}{MH}", h, fill=HDR_FILL, font=HDR_FONT, align=CTR)
MR0 = MH + 1
for i, p in enumerate(projects):
    r = MR0 + i
    sr = R0 + i
    put(kpm, f"B{r}", f"=СВОД!C{sr}")
    put(kpm, f"C{r}", f"=СВОД!H{sr}", fmt=MONEY2, align=RIGHT)
MN = MR0 + n - 1
put(kpm, f"B{MN + 1}", "Товар итого", font=LBL, fill=TOT_FILL)
put(kpm, f"C{MN + 1}", f"=СВОД!H{RT}", fmt=MONEY2, font=LBL, fill=TOT_FILL, align=RIGHT)

mr = MN + 3
for lab, src in (("Сумма до скидки, ₽", SUM_DO), ("Скидка, ₽", SK_R), ("Сумма со скидкой, ₽", SUM_POS),
                 ("Замер, ₽", ZMER), ("Доставка, ₽", DOST), ("Подъём, ₽", POD), ("Монтаж, ₽", MONT_R)):
    put(kpm, f"B{mr}", lab, font=LBL, align=RIGHT)
    put(kpm, f"C{mr}", f"=СВОД!H{src}", fmt=MONEY2, align=RIGHT, fill=CALC_FILL)
    mr += 1
put(kpm, f"B{mr}", "ИТОГО К ОПЛАТЕ, ₽", font=BIG, align=RIGHT, fill=TOT_FILL)
put(kpm, f"C{mr}", f"=СВОД!H{TOT}", fmt=MONEY2, font=BIG, fill=TOT_FILL, align=RIGHT)
for col, w in {"A": 2.5, "B": 24, "C": 16, "D": 3, "E": 3, "F": 3}.items():
    kpm.column_dimensions[col].width = w

wb.calculation.fullCalcOnLoad = True
wb.properties.creator = "mineshanya"
wb.properties.lastModifiedBy = "mineshanya"
wb.save(OUT)
print(f"Сохранено: {OUT}")
print(f"Проектов: {n}")
for p in projects:
    print(f"  - {p['name']}: мат={p['mat']}, фур={p['fur']}, усл={p['usl']}")
print(f"Листы: {wb.sheetnames}")