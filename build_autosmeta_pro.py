# -*- coding: utf-8 -*-
"""Генератор книги «АвтоСмета Pro» (файл АвтоСмета_Pro.xlsx).
Вся документация: ТЗ_АвтоСмета_Pro.md (текущее состояние проекта)."""
import os
import sys
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.table import Table
from openpyxl.worksheet.filters import (AutoFilter, FilterColumn, CustomFilter,
                                        CustomFilters)
from openpyxl.worksheet.formula import ArrayFormula
from openpyxl.worksheet.properties import PageSetupProperties
from openpyxl.worksheet.page import PageMargins
from openpyxl.formatting.rule import FormulaRule, Rule
from openpyxl.styles.differential import DifferentialStyle
from openpyxl.workbook.defined_name import DefinedName

HERE = os.path.dirname(os.path.abspath(__file__))
TARGET = sys.argv[1] if len(sys.argv) > 1 else "full"  # full — полная книга; price — ПРАЙС.xlsx; order — шаблон заказа
if TARGET == "price":
    OUT = os.path.join(HERE, "Собранная смета", "ПРАЙС.xlsx")
elif TARGET == "order":
    # Шаблон заказа живёт в КОРНЕ проекта (не в «Собранная смета»): PQ сканирует
    # «Собранная смета» и должен брать там все файлы «АвтоСмета_Pro*» без исключений.
    OUT = os.path.join(HERE, "АвтоСмета_Pro_Проект.xlsx")
else:
    OUT = os.path.join(HERE, "Собранная смета", "АвтоСмета_Pro.xlsx")
BASE_DIR = os.path.join(HERE, "База артикулов материалов")

# ------------------------------------- цветовая система (стандартная тема Office)
HDR_FILL  = PatternFill("solid", fgColor="4472C4")
HDR_FONT  = Font(bold=True, color="FFFFFF", size=10)
IN_FILL   = PatternFill("solid", fgColor="FFF2CC")
CALC_FILL = PatternFill("solid", fgColor="F2F2F2")
TOT_FILL  = PatternFill("solid", fgColor="DDEBF7")
NOTE_FONT = Font(italic=True, size=9, color="808080")
TITLE     = Font(bold=True, size=14)
LBL       = Font(bold=True, size=10)

thin = Side(style="thin", color="000000")
BORD = Border(left=thin, right=thin, top=thin, bottom=thin)

# Денежный формат «3 390 099,00 ₽»: не более ДВУХ условных секций (три делают файл
# негодным к открытию), группы разрядов — литеральные NBSP (U+00A0); ограничения — ТЗ §14.
MONEY2 = '[>=1000000]###\u00a0###\u00a0###.00"\u00a0₽";[>=1000]###\u00a0###.00"\u00a0₽";#,##0.00"\u00a0₽"'
PCT    = '0"%"'
QTY    = 'General'
DATEF  = 'dd.mm.yyyy'
PCT1   = '0.0%'

RIGHT = Alignment(horizontal="right", vertical="center")
CTR   = Alignment(horizontal="center", vertical="center")
TOPL  = Alignment(horizontal="center", vertical="top")

# ------------------------------------- раскладка строк (сетка БЕЗ пустых строк между разделами)
# Ёмкость блоков ПРАЙСА/КОНВЕРТАТОРА — от числа строк CSV + запас, но не менее MIN_BLOCK_ROWS
# (вычисляется после чтения CSV, см. «раскладка блоков» ниже). Ёмкость блоков позиций СМЕТА/КП —
# фиксированная (SM_MAT_N/SM_FUR_N/SM_USL_N); все итоговые строки и ссылки КП выводятся от них.
SM_MAT_N, SM_FUR_N, SM_USL_N = 15, 20, 10
# СМЕТА: три блока позиций (без gaps) + промежуточные итоги + дополнительные услуги
S1_T, S1_H, S1_1 = 6, 7, 8                        # МАТЕРИАЛЫ (строка 5 — пустая синяя, единство стиля)
S1_N = S1_1 + SM_MAT_N - 1
S2_T, S2_H, S2_1 = S1_N + 1, S1_N + 2, S1_N + 3   # ФУРНИТУРА
S2_N = S2_1 + SM_FUR_N - 1
S3_T, S3_H, S3_1 = S2_N + 1, S2_N + 2, S2_N + 3   # УСЛУГИ
S3_N = S3_1 + SM_USL_N - 1
S_SUM_T = S3_N + 1                                # титул промежуточных итогов
S_SUM_1, S_SUM_2, S_SUM_3, S_SUM_4 = range(S_SUM_T + 1, S_SUM_T + 5)
#   S_SUM_1 стоимость проекта (все три позиции) · S_SUM_2 скидка % ·
#   S_SUM_3 скидка ₽ (СО ЗНАКОМ МИНУС) · S_SUM_4 со скидкой
S_OB_T = S_SUM_4 + 1                              # титул дополнительных услуг
S_OB_1, S_OB_2, S_OB_3, S_OB_4, S_OB_5 = range(S_OB_T + 1, S_OB_T + 6)
#   S_OB_1 замер · S_OB_2 доставка · S_OB_3 подъём · S_OB_4 монтаж % · S_OB_5 монтаж ₽
S_TOT = S_OB_5 + 1                                # ИТОГО К ОПЛАТЕ
S_NOTE = S_TOT + 3                                # примечание листа (под рамкой)
# КП: зеркало сметы. Шапка компании — 4 строки (титул, наименование, адрес+ИНН, телефон·
# e-mail·контактное лицо) + клиент/дата (строки 5–6); блок начинается со строки 8 (решение
# владельца 20.12.2026).
K1_T, K1_H, K1_1 = 8, 9, 10
K1_N = K1_1 + SM_MAT_N - 1
K2_T, K2_H, K2_1 = K1_N + 1, K1_N + 2, K1_N + 3
K2_N = K2_1 + SM_FUR_N - 1
K3_T, K3_H, K3_1 = K2_N + 1, K2_N + 2, K2_N + 3
K3_N = K3_1 + SM_USL_N - 1
K_SUM_T = K3_N + 1                                # титул; строки K_SUM_T+1..+2 (стоимость/скидка)
K_OB_T = K_SUM_T + 4                              # титул; строки K_OB_T+1..+4 (замер/доставка/подъём/монтаж)
K_TOT = K_OB_T + 5                                # ИТОГО К ОПЛАТЕ
K_INFO = K_TOT + 3                                # плашка реквизитов компании (4 строки)
# СПРАВОЧНИКИ (правила зон — ТЗ §4): область списка (границы = именованный диапазон) =
# число значений + SPR_RESERVE строк, но не менее SPR_MIN_ROWS строк всего; концы зон
# считает spr_end().
SPR_1 = 5          # первая строка значений (строка 4 — имена диапазонов)
SPR_RESERVE = 10   # запас строк
SPR_MIN_ROWS = 15  # минимальная высота области (всего строк)


def spr_end(n):
    """Последняя строка области для n значений: значения + запас, но не менее SPR_MIN_ROWS."""
    return SPR_1 + max(n + SPR_RESERVE, SPR_MIN_ROWS) - 1


def load_articles(fname):
    """Списки артикулов из папки «База артикулов материалов» (utf-8); если файла нет — пустой список."""
    path = os.path.join(BASE_DIR, fname)
    if os.path.exists(path):
        with open(path, encoding="utf-8-sig") as f:
            return [ln.strip() for ln in f if ln.strip()]
    return []


# Артикулы — единственный источник: txt-файлы «Базы артикулов материалов» (свой файл на бренд)
ART_EGGER = load_articles("Артикулы Egger.txt")
ART_KRON = load_articles("Артикулы Kronospan.txt")
ART_NCS = load_articles("Артикулы NCS.txt")
ART_RAL = load_articles("Артикулы RAL.txt")
ART_ADET = load_articles("Артикулы Adilet.txt")
ART_TSS_SMART = load_articles("Артикулы TSS Sm'art.txt")
ART_TSS_CLEAF = load_articles("Артикулы TSS Cleaf.txt")
ART_AGT = load_articles("Артикулы AGT.txt")
ART_AGT_SUPRAMAT = load_articles("Артикулы AGT Supramat.txt")
ART_EVOGLOSS = load_articles("Артикулы Evogloss.txt")
ART_EP_TOP = load_articles("Артикулы Egger PerfectSense Top.txt")
ART_EP_SMART = load_articles("Артикулы Egger PerfectSense Smart.txt")
ART_HDF = load_articles("Артикулы ХДФ.txt")

# ------------------------------------- Данные каталога
# Единственный источник данных — CSV-файлы «Базы каталога» и txt-файлы артикулов (§15.1 ТЗ);
# отсутствующий CSV создаётся пустым — проект пересобирается пустым (блоки с запасом строк
# под ручной ввод).
ITEMS_PLATE = []   # ПРАЙС МАТЕРИАЛЫ: (вид, бренд, вариант, толщина, наценка_%)
ITEMS_FURN = []    # ФУРНИТУРА: (наименование, тип, артикул, ед, закупка, нац_%, фикс, да/нет)
ITEMS_USL = []     # УСЛУГИ: сетка как у ФУРНИТУРЫ
CONV_ITEMS = []    # КОНВЕРТАТОР: (раздел, наименование, ед закупки, тип пересчёта, ш, д, упак, цена, отход)
SAMPLE_MAT = []    # демо-строки СМЕТЫ: (применение, наименование/тип, артикул, кол-во)
SAMPLE_FURN = []
SAMPLE_USL = []

# ------------------------------------- Каталог из CSV-файлов папки «База каталога» (§15.1 ТЗ)
# Файлы: КОНВЕРТАТОР.csv, ПРАЙС_МАТЕРИАЛЫ.csv, ПРАЙС_ФУРНИТУРА.csv, ПРАЙС_УСЛУГИ.csv,
# СМЕТА_ДЕМО.csv, Настройки.csv. Отсутствующий файл создаётся ПУСТЫМ (только заголовки).
# Разделитель «;» (или «,»), кодировки utf-8/cp1251.
CAT_DIR = os.path.join(HERE, "База каталога")

MAT_H = ["Вид", "Бренд", "Вариант", "Толщина, мм", "Наценка, %"]
FUR_H = ["Наименование", "Тип", "Артикул", "Закупка, ₽", "Ед",
         "Наценка, %", "Фикс, ₽", "Наценка (Да/Нет)"]
CONV_H = ["Раздел", "Наименование", "Ед. закупки", "Ширина, мм", "Длина, мм",
          "Кол-во в упак.", "Цена за ед. закупки, ₽", "Отход, %"]
SM_H = ["Блок", "Применение", "Наименование", "Артикул", "Кол-во"]
SET_H = ["Параметр", "Значение"]


def _csv_write(fname, headers, rows):
    with open(os.path.join(CAT_DIR, fname), "w", encoding="utf-8-sig", newline="") as f:
        f.write(";".join(headers) + "\n")
        for row in rows:
            f.write(";".join("" if v is None else str(v) for v in row) + "\n")


def _csv_read(fname, headers):
    path = os.path.join(CAT_DIR, fname)
    if not os.path.exists(path):
        return None
    lines = None
    for enc in ("utf-8-sig", "cp1251"):
        try:
            with open(path, encoding=enc) as f:
                lines = [ln.rstrip("\r\n") for ln in f if ln.strip()]
            break
        except UnicodeDecodeError:
            continue
    if lines is None:
        raise SystemExit(f"{fname}: не удалось прочитать (ожидаются utf-8 или cp1251)")
    sep = ";" if ";" in lines[0] else ","
    if [h.strip() for h in lines[0].split(sep)] != headers:
        raise SystemExit(f"{fname}: заголовки не совпадают; ожидалось: {headers}")
    rows = []
    for ln in lines[1:]:
        cells = [c.strip() for c in ln.split(sep)]
        if not any(cells):
            continue
        rows.append(cells)
    return rows


def _num(s):
    s = s.strip()
    if s == "":
        return None
    try:
        return int(s)
    except ValueError:
        pass
    try:
        return float(s)
    except ValueError:
        return float(s.replace(",", "."))


os.makedirs(CAT_DIR, exist_ok=True)

for _fname, _hdrs in (("КОНВЕРТАТОР.csv", CONV_H), ("ПРАЙС_МАТЕРИАЛЫ.csv", MAT_H),
                      ("ПРАЙС_ФУРНИТУРА.csv", FUR_H), ("ПРАЙС_УСЛУГИ.csv", FUR_H),
                      ("СМЕТА_ДЕМО.csv", SM_H), ("Настройки.csv", SET_H)):
    if not os.path.exists(os.path.join(CAT_DIR, _fname)):
        _csv_write(_fname, _hdrs, [])

# Чтение каталога из CSV
_r = _csv_read("КОНВЕРТАТОР.csv", CONV_H)
if _r is not None:
    CONV_ITEMS = [(a, b, c, _num(d), _num(e), _num(f), _num(g), _num(h)) for (a, b, c, d, e, f, g, h) in _r]
_r = _csv_read("ПРАЙС_МАТЕРИАЛЫ.csv", MAT_H)
if _r is not None:
    ITEMS_PLATE = [(a, b, c, _num(d), _num(e)) for (a, b, c, d, e) in _r]
_r = _csv_read("ПРАЙС_ФУРНИТУРА.csv", FUR_H)
if _r is not None:
    # порядок кортежа билдера: (имя, тип, артикул, ед, закупка, нац, фикс, да/нет)
    ITEMS_FURN = [(a, b, c, e, _num(d), _num(f), _num(g), h) for (a, b, c, d, e, f, g, h) in _r]
    # Позиции одного типа — подряд (стабильная группировка по типу; порядок типов — по
    # первому появлению в каталоге, внутри типа — порядок каталога). Нужно для каскада
    # наименований СМЕТЫ: список ищется прямо по блоку ФУРНИТУРА ПРАЙСА (INDEX+MATCH по
    # первой позиции типа, высота группы — COUNTIF; OFFSET по непрерывной группе).
    # Петля и Направляющие в каталоге уже идут первыми подряд — их порядок не меняется.
    _type_first = {}
    for _it in ITEMS_FURN:
        _type_first.setdefault(_it[1], len(_type_first))
    ITEMS_FURN.sort(key=lambda _it: _type_first[_it[1]])
_r = _csv_read("ПРАЙС_УСЛУГИ.csv", FUR_H)
if _r is not None:
    ITEMS_USL = [(a, b, c, e, _num(d), _num(f), _num(g), h) for (a, b, c, d, e, f, g, h) in _r]
_r = _csv_read("СМЕТА_ДЕМО.csv", SM_H)
if _r is not None:
    SAMPLE_MAT = [(a, b, c, _num(e)) for (blk, a, b, c, e) in _r if blk == "МАТЕРИАЛЫ"]
    SAMPLE_FURN = [(a, b, c, _num(e)) for (blk, a, b, c, e) in _r if blk == "ФУРНИТУРА"]
    SAMPLE_USL = [(a, b, c, _num(e)) for (blk, a, b, c, e) in _r if blk == "УСЛУГИ"]

# ------------------------------------- Правила каталога: типы, согласованность, ширины (§15.1 ТЗ)
# ФУРНИТУРА: список типов ФУРНИТУРЫ — DV «Применение» в СМЕТЕ и DV столбца D ПРАЙСА (Спис_Тип).
# Новый тип — одно значение здесь; позиции типа — в каталоге ПРАЙС_ФУРНИТУРА.csv (строки
# одного типа в блоке ПРАЙСА должны идти подряд — группировка при чтении каталога).
FURN_TYPES = ["Петля", "Направляющие", "Ручка", "Штанга", "Вешало", "Навес", "Опора",
              "Кромка", "Профиль", "Лента", "Ящик", "Крепёж", "Электрика", "Купе"]


def _plate_name(vid, brand, var, thr):
    """Наименование плиты — как его собирает формула столбца C блока МАТЕРИАЛЫ ПРАЙСА (§6.1)."""
    vid = str(vid).strip()
    i = vid.find(" ")
    first, rest = (vid[:i], vid[i + 1:].strip()) if i >= 0 else (vid, "")
    try:
        thr_s = str(int(thr)) if float(thr) == int(float(thr)) else str(thr)
    except (TypeError, ValueError):
        thr_s = str(thr)
    parts = [first, f"{thr_s} мм"] + ([rest] if rest else [])
    b = "" if brand is None else str(brand).strip()
    if b and b != "—":
        parts.append(b)
    name = " ".join(p for p in parts if p)
    if str(var).strip() == "склейка":
        name += " (склейка)"
    return name


_PLATE_NAMES = {_plate_name(*row[:4]) for row in ITEMS_PLATE}
_FURN_NAMES = {it[0] for it in ITEMS_FURN}
_USL_NAMES = {it[0] for it in ITEMS_USL}

# Правило владельца: демо-расчёт СМЕТЫ и строки «Фурнитура» КОНВЕРТАТОРА ссылаются только на
# позиции, существующие в каталоге ПРАЙСА. Удалённая/опечатанная позиция = ошибка сборки:
# иначе строка молча обнулится (ВПР не найдёт наименование) и контрольные значения «поплывут».
_incons = []
for _s in SAMPLE_MAT:
    if _s[1] not in _PLATE_NAMES:
        _incons.append(f"демо МАТЕРИАЛЫ: «{_s[1]}» — нет в каталоге ПРАЙСА")
for _s in SAMPLE_FURN:
    if _s[1] not in _FURN_NAMES:
        _incons.append(f"демо ФУРНИТУРА: «{_s[1]}» — нет в каталоге ПРАЙСА")
for _s in SAMPLE_USL:
    if _s[1] not in _USL_NAMES:
        _incons.append(f"демо УСЛУГИ: «{_s[1]}» — нет в каталоге ПРАЙСА")
for _row in CONV_ITEMS:
    if str(_row[0]).strip() == "Фурнитура" and _row[1] not in _FURN_NAMES:
        _incons.append(f"КОНВЕРТАТОР: «{_row[1]}» — нет в каталоге ПРАЙС ФУРНИТУРА")
if _incons:
    raise SystemExit("Несогласованность демо/КОНВЕРТАТОРА с каталогом ПРАЙСА:\n  " + "\n  ".join(_incons))


# Ширины столбцов с данными — от фактического содержимого (правило владельца: колонка с данными
# всегда шире самого длинного значения; во всём файле жёстко проверяет accept_check.py).
# Кириллический знак шире «эталочного» нуля Excel (замер AutoFit ≈ длина×1.05+2), поэтому
# коэффициент 1.05 + запас 3 — с зазором на рендер.
def _fit_w(texts):
    return round(max((len(str(t)) for t in texts), default=0) * 1.05 + 3)


_ALL_NAMES = ([it[0] for it in ITEMS_FURN] + [it[0] for it in ITEMS_USL] + list(_PLATE_NAMES))
_W_NAME = _fit_w(_ALL_NAMES)                                           # ПРАЙС C; СМЕТА/КП D — наименования
_W_PRIM = _fit_w(FURN_TYPES + ["Корпус", "Фасады", "Вставка", "Задняя Стенка", "—"])   # СМЕТА/КП C — Применение
_W_CONV = _fit_w([it[1] for it in CONV_ITEMS])                         # КОНВЕРТАТОР D — наименования

# ------------------------------------- Раскладка блоков ПРАЙСА и КОНВЕРТАТОРА (§6, §15.1 ТЗ)
# Ёмкость блока = число строк данных (CSV) + запас, но НЕ МЕНЕЕ MIN_BLOCK_ROWS строк всего.
# Своя цифра на каждый блок; блоки идут подряд, между ними одна пустая строка-разделитель
# (титул следующего блока = конец предыдущего + 2).
RESERVE_ROWS = 5        # запас строк под новые позиции (блоки ПРАЙСА)
CONV_RESERVE_ROWS = 10  # запас КОНВЕРТАТОРА
MIN_BLOCK_ROWS = 15     # минимальная ёмкость блока (данные + резерв)


def _block_rows(n, reserve=RESERVE_ROWS):
    return max(n + reserve, MIN_BLOCK_ROWS)


# ПРАЙС разделён на 3 листа (решение владельца 20.12.2026): МАТЕРИАЛЫ, ФУРНИТУРА, УСЛУГИ.
# Раскладка каждого листа одинакова: титул (1), плашка наценки (2), пустая (3),
# титул блока (4), шапка (5), данные (6..). В заказе — те же три листа-слепка.
P0_T, P0_H, P0_1 = 4, 5, 6
P0_N = P0_1 + _block_rows(len(ITEMS_PLATE)) - 1
P1_T, P1_H, P1_1 = 4, 5, 6
P1_N = P1_1 + _block_rows(len(ITEMS_FURN)) - 1
P2_T, P2_H, P2_1 = 4, 5, 6
P2_N = P2_1 + _block_rows(len(ITEMS_USL)) - 1
# КОНВЕРТАТОР
C_HDR, C_1 = 4, 5
C_N = C_1 + _block_rows(len(CONV_ITEMS), CONV_RESERVE_ROWS) - 1

R_MAT  = f"'МАТЕРИАЛЫ'!$C${P0_1}:$N${P0_N}"
R_PR1  = f"'ФУРНИТУРА'!$C${P1_1}:$O${P1_N}"
R_PR2  = f"'УСЛУГИ'!$C${P2_1}:$O${P2_N}"
CONV_NAME  = f"'КОНВЕРТАТОР'!$D${C_1}:$D${C_N}"
CONV_PRICE = f"'КОНВЕРТАТОР'!$N${C_1}:$N${C_N}"
CONV_UNIT  = f"'КОНВЕРТАТОР'!$L${C_1}:$L${C_N}"

print(f"Ёмкость блоков (минимум {MIN_BLOCK_ROWS}): МАТЕРИАЛЫ {P0_N - P0_1 + 1} (данных {len(ITEMS_PLATE)}), "
      f"ФУРНИТУРА {P1_N - P1_1 + 1} (данных {len(ITEMS_FURN)}), "
      f"УСЛУГИ {P2_N - P2_1 + 1} (данных {len(ITEMS_USL)}), "
      f"КОНВЕРТАТОР {C_N - C_1 + 1} (данных {len(CONV_ITEMS)})")

PLATE_HEADERS = ["№", "Наименование", "Вид", "Бренд", "Вариант", "Толщина, мм",
                 "Ед. изм.", "Закупка (раб.), ₽", "Наценка, % (сверх базы)",
                 "Итого наценка, %", "Цена клиента, ₽", "Маржа, ₽", "Маржа, %"]
PR_HEADERS = ["№", "Наименование", "Тип", "Артикул", "Закупка, ₽", "Закупка (раб.), ₽",
              "Ед. изм.", "Наценка, % (сверх базы)", "Итого наценка, %",
              "Наценка фикс, ₽", "Наценка", "Цена клиента, ₽", "Маржа, ₽", "Маржа, %"]
SM_HEADERS = ["№", "Применение", "Наименование", "Артикул", "Ед. изм.", "Кол-во",
              "Цена клиента, ₽", "Сумма, ₽", "Закупка (раб.), ₽", "Маржа, ₽"]
KP_HEADERS = ["№", "Применение", "Наименование", "Артикул", "Ед. изм.", "Кол-во",
              "Цена, ₽", "Сумма, ₽"]
CV_HEADERS = ["№", "Раздел", "Наименование", "Ед. закупки", "Тип пересчёта", "Ширина, мм",
              "Длина, мм", "Кол-во в упак.", "Цена за ед. закупки, ₽", "Отход, %",
              "Рабочая ед.", "Коэфф. пересчёта", "Цена за раб. ед., ₽"]


def put(ws, addr, value, fmt=None, fill=None, font=None, align=None, border=True):
    c = ws[addr]
    c.value = value
    if fmt:    c.number_format = fmt
    if fill:   c.fill = fill
    if font:   c.font = font
    if align:  c.alignment = align
    if border: c.border = BORD
    return c


def header_row(ws, row, titles, c1=2, val=CTR, wrap=False):
    # перенос текста в ячейках-заголовках (строки высотой 30)
    if wrap:
        val = Alignment(horizontal=val.horizontal, vertical=val.vertical, wrap_text=True)
    for i, t in enumerate(titles):
        put(ws, f"{chr(64 + c1 + i)}{row}", t, fill=HDR_FILL, font=HDR_FONT, align=val)


def widths(ws, spec):
    for col, w in spec.items():
        ws.column_dimensions[col].width = w


def print_setup(ws, area, orient="portrait"):
    # единые настройки печати — область, A4, вписывание по ширине, поля
    ws.page_setup.paperSize = 9
    ws.page_setup.orientation = orient
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
    ws.print_options.horizontalCentered = True
    ws.page_margins = PageMargins(left=0.3937, right=0.3937, top=0.3937, bottom=0.3937,
                                  header=0.3937, footer=0.3937)  # поля 1 см везде (гайдлайн 20.12.2026)
    ws.print_area = area


def dv_list(ws, source, rng, free_input=True):
    dv = DataValidation(type="list", formula1=source, allow_blank=True)
    if free_input:
        dv.showErrorMessage = False
    ws.add_data_validation(dv)
    dv.add(rng)


def fill_ring(ws, r1, r2, c1, c2):
    for r in range(r1, r2 + 1):
        for ci in (c1, c2):
            ws[f"{chr(64 + ci)}{r}"].fill = HDR_FILL
    for r in (r1, r2):
        for ci in range(c1, c2 + 1):
            ws[f"{chr(64 + ci)}{r}"].fill = HDR_FILL


def block_title(ws, row, label, c1=2, c2=14):
    put(ws, f"{chr(64 + c1)}{row}", label, fill=HDR_FILL, font=HDR_FONT, align=CTR)
    ws.merge_cells(f"{chr(64 + c1)}{row}:{chr(64 + c2)}{row}")


wb = Workbook()

# =============================================================== 1. КП
kp = wb.active
kp.title = "КП"
kp.sheet_properties.tabColor = "70AD47"
kp.sheet_view.showGridLines = False

put(kp, "B1", "КОММЕРЧЕСКОЕ ПРЕДЛОЖЕНИЕ", font=TITLE, border=False)
kp.merge_cells("B1:I1")
put(kp, "B2", "=НазваниеКомпании", font=Font(bold=True, size=12), border=False)
kp.merge_cells("B2:I2")
# Шапка компании (решение владельца 20.12.2026): строка 3 — адрес и ИНН в одной строке
# через разделитель; строка 4 — телефон · e-mail · контактное лицо.
put(kp, "B3", '=АдресКомпании&"  ·  ИНН "&ИННКомпании', font=NOTE_FONT, border=False)
kp["B3"].alignment = Alignment(vertical="center", horizontal="left")
kp.merge_cells("B3:I3")
put(kp, "B4", '=ТелефонКомпании&"  ·  "&ПочтаКомпании&"  ·  "&КонтактноеЛицо',
    font=NOTE_FONT, border=False)
kp["B4"].alignment = Alignment(vertical="center", horizontal="left")
kp.merge_cells("B4:I4")
# Шапка — пары «метка: значение» в объединённых ячейках (в узких колонках метки обрезаются).
put(kp, "B5", '="Клиент: "&СМЕТА!$D$2', font=Font(size=10), border=False)
kp.merge_cells("B5:D5")
put(kp, "E5", '="Объект: "&СМЕТА!$H$2', font=Font(size=10), border=False)
kp.merge_cells("E5:I5")
# Дата — без TEXT(...;"dd.mm.yyyy"): в русской локали Excel TEXT печатает латинский формат
# литералом; сборка из DAY/MONTH/YEAR с форматом «00» не зависит от локали (ТЗ §14).
def _date_str(cell):
    return (f'TEXT(DAY({cell}),"00")&"."&TEXT(MONTH({cell}),"00")&"."&YEAR({cell})')

put(kp, "B6", f'="Дата: "&{_date_str("СМЕТА!$D$3")}', font=Font(size=10), border=False)
kp.merge_cells("B6:D6")
put(kp, "E6", '="Заказ №: "&СМЕТА!$H$3', font=Font(size=10), border=False)
kp.merge_cells("E6:F6")
put(kp, "G6", f'="Действ. до: "&{_date_str("(СМЕТА!$D$3+СрокКП)")}', font=Font(size=10), border=False)
kp.merge_cells("G6:I6")

fill_ring(kp, 7, K_TOT + 1, 1, 10)   # A..J; верх — пустая строка 7

KP_SECTIONS = [
    ("МАТЕРИАЛЫ",  K1_T, K1_H, K1_1, K1_N, S1_1),
    ("ФУРНИТУРА",  K2_T, K2_H, K2_1, K2_N, S2_1),
    ("УСЛУГИ",     K3_T, K3_H, K3_1, K3_N, S3_1),
]

for label, t, hdr, k1, kn, s1 in KP_SECTIONS:
    block_title(kp, t, label, 2, 9)
    header_row(kp, hdr, KP_HEADERS)
    sn = s1 + (kn - k1)
    b = s1 - 1
    # Условие видимости строки в КП — сумма позиции (столбец I СМЕТА): наименование без
    # количества/суммы клиенту не показывается. Условие одно для всех столбцов;
    # SUMPRODUCT(--(...<>"")) надёжно считает формулы, вернувшие "", как пустые.
    rng_c = f"'СМЕТА'!$I${s1}:$I${sn}"
    for i in range(kn - k1 + 1):
        r = k1 + i
        put(kp, f"B{r}",
            f'=IF(ROW()-ROW($B${hdr})>SUMPRODUCT(--({rng_c}<>"")),"",'
            f'ROW()-ROW($B${hdr}))', align=CTR)
        for col, fmt, align in (("C", None, None), ("D", None, None), ("E", None, CTR),
                                ("F", None, CTR), ("G", QTY, CTR),
                                ("H", MONEY2, RIGHT), ("I", MONEY2, RIGHT)):
            rng = f"'СМЕТА'!${col}${s1}:${col}${sn}"
            # Пустая ячейка через INDEX даёт 0 — оборачиваем: пусто остаётся пустым
            # (отсутствующие применение/артикул — не ошибка и не ноль).
            inner = (f'INDEX({rng},SMALL(IF({rng_c}<>"",ROW({rng_c})-{b}),{i + 1}))')
            formula = (f'=IF({i + 1}>SUMPRODUCT(--({rng_c}<>"")),"",'
                       f'IF({inner}="","",{inner}))')
            c = kp[f"{col}{r}"]
            c.value = ArrayFormula(ref=f"{col}{r}", text=formula)
            if fmt:
                c.number_format = fmt
            if align:
                c.alignment = align
            c.border = BORD

# Порядок блоков итогов — как в СМЕТЕ: сначала промежуточные итоги, затем дополнительные услуги.
# Подписи — слиянием во всю ширину таблицы (начинается с B), значения — в H:I; блок итогов
# визуально сходится с верхней частью документа, ячейки подписей обводятся целиком.
KP_LABEL_COLS = ("B", "C", "D", "E", "F", "G")   # подписи B:G, значения H:I
block_title(kp, K_SUM_T, "ПРОМЕЖУТОЧНЫЕ ИТОГИ", 2, 9)
KP_SUM = [
    (K_SUM_T + 1, "Итого до скидки, ₽", f"=IF(СМЕТА!$I${S_SUM_1}>0,СМЕТА!$I${S_SUM_1},\"\")", MONEY2),
    # скидка — в подписи процент клиента динамически из СМЕТА; значение из СМЕТА (уже со знаком минус)
    (K_SUM_T + 2, f'="Скидка "&СМЕТА!$I${S_SUM_2}&" %, ₽"',
     f"=СМЕТА!$I${S_SUM_3}", MONEY2),
    (K_SUM_T + 3, "Итого со скидкой, ₽",
     f"=СМЕТА!$I${S_SUM_4}", MONEY2),
]
for r, label, formula, fmt in KP_SUM:
    for col in KP_LABEL_COLS:
        put(kp, f"{col}{r}", None, border=True)
    put(kp, f"B{r}", label, font=LBL, align=RIGHT)
    kp.merge_cells(f"B{r}:G{r}")
    put(kp, f"H{r}", formula, fmt=fmt, align=RIGHT)
    kp.merge_cells(f"H{r}:I{r}")

block_title(kp, K_OB_T, "ДОПОЛНИТЕЛЬНЫЕ УСЛУГИ", 2, 9)
KP_OB = [
    (K_OB_T + 1, "Замер, ₽",    f"=IF(СМЕТА!$I${S_OB_1}>0,СМЕТА!$I${S_OB_1},\"\")"),
    (K_OB_T + 2, "Доставка, ₽", f"=IF(СМЕТА!$I${S_OB_2}>0,СМЕТА!$I${S_OB_2},\"\")"),
    (K_OB_T + 3, "Подъём, ₽",   f"=IF(СМЕТА!$I${S_OB_3}>0,СМЕТА!$I${S_OB_3},\"\")"),
    (K_OB_T + 4, "Монтаж, ₽",   f"=IF(СМЕТА!$I${S_OB_5}>0,СМЕТА!$I${S_OB_5},\"\")"),
]
for r, label, formula in KP_OB:
    for col in KP_LABEL_COLS:
        put(kp, f"{col}{r}", None, border=True)
    put(kp, f"B{r}", label, font=LBL, align=RIGHT)
    kp.merge_cells(f"B{r}:G{r}")
    put(kp, f"H{r}", formula, fmt=MONEY2, align=RIGHT)
    kp.merge_cells(f"H{r}:I{r}")
put(kp, f"B{K_TOT}", "ИТОГО К ОПЛАТЕ, ₽", font=Font(bold=True, size=12), align=RIGHT, fill=TOT_FILL)
for col in ("C", "D", "E", "F", "G"):
    kp[f"{col}{K_TOT}"].border = BORD
    kp[f"{col}{K_TOT}"].fill = TOT_FILL
kp.merge_cells(f"B{K_TOT}:G{K_TOT}")
put(kp, f"H{K_TOT}", f"=СМЕТА!$I${S_TOT}", fmt=MONEY2, font=Font(bold=True, size=12), align=RIGHT, fill=TOT_FILL)
kp[f"I{K_TOT}"].fill = TOT_FILL
kp.merge_cells(f"H{K_TOT}:I{K_TOT}")

# Реквизиты компании на КП НЕ выводятся (решение владельца 20.12.2026):
# они живут только на листе «Настройки»; на КП — только заголовок мастерской вверху.
print_setup(kp, f"A1:J{K_TOT + 1}")

widths(kp, {"A": 2.5, "B": 5, "C": _W_PRIM, "D": _W_NAME, "E": 22, "F": 11, "G": 9, "H": 13,
            "I": 14, "J": 2.5})   # C/D — от содержимого; F — 11: шапка «Ед. изм.» (8 знаков)


def _kp_table(name, ref):
    tb = Table(displayName=name, ref=ref)
    af = AutoFilter(ref=ref)
    af.filterColumn = [FilterColumn(colId=0, customFilters=CustomFilters(
        customFilter=[CustomFilter(operator="greaterThan", val="0")]))]
    tb.autoFilter = af
    kp.add_table(tb)


_kp_table("Таб_КП_МАТ", f"B{K1_H}:I{K1_N}")
_kp_table("Таб_КП_ФУР", f"B{K2_H}:I{K2_N}")
_kp_table("Таб_КП_УСЛ", f"B{K3_H}:I{K3_N}")
for _k1, _kn in ((K1_1, K1_N), (K2_1, K2_N), (K3_1, K3_N)):
    kp.conditional_formatting.add(
        f"B{_k1}:I{_kn}",
        FormulaRule(formula=[f'$B{_k1}=""'], stopIfTrue=False,
                    font=Font(color="FFFFFF"),
                    fill=PatternFill("solid", bgColor="FFFFFF"),
                    border=Border()))

# =============================================================== 1b. КП МИНИ
# Компактная сводка по проекту — первый лист книги. Шапка — как у листа КП; все значения
# — ссылки на СМЕТА (лист не вводят руками: изменилась смета — сводка пересчиталась сама).
kpm = wb.create_sheet("КП МИНИ", 0)
kpm.sheet_properties.tabColor = "A9D08E"
kpm.sheet_view.showGridLines = False

# Шапка — строки 1–6 (титул, наименование, адрес+ИНН, телефон·e-mail·контакт, клиент, дата);
# компановка под узкую сетку B..H (решение владельца 20.12.2026)
put(kpm, "B1", "КОММЕРЧЕСКОЕ ПРЕДЛОЖЕНИЕ", font=TITLE, border=False)
kpm.merge_cells("B1:H1")
put(kpm, "B2", "=НазваниеКомпании", font=Font(bold=True, size=12), border=False)
kpm.merge_cells("B2:H2")
put(kpm, "B3", '=АдресКомпании&"  ·  ИНН "&ИННКомпании', font=NOTE_FONT, border=False)
kpm["B3"].alignment = Alignment(vertical="center", horizontal="left")
kpm.merge_cells("B3:H3")
put(kpm, "B4", '=ТелефонКомпании&"  ·  "&ПочтаКомпании&"  ·  "&КонтактноеЛицо',
    font=NOTE_FONT, border=False)
kpm["B4"].alignment = Alignment(vertical="center", horizontal="left")
kpm.merge_cells("B4:H4")
put(kpm, "B5", '="Клиент: "&СМЕТА!$D$2', font=Font(size=10), border=False)
kpm.merge_cells("B5:D5")
put(kpm, "E5", '="Объект: "&СМЕТА!$H$2', font=Font(size=10), border=False)
kpm.merge_cells("E5:H5")
put(kpm, "B6", f'="Дата: "&{_date_str("СМЕТА!$D$3")}', font=Font(size=10), border=False)
kpm.merge_cells("B6:C6")
put(kpm, "D6", '="Заказ №: "&СМЕТА!$H$3', font=Font(size=10), border=False)
kpm.merge_cells("D6:E6")
put(kpm, "F6", f'="Действ. до: "&{_date_str("(СМЕТА!$D$3+СрокКП)")}', font=Font(size=10), border=False)
kpm.merge_cells("F6:H6")

KPM_TOT, KPM_DISC, KPM_WITH = 8, 9, 10     # итого до скидки, скидка и со скидкой
KPM_SV_T = 11                              # титул «ДОПОЛНИТЕЛЬНЫЕ УСЛУГИ»
KPM_SV_1, KPM_SV_2, KPM_SV_3, KPM_SV_4 = 12, 13, 14, 15
KPM_ITOGO = 16                             # ИТОГО К ОПЛАТЕ


def _kpm_row(r, label, formula, bold=False, fill=None):
    for col in ("B", "C", "D", "E"):
        put(kpm, f"{col}{r}", None, border=True, fill=fill)
    put(kpm, f"B{r}", label, font=Font(bold=True, size=12) if bold else LBL,
        align=RIGHT, fill=fill)
    kpm.merge_cells(f"B{r}:E{r}")
    put(kpm, f"F{r}", formula, fmt=MONEY2, align=RIGHT,
        font=Font(bold=True, size=12) if bold else None, fill=fill)
    kpm.merge_cells(f"F{r}:G{r}")


_kpm_row(KPM_TOT, "Итого до скидки, ₽",
         f"=СМЕТА!$I${S_SUM_1}")
# процент скидки — живой из ввода скидки СМЕТЫ, как в подписи скидки листа КП
_kpm_row(KPM_DISC, f'="Скидка "&СМЕТА!$I${S_SUM_2}&" %, ₽"',
         f"=СМЕТА!$I${S_SUM_3}")
_kpm_row(KPM_WITH, "Итого со скидкой, ₽", f"=СМЕТА!$I${S_SUM_4}")

block_title(kpm, KPM_SV_T, "ДОПОЛНИТЕЛЬНЫЕ УСЛУГИ", 2, 7)
KPM_SV = [
    (KPM_SV_1, "Замер, ₽",    S_OB_1),
    (KPM_SV_2, "Доставка, ₽", S_OB_2),
    (KPM_SV_3, "Подъём, ₽",   S_OB_3),
    (KPM_SV_4, "Монтаж, ₽",   S_OB_5),
]
for r, label, s_row in KPM_SV:
    _kpm_row(r, label, f'=IF(СМЕТА!$I${s_row}>0,СМЕТА!$I${s_row},"")')

_kpm_row(KPM_ITOGO, "ИТОГО К ОПЛАТЕ, ₽", f"=СМЕТА!$I${S_TOT}", bold=True, fill=TOT_FILL)

# Синяя рамка вокруг сводки — как у остальных листов (пустая строка 7 сверху, 17 снизу)
fill_ring(kpm, 7, KPM_ITOGO + 1, 1, 8)

# Информационная строка (HowTo) на КП МИНИ НЕ выводится (решение владельца 20.12.2026):
# граница печати — нижняя синяя строка рамки.
widths(kpm, {"A": 2.5, "B": 18, "C": 12, "D": 14, "E": 12, "F": 16, "G": 12, "H": 2.5})
print_setup(kpm, f"A1:H{KPM_ITOGO + 1}")


# =============================================================== 2. СМЕТА
sm = wb.create_sheet("СМЕТА")
sm.sheet_properties.tabColor = "4472C4"

put(sm, "B1", "СМЕТА — рабочий лист заказа.", font=TITLE, border=False)
sm.merge_cells("B1:K1")
# Шапка по образцу листа КП — пары «метка: значение» слева и справа; метки в объединённых
# B:C / F:G, значения-вводы в объединённых D:E / H:I. Порядок как в КП: строка 2 — Клиент +
# Объект, строка 3 — Дата + Заказ №.
put(sm, "B2", "Клиент:", font=LBL, align=RIGHT, border=False)
put(sm, "C2", None, border=False)
sm.merge_cells("B2:C2")
put(sm, "D2", "ООО «Ромашка»", fill=IN_FILL)
put(sm, "E2", None, fill=IN_FILL)
sm.merge_cells("D2:E2")
put(sm, "F2", "Объект:", font=LBL, align=RIGHT, border=False)
put(sm, "G2", None, border=False)
sm.merge_cells("F2:G2")
put(sm, "H2", "Кухня, ул. Ленина 5", fill=IN_FILL)
put(sm, "I2", None, fill=IN_FILL)
sm.merge_cells("H2:I2")
put(sm, "B3", "Дата:", font=LBL, align=RIGHT, border=False)
put(sm, "C3", None, border=False)
sm.merge_cells("B3:C3")
put(sm, "D3", "=TODAY()", fmt=DATEF, fill=IN_FILL, align=Alignment(horizontal="left"))
put(sm, "E3", None, fmt=DATEF, fill=IN_FILL)
sm.merge_cells("D3:E3")
put(sm, "F3", "Заказ №:", font=LBL, align=RIGHT, border=False)
put(sm, "G3", None, border=False)
sm.merge_cells("F3:G3")
put(sm, "H3", "2026-014", fill=IN_FILL)
put(sm, "I3", None, fill=IN_FILL)
sm.merge_cells("H3:I3")
# Строка 4 пуста: плашка наценки только в ПРАЙСЕ.

SM_BLOCKS = [
    ("МАТЕРИАЛЫ", S1_T, S1_H, S1_1, S1_N, R_MAT, "ПР_МАТ_ИМЕНА", SAMPLE_MAT),
    ("ФУРНИТУРА", S2_T, S2_H, S2_1, S2_N, R_PR1, "Фурнитура_ИМЕНА", SAMPLE_FURN),
    ("УСЛУГИ",    S3_T, S3_H, S3_1, S3_N, R_PR2, "Услуги_ИМЕНА",    SAMPLE_USL),
]

for label, t, hdr, s1, sn, pr_range, dv_name, samples in SM_BLOCKS:
    block_title(sm, t, label, 2, 11)
    header_row(sm, hdr, SM_HEADERS, wrap=True)
    for r in range(s1, sn + 1):
        if r == s1:
            put(sm, f"B{r}", f'=IF($D{r}="","",1)', align=CTR)
        else:
            put(sm, f"B{r}", f'=IF($D{r}="","",MAX($B${s1}:B{r - 1})+1)', align=CTR)
        put(sm, f"C{r}", None, fill=IN_FILL, align=CTR)          # Применение — выбор
        put(sm, f"D{r}", None, fill=IN_FILL)                     # Наименование — выбор из списка
        if label == "МАТЕРИАЛЫ":
            # Артикул — выбор из каскадного списка по типу; ключ типа — в скрытом столбце L
            put(sm, f"E{r}", None, fill=IN_FILL, align=CTR)
            put(sm, f"F{r}", f'=IF($D{r}="","",IFERROR(VLOOKUP($D{r},{pr_range},6,FALSE),""))', align=CTR)
            put(sm, f"H{r}", f'=IF($D{r}="","",IFERROR(VLOOKUP($D{r},{pr_range},10,FALSE),""))', fmt=MONEY2, align=RIGHT)
            put(sm, f"J{r}", f'=IF($D{r}="","",IFERROR(VLOOKUP($D{r},{pr_range},7,FALSE),""))', fmt=MONEY2, align=RIGHT)
            # Ключ L = бренд материала (ВПР в ПРАЙС, столбец 3=Бренд). Бренд «—» → пустой ключ
            # → свободный ввод артикула. Каскад DV переводит ключ в диапазон через
            # CHOOSE(MATCH(...)) — см. формулу DV ниже.
            put(sm, f"L{r}",
                f'=IF($D{r}="","",IF(VLOOKUP($D{r},{pr_range},3,FALSE)="—","",'
                f'VLOOKUP($D{r},{pr_range},3,FALSE)))', border=False)
        else:
            put(sm, f"E{r}", f'=IF($D{r}="","",IFERROR(VLOOKUP($D{r},{pr_range},3,FALSE),""))', align=CTR)
            put(sm, f"F{r}", f'=IF($D{r}="","",IFERROR(VLOOKUP($D{r},{pr_range},6,FALSE),""))', align=CTR)
            put(sm, f"H{r}", f'=IF($D{r}="","",IFERROR(VLOOKUP($D{r},{pr_range},11,FALSE),""))', fmt=MONEY2, align=RIGHT)
            put(sm, f"J{r}", f'=IF($D{r}="","",IFERROR(VLOOKUP($D{r},{pr_range},5,FALSE),""))', fmt=MONEY2, align=RIGHT)
        put(sm, f"G{r}", None, fmt=QTY, fill=IN_FILL, align=CTR)
        put(sm, f"I{r}", f'=IF(OR($D{r}="",$G{r}=""),"",IFERROR($G{r}*$H{r},""))', fmt=MONEY2, align=RIGHT)
        put(sm, f"K{r}", f'=IF(OR($D{r}="",$G{r}="",$J{r}=""),"",IFERROR($I{r}-$G{r}*$J{r},""))', fmt=MONEY2, align=RIGHT)
    for i, sample in enumerate(samples):
        r = s1 + i
        sm[f"C{r}"] = sample[0]
        sm[f"D{r}"] = sample[1]
        if label == "МАТЕРИАЛЫ":
            sm[f"E{r}"] = sample[2]
        sm[f"G{r}"] = sample[3]
    if label == "ФУРНИТУРА":
        # Каскад наименований: значения ищутся ПРЯМО по блоку ФУРНИТУРА (отдельный лист
        # после разделки ПРАЙСА 20.12.2026) — MATCH находит первую позицию типа из столбца C
        # (столбец D блока), OFFSET возвращает непрерывную группу этого типа (высота =
        # COUNTIF числа позиций типа). Дублирующих списков в СПРАВОЧНИКАХ нет. Строки одного
        # типа в блоке идут подряд (группировка в загрузчике каталога). Пустая ячейка C или
        # тип без позиций в каталоге -> пустой список -> свободный ввод. Границы блока —
        # фактические концы P1_1:P1_N.
        # Разделители аргументов — ТОЛЬКО запятые: xlsx хранит формулы с запятыми; точка с
        # запятой в formula1 заставляет Excel отказаться открывать файл (ТЗ §14).
        _fn_rng = f"'ФУРНИТУРА'!$C${P1_1}:$C${P1_N}"   # столбец C блока — наименования
        _ft_rng = f"'ФУРНИТУРА'!$D${P1_1}:$D${P1_N}"   # столбец D блока — типы
        dv = DataValidation(type="list", allow_blank=True, showErrorMessage=False,
                            formula1=(f'=IF($C{s1}="","",OFFSET(INDEX({_fn_rng},'
                                      f'MATCH($C{s1},{_ft_rng},0)),0,0,'
                                      f'COUNTIF({_ft_rng},$C{s1}),1))'))
        sm.add_data_validation(dv)
        dv.add(f"D{s1}:D{sn}")
    else:
        dv_list(sm, dv_name, f"D{s1}:D{sn}")
    # Применение: у ФУРНИТУРЫ — тот же список типов, что и в ПРАЙСЕ (Спис_Тип);
    # МАТЕРИАЛЫ и УСЛУГИ — общий Спис_Применение.
    dv_list(sm, "Спис_Тип" if label == "ФУРНИТУРА" else "Спис_Применение",
            f"C{s1}:C{sn}")
    dv_list(sm, "Счёт_Мелкие", f"G{s1}:G{sn}")
    if label == "МАТЕРИАЛЫ":
        # Каскад артикулов: ключ L (скрытый столбец) = бренд материала; ключ ищется в списке
        # брендов (MATCH по Спис_Бренд), CHOOSE возвращает диапазон по номеру. Почему не цепочка
        # IF: 12 веток дают формулу ~400 знаков, а Excel не открывает файл с формулой длиннее
        # ~255 знаков в источнике DV; CHOOSE(MATCH) укладывается в ~175 (ТЗ §14). INDIRECT
        # запрещён (пустой список DV). Порядок аргументов CHOOSE СТРОГО повторяет столбец F
        # (Спис_Бренд): Egger, Kronospan, Эмаль→МДФ_Эмаль, Adilet, TSS Sm'art→TSS_Smart,
        # TSS Cleaf→TSS_Cleaf, AGT, AGT Supramat→AGT_Supramat, Evogloss,
        # EP Top→Egger_PerfectSense_Top, EP Smart→Egger_PerfectSense_Smart, ХДФ.
        # Пустой ключ («—» без бренда) → свободный ввод артикула.
        dv = DataValidation(type="list", allow_blank=True, showErrorMessage=False,
                            formula1=(f'=IF($L{s1}="","",CHOOSE(MATCH($L{s1},Спис_Бренд,0),'
                                      f'Egger,Kronospan,МДФ_Эмаль,Adilet,TSS_Smart,TSS_Cleaf,AGT,'
                                      f'AGT_Supramat,Evogloss,Egger_PerfectSense_Top,'
                                      f'Egger_PerfectSense_Smart,ХДФ))'))
        sm.add_data_validation(dv)
        dv.add(f"E{s1}:E{sn}")

block_title(sm, S_SUM_T, "ПРОМЕЖУТОЧНЫЕ ИТОГИ", 2, 11)
SM_SUM = [
    (S_SUM_1, "Итого до скидки, ₽",    f"=SUM(I{S1_1}:I{S1_N})+SUM(I{S2_1}:I{S2_N})+SUM(I{S3_1}:I{S3_N})", MONEY2, CALC_FILL),
    (S_SUM_2, "Скидка, %",             "=СкидкаПоУм",               PCT,    IN_FILL),
    (S_SUM_3, "Скидка, ₽",             f"=-ROUND(I{S_SUM_1}*I{S_SUM_2}/100,2)", MONEY2, CALC_FILL),
    (S_SUM_4, "Итого со скидкой, ₽",   f"=I{S_SUM_1}+I{S_SUM_3}",              MONEY2, CALC_FILL),
]
for r, label, formula, fmt, fill in SM_SUM:
    put(sm, f"F{r}", label, font=LBL, align=RIGHT)
    sm.merge_cells(f"F{r}:H{r}")
    put(sm, f"I{r}", formula, fmt=fmt, fill=fill, align=RIGHT)
    sm[f"J{r}"].fill = fill   # заливка на весь диапазон слияния I:K (скрытая J включается)
    sm[f"K{r}"].fill = fill
    sm.merge_cells(f"I{r}:K{r}")

# Дополнительные услуги — после промежуточных итогов; флаг «Да/Нет» в столбце E:
# «Нет» обнуляет услугу, и она автоматически исключается из ИТОГО.
block_title(sm, S_OB_T, "ДОПОЛНИТЕЛЬНЫЕ УСЛУГИ", 2, 11)
SM_OB = [
    (S_OB_1, "Замер, ₽",                  f'=IF($E{S_OB_1}="Нет",0,ЗамерПоУм)',    MONEY2, IN_FILL),
    (S_OB_2, "Доставка, ₽",               f'=IF($E{S_OB_2}="Нет",0,ДоставкаПоУм)', MONEY2, IN_FILL),
    (S_OB_3, "Подъём, ₽",                 f'=IF($E{S_OB_3}="Нет",0,ПодъёмПоУм)',   MONEY2, IN_FILL),
    (S_OB_4, '="Монтаж, % ("&LOWER(МонтажБаза)&")"',
             f'=IF($E{S_OB_4}="Нет",0,МонтажПоУм)', PCT, IN_FILL),
    # база монтажа — по выбору Настройки B12 («От суммы со скидкой» / «От суммы до скидки»)
    (S_OB_5, "Монтаж, ₽",
             f'=IF($E{S_OB_5}="Нет",0,ROUND(IF(МонтажБаза="От суммы со скидкой",$I${S_SUM_4},$I${S_SUM_1})*$I${S_OB_4}/100,2))',
             MONEY2, CALC_FILL),
]
for r, label, formula, fmt, fill in SM_OB:
    put(sm, f"F{r}", label, font=LBL, align=RIGHT)
    sm.merge_cells(f"F{r}:H{r}")
    put(sm, f"I{r}", formula, fmt=fmt, fill=fill, align=RIGHT)
    sm[f"J{r}"].fill = fill   # заливка на весь диапазон слияния I:K
    sm[f"K{r}"].fill = fill
    sm.merge_cells(f"I{r}:K{r}")
# Длинная подпись «Монтаж, % (от суммы со скидкой)» — перенос в две строки и увеличенная
# высота строки монтажа %.
sm[f"F{S_OB_4}"].alignment = Alignment(horizontal="right", vertical="center", wrap_text=True)
sm.row_dimensions[S_OB_4].height = 26
put(sm, f"F{S_TOT}", "ИТОГО К ОПЛАТЕ, ₽", font=Font(bold=True, size=12), align=RIGHT, fill=TOT_FILL)
sm.merge_cells(f"F{S_TOT}:H{S_TOT}")
put(sm, f"I{S_TOT}", f"=IFERROR(ROUNDUP((I{S_SUM_4}+I{S_OB_1}+I{S_OB_2}+I{S_OB_3}+I{S_OB_5})/Округление,0)*Округление,"
                     f"ROUND(I{S_SUM_4}+I{S_OB_1}+I{S_OB_2}+I{S_OB_3}+I{S_OB_5},2))",
    fmt=MONEY2, font=Font(bold=True, size=12), fill=TOT_FILL, align=RIGHT)
sm[f"J{S_TOT}"].fill = TOT_FILL   # заливка на весь диапазон слияния I:K
sm[f"K{S_TOT}"].fill = TOT_FILL
sm.merge_cells(f"I{S_TOT}:K{S_TOT}")

# «дыры» внутри рамки (левая часть итогов и услуг) — цветом рамки
for r in range(S_SUM_1, S_TOT + 1):
    for col in ("B", "C", "D", "E"):
        sm[f"{col}{r}"].fill = HDR_FILL
# Флаги Да/Нет — ввод, кремовые, поверх «дыр»
for r in range(S_OB_1, S_OB_5 + 1):
    put(sm, f"E{r}", "Да", fill=IN_FILL, align=CTR)
dv_list(sm, "Спис_ДаНет", f"E{S_OB_1}:E{S_OB_5}")

# Примечание — по образцу КОНВЕРТАТОРА: перенос по предложениям, слияние B:M,
# перенос по ширине, высота под 4 строки.
put(sm, f"B{S_NOTE}",
    "Кремовые ячейки — ваш ввод: применение, наименование и артикул выбираются из выпадающих "
    "списков, количество — тоже из списка.\n"
    "Единица, цена, сумма и номер заполняются сами.\n"
    "Список артикулов подбирается автоматически под выбранную плиту (если бренд «—» — артикул "
    "введите вручную).\n"
    "В «ДОПОЛНИТЕЛЬНЫХ УСЛУГАХ» — флаг Да/Нет: «Нет» убирает услугу из итога; вписанная вручную "
    "сумма перекрывает флаг.\n"
    "Маржа видна для контроля; закупка и служебный ключ артикула скрыты — они для внутреннего "
    "расчёта.",
    font=NOTE_FONT, border=False)
sm.merge_cells(f"B{S_NOTE}:M{S_NOTE}")
sm[f"B{S_NOTE}"].alignment = Alignment(wrap_text=True, vertical="top", horizontal="left")
sm.row_dimensions[S_NOTE].height = 60

for col in ("J", "L"):   # J (закупка) и L (внутренний ключ артикулов) скрыты; K (маржа) — видимая
    sm.column_dimensions[col].hidden = True
fill_ring(sm, 5, S_TOT + 1, 1, 13)   # верх — строка 5 (пустая синяя); строка 4 пуста, титул блока — 6
widths(sm, {"A": 2.5, "B": 5, "C": _W_PRIM, "D": _W_NAME, "E": 22, "F": 9, "G": 9, "H": 13,
            "I": 14, "J": 13, "K": 11, "L": 10, "M": 2.5})   # C/D — от содержимого (Применение / наименования)
sm.sheet_format.defaultRowHeight = 15
for _r in (S1_H, S2_H, S3_H):
    sm.row_dimensions[_r].height = 30
print_setup(sm, f"A1:M{S_NOTE}")
dv_list(sm, "Счёт_Проц", f"I{S_SUM_2}")     # скидка клиента
dv_list(sm, "Счёт_Проц", f"I{S_OB_4}")      # монтаж, %
dv_list(sm, "Счёт_Крупные", f"I{S_OB_1}")   # замер
dv_list(sm, "Счёт_Крупные", f"I{S_OB_2}")   # доставка
dv_list(sm, "Счёт_Крупные", f"I{S_OB_3}")   # подъём
sm.add_table(Table(displayName="Таб_МАТ", ref=f"B{S1_H}:K{S1_N}"))
sm.add_table(Table(displayName="Таб_ФУР", ref=f"B{S2_H}:K{S2_N}"))
sm.add_table(Table(displayName="Таб_УСЛ", ref=f"B{S3_H}:K{S3_N}"))

# =============================================================== 3. ПРАЙС
PRS = {}
for _nm, _last in (("МАТЕРИАЛЫ", "N"), ("ФУРНИТУРА", "O"), ("УСЛУГИ", "O")):
    _s = wb.create_sheet(_nm)
    _s.sheet_properties.tabColor = "ED7D31"
    _s.freeze_panes = "A6"   # закреплены строки 1–5: описание + живая строка + титул + шапка таблицы
                             # (решение владельца 20.12.2026 — везде на всех листах МАТЕРИАЛЫ/ФУРНИТУРА/УСЛУГИ)
    _s.print_title_rows = "1:5"   # закреплённые строки повторяются на каждой странице печати
                                  # (решение владельца 21.12.2026)
    put(_s, "B1", f"{_nm} — каталог продажи.", font=TITLE, border=False)
    _s.merge_cells(f"B1:{_last}1")
    put(_s, "B2", '="Базовая наценка: "&БазоваяНаценка&" %  ·  округление до: "&Округление&" ₽"',
        font=Font(bold=True, size=10, color="4472C4"), border=False)
    _s.merge_cells(f"B2:{_last}2")
    _s.sheet_format.defaultRowHeight = 15
    PRS[_nm] = _s
mat, fur, usl = PRS["МАТЕРИАЛЫ"], PRS["ФУРНИТУРА"], PRS["УСЛУГИ"]
pr = mat

# --- блок МАТЕРИАЛЫ (плиты): наименование собирается из подтипов-списков
block_title(pr, P0_T, "МАТЕРИАЛЫ", 2, 14)
header_row(pr, P0_H, PLATE_HEADERS, val=TOPL, wrap=True)
for r in range(P0_1, P0_N + 1):
    # Нумерация (MAX-трюк, как в СМЕТЕ): номера получают только заполненные строки,
    # нумерация сплошная внутри блока.
    if r == P0_1:
        put(pr, f"B{r}", f'=IF($C{r}="","",1)', fill=CALC_FILL, align=CTR)
    else:
        put(pr, f"B{r}", f'=IF($C{r}="","",MAX($B${P0_1}:B{r - 1})+1)', fill=CALC_FILL, align=CTR)
    # Правило наименования (ТЗ §6.1): первое слово Вида, толщина мм, остальные слова Вида,
    # бренд (кроме «—»/пустого), в конце « (склейка)» для варианта «склейка».
    # Хвост: MID(Вид;FIND(...)+1;50) — строго ТРИ аргумента: MID с двумя аргументами в
    # сохранённой формуле ломает открытие файла (ТЗ §14).
    put(pr, f"C{r}", f'=IF($D{r}="","",TRIM(LEFT($D{r},FIND(" ",$D{r}&" ")-1)&" "&$G{r}&" мм"'
                     f'&" "&MID($D{r},FIND(" ",$D{r}&" ")+1,50)'
                     f'&" "&IF(OR($E{r}="—",$E{r}=""),"",$E{r})'
                     f'&IF($F{r}="склейка"," (склейка)","")))', fill=CALC_FILL)
    put(pr, f"D{r}", None, fill=IN_FILL, align=CTR)   # Вид
    put(pr, f"E{r}", None, fill=IN_FILL,
        align=Alignment(horizontal="center", vertical="center", wrap_text=True))   # Бренд — перенос: колонка уже (решение владельца 20.12.2026)
    put(pr, f"F{r}", None, fill=IN_FILL, align=CTR)   # Вариант
    put(pr, f"G{r}", None, fill=IN_FILL, align=CTR)   # Толщина
    put(pr, f"H{r}", f'=IF($C{r}="","",IFERROR(INDEX({CONV_UNIT},MATCH($C{r},{CONV_NAME},0)),"м²"))',
        fill=CALC_FILL, align=CTR)
    put(pr, f"I{r}", f'=IF($C{r}="","",IFERROR(INDEX({CONV_PRICE},MATCH($C{r},{CONV_NAME},0)),""))',
        fmt=MONEY2, fill=CALC_FILL, align=RIGHT)
    put(pr, f"J{r}", None, fmt=PCT, fill=IN_FILL, align=RIGHT)
    put(pr, f"K{r}", f'=IF($C{r}="","",N($J{r})+БазоваяНаценка)', fmt=PCT, fill=CALC_FILL, align=RIGHT)
    put(pr, f"L{r}", f'=IF($C{r}="","",IF(OR($I{r}="",$I{r}<=0),"",IFERROR('
                     f'ROUNDUP($I{r}*(1+$K{r}/100)/Округление,0)*Округление,"")))',
        fmt=MONEY2, fill=CALC_FILL, align=RIGHT)
    put(pr, f"M{r}", f'=IF(OR($I{r}="",$I{r}<=0,$L{r}=""),"",$L{r}-$I{r})', fmt=MONEY2, fill=CALC_FILL, align=RIGHT)
    put(pr, f"N{r}", f'=IF(OR($I{r}="",$I{r}<=0,$L{r}=""),"",($L{r}-$I{r})/$L{r})', fmt=PCT1, fill=CALC_FILL, align=RIGHT)
for i, (vid, brand, var, thr, nacc) in enumerate(ITEMS_PLATE):
    r = P0_1 + i
    pr[f"D{r}"] = vid
    pr[f"E{r}"] = brand
    pr[f"F{r}"] = var
    pr[f"G{r}"] = thr
    pr[f"J{r}"] = nacc
dv_list(pr, "Спис_Вид", f"D{P0_1}:D{P0_N}", free_input=False)
dv_list(pr, "Спис_Бренд", f"E{P0_1}:E{P0_N}", free_input=False)
dv_list(pr, "Спис_Вариант", f"F{P0_1}:F{P0_N}", free_input=False)
dv_list(pr, "Спис_Толщина", f"G{P0_1}:G{P0_N}", free_input=False)
dv_list(pr, "Счёт_Проц", f"J{P0_1}:J{P0_N}")
pr.add_table(Table(displayName="Таб_ПР_МАТ", ref=f"B{P0_H}:N{P0_N}"))
dxf_dup = DifferentialStyle(font=Font(bold=True, color="FF0000"))
pr.conditional_formatting.add(f"C{P0_1}:C{P0_N}", Rule(type="duplicateValues", dxf=dxf_dup))
pr.conditional_formatting.add(
    f"B{P0_1}:N{P0_N}",
    FormulaRule(formula=[f'AND($D{P0_1}<>"",OR($I{P0_1}="",$I{P0_1}<=0,$L{P0_1}=""))'],
                font=Font(color="9C0006"), fill=PatternFill("solid", bgColor="FFC7CE"),
                stopIfTrue=False))

# --- блоки ФУРНИТУРА и УСЛУГИ
PR_BLOCKS = [
    ("ФУРНИТУРА", P1_T, P1_H, P1_1, P1_N, ITEMS_FURN, "Таб_ПР_ФУР"),
    ("УСЛУГИ",    P2_T, P2_H, P2_1, P2_N, ITEMS_USL,  "Таб_ПР_УСЛ"),
]

for label, t, hdr, p1, pn, items, tbl in PR_BLOCKS:
    pr = PRS[label]
    block_title(pr, t, label, 2, 15)
    header_row(pr, hdr, PR_HEADERS, val=TOPL, wrap=True)
    for r in range(p1, pn + 1):
        # MAX-трюк, как в СМЕТЕ — сплошная нумерация только заполненных строк
        if r == p1:
            put(pr, f"B{r}", f'=IF($C{r}="","",1)', fill=CALC_FILL, align=CTR)
        else:
            put(pr, f"B{r}", f'=IF($C{r}="","",MAX($B${p1}:B{r - 1})+1)', fill=CALC_FILL, align=CTR)
        put(pr, f"C{r}", None, fill=IN_FILL)
        put(pr, f"D{r}", None, fill=IN_FILL)
        put(pr, f"E{r}", None, fill=IN_FILL)
        put(pr, f"F{r}", None, fmt=MONEY2, fill=IN_FILL, align=RIGHT)
        put(pr, f"G{r}", f'=IF($C{r}="","",IFERROR(INDEX({CONV_PRICE},MATCH($C{r},{CONV_NAME},0)),$F{r}))',
            fmt=MONEY2, fill=CALC_FILL, align=RIGHT)
        put(pr, f"H{r}", None, fill=IN_FILL, align=CTR)
        put(pr, f"I{r}", None, fmt=PCT, fill=IN_FILL, align=RIGHT)
        put(pr, f"J{r}", f'=IF($C{r}="","",IF($L{r}="Нет",0,N($I{r})+БазоваяНаценка))',
            fmt=PCT, fill=CALC_FILL, align=RIGHT)
        put(pr, f"K{r}", None, fmt=MONEY2, fill=IN_FILL, align=RIGHT)
        put(pr, f"L{r}", None, fill=IN_FILL, align=CTR)
        put(pr, f"M{r}", f'=IF($C{r}="","",IF(OR($G{r}="",$G{r}<=0),"",IFERROR(ROUNDUP('
                         f'IF($L{r}="Нет",$G{r},$G{r}*(1+$J{r}/100)+$K{r})'
                         f'/Округление,0)*Округление,"")))', fmt=MONEY2, fill=CALC_FILL, align=RIGHT)
        put(pr, f"N{r}", f'=IF(OR($G{r}="",$G{r}<=0,$M{r}=""),"",$M{r}-$G{r})', fmt=MONEY2, fill=CALC_FILL, align=RIGHT)
        put(pr, f"O{r}", f'=IF(OR($G{r}="",$G{r}<=0,$M{r}=""),"",($M{r}-$G{r})/$M{r})', fmt=PCT1, fill=CALC_FILL, align=RIGHT)
    for i, (name, typ, art, ed, zap, nacc, fix, dn) in enumerate(items):
        r = p1 + i
        pr[f"C{r}"] = name
        pr[f"D{r}"] = typ
        pr[f"E{r}"] = art
        pr[f"F{r}"] = zap
        pr[f"H{r}"] = ed
        pr[f"I{r}"] = nacc
        pr[f"K{r}"] = fix
        pr[f"L{r}"] = dn
    dv_list(pr, "Спис_Тип" if label == "ФУРНИТУРА" else "Спис_Тип_Услуг", f"D{p1}:D{pn}", free_input=False)
    dv_list(pr, "Спис_Ед", f"H{p1}:H{pn}", free_input=False)
    dv_list(pr, "Спис_ДаНет", f"L{p1}:L{pn}", free_input=False)
    dv_list(pr, "Счёт_Крупные", f"F{p1}:F{pn}")
    dv_list(pr, "Счёт_Проц", f"I{p1}:I{pn}")
    dv_list(pr, "Счёт_Мелкие", f"K{p1}:K{pn}")
    pr.add_table(Table(displayName=tbl, ref=f"B{hdr}:O{pn}"))
    pr.conditional_formatting.add(f"C{p1}:C{pn}", Rule(type="duplicateValues", dxf=dxf_dup))
    pr.conditional_formatting.add(f"E{p1}:E{pn}", Rule(type="duplicateValues", dxf=dxf_dup))
    pr.conditional_formatting.add(
        f"B{p1}:O{pn}",
        FormulaRule(formula=[f'AND($C{p1}<>"",OR($G{p1}="",$G{p1}<=0,$M{p1}=""))'],
                    font=Font(color="9C0006"), fill=PatternFill("solid", bgColor="FFC7CE"),
                    stopIfTrue=False))

fill_ring(mat, 3, P0_N + 1, 1, 15)   # A..O вокруг МАТЕРИАЛОВ (таблица B..N)
fill_ring(fur, 3, P1_N + 1, 1, 16)   # A..P вокруг ФУРНИТУРЫ (таблица B..O)
fill_ring(usl, 3, P2_N + 1, 1, 16)   # A..P вокруг УСЛУГ (таблица B..O)

# Примечание — по образцу КОНВЕРТАТОРА: перенос по предложениям, слияние B:O,
# перенос по ширине, высота под строки.
put(pr, f"B{P2_N + 3}",
    "Заполняйте только кремовые ячейки — всё серое считается автоматически.\n"
    "Плита: выберите Вид, Бренд и Толщину — наименование соберётся само; закупка и цена "
    "подтянутся из КОНВЕРТАТОРА (цену общего типа плиты задают там).\n"
    "Фурнитура и услуги: допишите строку в блок; для упаковки или хлыста сначала заведите "
    "строку с таким же наименованием в КОНВЕРТАТОРЕ — закупка подтянется автоматически.\n"
    "Услуги проходят без наценки: цена равна закупке.",
    font=NOTE_FONT, border=False)
pr.merge_cells(f"B{P2_N + 3}:O{P2_N + 3}")
pr[f"B{P2_N + 3}"].alignment = Alignment(wrap_text=True, vertical="top", horizontal="left")
pr.row_dimensions[P2_N + 3].height = 60

widths(mat, {"A": 2.5, "B": 5, "C": _W_NAME, "D": 18, "E": 24, "F": 11, "G": 9, "H": 9,   # C — от содержимого (длиннейшее наименование каталога); D — 18: «МДФ Плёнка ПВХ»; E/G — уже (наименование составное, в C)
             "I": 11, "J": 12, "K": 11, "L": 13, "M": 11, "N": 10, "O": 2.5})   # J — перенос шапки влезает в 30 пт
widths(fur, {"A": 2.5, "B": 5, "C": _W_NAME, "D": 18, "E": 15.5, "F": 11, "G": 13, "H": 9,
             "I": 11, "J": 12, "K": 11, "L": 13, "M": 11, "N": 10, "O": 10, "P": 2.5})
widths(usl, {"A": 2.5, "B": 5, "C": _W_NAME, "D": 18, "E": 15.5, "F": 11, "G": 13, "H": 9,
             "I": 11, "J": 12, "K": 11, "L": 13, "M": 11, "N": 10, "O": 10, "P": 2.5})
mat.row_dimensions[P0_H].height = 30
fur.row_dimensions[P1_H].height = 30
usl.row_dimensions[P2_H].height = 30
print_setup(mat, f"A1:O{P0_N + 3}", "landscape")
print_setup(fur, f"A1:P{P1_N + 3}", "landscape")
print_setup(usl, f"A1:P{P2_N + 3}", "landscape")

# =============================================================== 4. КОНВЕРТАТОР
cv = wb.create_sheet("КОНВЕРТАТОР")
cv.sheet_properties.tabColor = "5B9BD5"

put(cv, "B1", "КОНВЕРТАТОР — закупка в рабочие единицы.", font=TITLE, border=False)
cv.merge_cells("B1:M1")
header_row(cv, C_HDR, CV_HEADERS, val=TOPL, wrap=True)

for r in range(C_1, C_N + 1):
    # MAX-трюк, как в СМЕТЕ — сплошная нумерация только заполненных строк
    if r == C_1:
        put(cv, f"B{r}", f'=IF($D{r}="","",1)', fill=CALC_FILL, align=CTR)
    else:
        put(cv, f"B{r}", f'=IF($D{r}="","",MAX($B${C_1}:B{r - 1})+1)', fill=CALC_FILL, align=CTR)
    put(cv, f"C{r}", None, fill=IN_FILL, align=CTR)
    put(cv, f"D{r}", None, fill=IN_FILL)
    put(cv, f"E{r}", None, fill=IN_FILL, align=CTR)
    # «Тип пересчёта» — расчётная колонка: значение подставляется из «Ед. закупки» (E)
    # по таблице соответствия в СПРАВОЧНИКАХ (Соотв_Ед_Пересч)
    put(cv, f"F{r}", f'=IF($E{r}="","",IFERROR(VLOOKUP($E{r},Соотв_Ед_Пересч,2,FALSE),""))',
        fill=CALC_FILL, align=CTR)
    put(cv, f"G{r}", None, fill=IN_FILL, align=RIGHT)
    put(cv, f"H{r}", None, fill=IN_FILL, align=RIGHT)
    put(cv, f"I{r}", None, fill=IN_FILL, align=RIGHT)
    put(cv, f"J{r}", None, fmt=MONEY2, fill=IN_FILL, align=RIGHT)
    put(cv, f"K{r}", None, fmt=PCT, fill=IN_FILL, align=RIGHT)
    put(cv, f"L{r}", f'=IF($F{r}="","",IF($F{r}="площадь","м²",IF($F{r}="длина","пог. м","шт")))',
        fill=CALC_FILL, align=CTR)
    put(cv, f"M{r}", f'=IF($F{r}="","",IF($F{r}="площадь",IFERROR($G{r}/1000*$H{r}/1000,""),'
                     f'IF($F{r}="длина",IFERROR($H{r}/1000,""),$I{r})))', fill=CALC_FILL, align=RIGHT)
    put(cv, f"N{r}", f'=IF(OR($J{r}="",$J{r}<=0,$M{r}="",$M{r}<=0),"",$J{r}/$M{r}*(1+N($K{r})/100))',
        fmt=MONEY2, fill=CALC_FILL, align=RIGHT)

for i, (razdel, name, edz, w, d, cnt, price, waste) in enumerate(CONV_ITEMS):
    r = C_1 + i
    cv[f"C{r}"] = razdel
    cv[f"D{r}"] = name
    cv[f"E{r}"] = edz
    cv[f"G{r}"] = w
    cv[f"H{r}"] = d
    cv[f"I{r}"] = cnt
    cv[f"J{r}"] = price
    cv[f"K{r}"] = waste

fill_ring(cv, 3, C_N + 1, 1, 15)   # A..O (правый контур — желоб O, не столбец таблицы)
# Примечание внизу — логические переносы по предложениям, слияние B:O,
# перенос по ширине и высота под 4 строки.
put(cv, f"B{C_N + 3}",
    "Порядок работы: сначала позиция заводится в ПРАЙСЕ, затем её закупка — здесь; наименование "
    "выбирается из списка, поэтому оно всегда совпадает с ПРАЙСом.\n"
    "Новая плита — раздел «Материалы»: лист, размеры, цена за лист.\n"
    "Новая упаковка или хлыст (профиль, лента, кромка, штанга, ручка) — раздел «Фурнитура»: "
    "ед. закупки и количество в упаковке либо длина хлыста.\n"
    "Книга сама переводит всё в рабочие единицы: плиту — в м², упаковку — в штуки, хлыст — в "
    "погонные метры.",
    font=NOTE_FONT, border=False)
cv.merge_cells(f"B{C_N + 3}:O{C_N + 3}")
cv[f"B{C_N + 3}"].alignment = Alignment(wrap_text=True, vertical="top", horizontal="left")
cv.row_dimensions[C_N + 3].height = 48

widths(cv, {"A": 2.5, "B": 5, "C": 12, "D": max(42, _W_CONV), "E": 10, "F": 11, "G": 10, "H": 10,
            "I": 11, "J": 13, "K": 8, "L": 10, "M": 12, "N": 13, "O": 2.5})   # O — тонкий правый жёлоб
cv.sheet_format.defaultRowHeight = 15
cv.row_dimensions[C_HDR].height = 30
cv.freeze_panes = "A5"   # закреплены только строки шапки
cv.print_title_rows = "1:4"   # повторять на каждой странице печати (решение владельца 21.12.2026)
print_setup(cv, f"A1:O{C_N + 3}", "landscape")
dv = DataValidation(type="list", allow_blank=True, showErrorMessage=True,
                    # Если раздел не указан — список наименований пуст; разделов два:
                    # «Материалы» (плиты) и «Фурнитура»
                    formula1=(f'=IF($C{C_1}="Материалы",ПР_МАТ_ИМЕНА,'
                              f'IF($C{C_1}="Фурнитура",Фурнитура_ИМЕНА,""))'))
cv.add_data_validation(dv)
dv.add(f"D{C_1}:D{C_N}")
dv_list(cv, "Спис_Раздел", f"C{C_1}:C{C_N}", free_input=False)
dv_list(cv, "Спис_ЕдЗап", f"E{C_1}:E{C_N}", free_input=False)
dv_list(cv, "Счёт_Крупные", f"J{C_1}:J{C_N}")
dv_list(cv, "Счёт_Проц", f"K{C_1}:K{C_N}")
cv.add_table(Table(displayName="Таб_КОНВЕРТ", ref=f"B{C_HDR}:N{C_N}"))

# =============================================================== 5. НАСТРОЙКИ
st = wb.create_sheet("Настройки")
st.sheet_properties.tabColor = "A5A5A5"
st.sheet_view.showGridLines = False

put(st, "A1", "НАСТРОЙКИ — глобальные параметры", font=TITLE, border=False)
# Значения параметров — из Настройки.csv (папка «База каталога»); если параметра в файле нет,
# берётся зашитое значение из SET_ROWS ниже (CSV — источник истины, зашитые — подстраховка).
_r = _csv_read("Настройки.csv", SET_H)
SET_VALUES = {}
if _r is not None:
    for _k, _v in _r:
        SET_VALUES[_k] = _v

# Числовые параметры — строки 3, 4, 7–12; остальные (метод округления, реквизиты) — текст
_SET_NUM_ROWS = (4, 5, 8, 9, 10, 11, 12, 13)


def _set_val(label, default, numeric):
    v = SET_VALUES.get(label)
    if v is None:
        return default
    return _num(v) if numeric else v


SET_ROWS = [
    (4,  "Базовая наценка на всё, %",          10,    PCT,   "Счёт_Проц"),
    (5,  "Округлять цены до, ₽ (шаг)",         50,    MONEY2, "Счёт_Округ"),
    (6,  "Метод округления",                   "В большую сторону до целого", None, None),
    (8,  "Скидка клиента по умолчанию, %",     2,     PCT,   "Счёт_Проц"),
    (9,  "Монтаж по умолчанию, %",             10,    PCT,   "Счёт_Проц"),
    (10, "Доставка по умолчанию, ₽",           4000,  MONEY2, "Счёт_Крупные"),
    (11, "Подъём по умолчанию, ₽",             1000,  MONEY2, "Счёт_Крупные"),
    (12, "Замер по умолчанию, ₽",              2000,  MONEY2, "Счёт_Крупные"),
    (13, "Срок действия КП, дн.",              14,    None,  "Счёт_Мелкие"),
    (14, "Монтаж считать от суммы",           "От суммы со скидкой", None, "Спис_МонтажБаза"),
    # строка 15 — пустая синяя разделитель внутри рамки (как строка 7)
    (16, "Наименование компании",              "Мебельная мастерская «Дубрава»", None, None),
    (17, "Телефон",                            "+7 900 000-00-00", None, None),
    (18, "E-mail",                             "info@dubrava.ru", None, None),
    (19, "ИНН",                                "7700000000", None, None),
    (20, "Адрес",                              "г. Москва, ул. Столярная, 1", None, None),
    (21, "Контактное лицо",                    "Иванова Мария", None, None),
]
for r, label, default, fmt, dvsrc in SET_ROWS:
    put(st, f"B{r}", label, font=LBL, border=False)
    fill = IN_FILL if r != 6 else CALC_FILL
    put(st, f"C{r}", _set_val(label, default, r in _SET_NUM_ROWS), fmt=fmt, fill=fill)
    if dvsrc:
        dv_list(st, dvsrc, f"C{r}")
st.row_dimensions[20].height = 30   # строка «Адрес» — вдвое выше остальных
# Строка «Адрес» — выравнивание по верхнему краю
for _a in ("B20", "C20"):
    st[_a].alignment = Alignment(vertical="top")

# База монтажа (C14) — прямой выбор из двух вариантов, выравнивание по правому краю;
# источник списка — два значения в скрытых E14:F14 (именованный диапазон Спис_МонтажБаза; см. NAMES ниже).
st["E14"] = "От суммы со скидкой"
st["F14"] = "От суммы до скидки"
for _c in ("E", "F"):
    st.column_dimensions[_c].width = 22
    st.column_dimensions[_c].hidden = True
st["C14"].alignment = Alignment(horizontal="right", vertical="center")

put(st, "A23", "Как пользоваться:", font=Font(bold=True, size=11), border=False)
HOWTO = [
    "1. Закупка — в КОНВЕРТАТОРЕ: плита — за лист; книга сама переводит всё в рабочие единицы (м², штуки, пог. м).",
    "2. Каталог позиций и цен — в ПРАЙСЕ: плита — Вид, Бренд, Толщина; фурнитура и услуги — строки своих блоков.",
    "3. Заказ — в СМЕТЕ: Применение, Наименование и Артикул выбираются из списков, количество — счётчиком; остальное считается само.",
    "4. КП собирается из СМЕТЫ автоматически: заполненные позиции компактны сверху, печать — A4.",
    "5. Значения по умолчанию всей книги задаются на этом листе: наценка, округление, скидка, доставка, подъём, замер, монтаж и его база (от суммы со скидкой или до скидки), срок КП и реквизиты компании.",
]
for i, t in enumerate(HOWTO):
    put(st, f"A{24 + i}", t, font=NOTE_FONT, border=False)

widths(st, {"A": 2.5, "B": 46, "C": 40, "D": 2.5})
fill_ring(st, 3, 22, 1, 4)   # синяя рамка по гайдлайну: периметр строк 3..22 (строка 2 — пустая белая под заголовком)
for _r in (7, 15):           # строки-разделители — синие (решение владельца 20.12.2026)
    st[f"B{_r}"].fill = HDR_FILL
    st[f"C{_r}"].fill = HDR_FILL
print_setup(st, "A1:D28")

# =============================================================== 6. СПРАВОЧНИКИ
sp = wb.create_sheet("СПРАВОЧНИКИ")
sp.sheet_properties.tabColor = "A5A5A5"

put(sp, "A1", "СПРАВОЧНИКИ — запасные списки для выпадающих окон во всех файлах: виды, бренды, "
              "толщины, услуги и артикулы. Новое значение дописывайте в конец нужного столбца — "
              "запас на рост уже есть. Подписи в строке 4 — названия столбцов, их не трогаем.",
    font=TITLE, border=False)
sp.merge_cells("A1:P1")

# Зона A (столбцы B–P) — в порядке работы: закупка → материалы → фурнитура/услуги
# → смета (Применение) → счётчики (ТЗ §4).
LISTS = {
    "B": ("Спис_Раздел",     ["Материалы", "Фурнитура"]),
    "C": ("Спис_ЕдЗап",      ["лист", "упаковка", "хлыст", "рулон", "мешок"]),
    "D": ("Спис_ТипПересч",  ["площадь", "длина", "кол-во"]),
    "E": ("Спис_Вид",        ["ЛДСП", "МДФ", "МДФ Плёнка ПВХ", "МДФ Пластик", "Стекло", "Зеркало", "З/С", "ДВП"]),
    "F": ("Спис_Бренд",      ["Egger", "Kronospan", "Эмаль", "Adilet", "TSS Sm'art", "TSS Cleaf",
                              "AGT", "AGT Supramat", "Evogloss", "Egger PerfectSense Top",
                              "Egger PerfectSense Smart", "ХДФ", "—"]),   # порядок значений критичен: каскад CHOOSE(MATCH) и зеркало зоны C идут по этому списку
    "G": ("Спис_Толщина",    [4, 8, 10, 16, 18, 22, 25, 32, 40]),
    "H": ("Спис_Вариант",    ["—", "склейка"]),
    "I": ("Спис_Тип",        FURN_TYPES),   # список типов ФУРНИТУРЫ (FURN_TYPES — см. выше)
    "J": ("Спис_Тип_Услуг",  ["Услуга"]),   # тип блока УСЛУГИ ПРАЙСА — собственный перечень (решение владельца 08.12.2026)
    "K": ("Спис_Ед",         ["шт", "м²", "пог. м", "лист", "компл"]),
    "L": ("Спис_ДаНет",      ["Да", "Нет"]),
    "M": ("Спис_Применение", ["Корпус", "Фасады", "Вставка", "Задняя Стенка", "—"]),
}
for col, (rng_name, values) in LISTS.items():
    put(sp, f"{col}4", rng_name, font=Font(bold=True, size=10), border=False)
    for i, v in enumerate(values):
        put(sp, f"{col}{SPR_1 + i}", v, border=False)
    for r in range(SPR_1, spr_end(len(values)) + 1):   # границы = именованный диапазон (концы зон от данных)
        sp[f"{col}{r}"].border = BORD

COUNTERS = {
    "N": ("Счёт_Мелкие",     list(range(0, 51))),
    "O": ("Счёт_Крупные",    list(range(100, 10001, 100))),
    "P": ("Счёт_Проц",       list(range(0, 101, 5))),
    "Q": ("Счёт_Округ",      [1, 5, 10, 50, 100, 500, 1000]),
}
for col, (rng_name, values) in COUNTERS.items():
    put(sp, f"{col}4", rng_name, font=Font(bold=True, size=10), border=False)
    for i, v in enumerate(values):
        put(sp, f"{col}{5 + i}", v, border=False, align=RIGHT)
    for r in range(SPR_1, spr_end(len(values)) + 1):   # границы до конца области
        sp[f"{col}{r}"].border = BORD

# Зона C (столбцы V–AG) — всегда в конце, непрерывный; порядок столбцов зеркалит столбец F
# (Спис_Бренд): Egger, Kronospan, Эмаль→МДФ_Эмаль (стек X), Adilet→МДФ_Плёнка (Y),
# TSS Sm'art→TSS_Smart, TSS Cleaf, AGT, AGT Supramat, Evogloss, EP Top, EP Smart, ХДФ.
# Запас +10 строк на столбец (spr_end); составные стеки (МДФ_Эмаль) — запас внутри стека.
nE, nK, nN, nR = len(ART_EGGER), len(ART_KRON), len(ART_NCS), len(ART_RAL)
nA = len(ART_ADET)   # артикулы Adilet
nTS, nTC, nAG, nAS = len(ART_TSS_SMART), len(ART_TSS_CLEAF), len(ART_AGT), len(ART_AGT_SUPRAMAT)
nEV, nET, nES = len(ART_EVOGLOSS), len(ART_EP_TOP), len(ART_EP_SMART)
nHDF = len(ART_HDF)   # бренд «ХДФ»
ART_COLS = [
    ("V", "Egger", ART_EGGER, nE),
    ("W", "Kronospan", ART_KRON, nK),
    ("Z", "TSS_Smart", ART_TSS_SMART, nTS),                       # бренд «TSS Sm'art»
    ("AA", "TSS_Cleaf", ART_TSS_CLEAF, nTC),
    ("AB", "AGT", ART_AGT, nAG),
    ("AC", "AGT_Supramat", ART_AGT_SUPRAMAT, nAS),
    ("AD", "Evogloss", ART_EVOGLOSS, nEV),
    ("AE", "Egger_PerfectSense_Top", ART_EP_TOP, nET),
    ("AF", "Egger_PerfectSense_Smart", ART_EP_SMART, nES),
    ("AG", "ХДФ", ART_HDF, nHDF),                              # вид «З/С», бренд «ХДФ»
]
for col, rng_name, values, n in ART_COLS:
    put(sp, f"{col}4", rng_name, font=Font(bold=True, size=10), border=False)
    for i, v in enumerate(values):
        put(sp, f"{col}{SPR_1 + i}", v, border=False)
    for r in range(SPR_1, spr_end(n) + 1):
        sp[f"{col}{r}"].border = BORD

# X: МДФ_Эмаль — стек NCS + запас + RAL + запас (бренд «Эмаль» — 3-й в Спис_Бренд)
put(sp, "X4", "МДФ_Эмаль", font=Font(bold=True, size=10), border=False)
for i, v in enumerate(ART_NCS):
    put(sp, f"X{SPR_1 + i}", v, border=False)
ral_start = SPR_1 + nN + SPR_RESERVE
for i, v in enumerate(ART_RAL):
    put(sp, f"X{ral_start + i}", v, border=False)
stack_end = ral_start + nR + SPR_RESERVE - 1   # NCS + 10 + RAL + 10
for r in range(SPR_1, stack_end + 1):
    sp[f"X{r}"].border = BORD

# Y: МДФ_Плёнка — артикулы Adilet (бренд «Adilet» — 4-й в Спис_Бренд)
put(sp, "Y4", "МДФ_Плёнка", font=Font(bold=True, size=10), border=False)
for i, v in enumerate(ART_ADET):
    put(sp, f"Y{SPR_1 + i}", v, border=False)
adet_end = spr_end(nA)
for r in range(SPR_1, adet_end + 1):
    sp[f"Y{r}"].border = BORD

# Поясняющая строка — в строке 2 (под стеком артикулов она за пределами экрана): перенос по
# предложениям, слияние A2:Q2, перенос по ширине.
put(sp, "A2",
    "Список артикулов в СМЕТЕ подбирается автоматически по бренду плиты: у плит Egger — артикулы "
    "Egger, у Kronospan — Kronospan, у МДФ Эмаль — общий список цветов NCS и RAL, у МДФ Плёнка "
    "ПВХ — Adilet, у З/С — ХДФ.\n"
    "Если бренд «—», артикул вводится вручную.\n"
    "Новый артикул — дописать в конец столбца нужного бренда; запас на рост уже заложен.\n"
    "Порядок столбцов повторяет порядок брендов — не переставляйте столбцы местами.",
    font=NOTE_FONT, border=False)
sp.merge_cells("A2:Q2")
sp["A2"].alignment = Alignment(wrap_text=True, vertical="top", horizontal="left")
sp.row_dimensions[2].height = 60

# Таблица соответствия «ед. закупки → тип пересчёта» — источник авто-колонки F в КОНВЕРТАТОРЕ.
# Зона B — столбцы S/T (левее — разделитель R и зона списков; правее — разделитель U и артикулы)
put(sp, "S4", "Соотв_Ед_Пересч", font=Font(bold=True, size=10), border=False)
CORR = [("лист", "площадь"), ("рулон", "площадь"), ("упаковка", "кол-во"),
        ("мешок", "кол-во"), ("хлыст", "длина")]
for i, (edz, tip) in enumerate(CORR):
    put(sp, f"S{SPR_1 + i}", edz, border=True)
    put(sp, f"T{SPR_1 + i}", tip, border=True)
# Запас строк под новые соответствия (пустые, с границами)
CORR_END = spr_end(len(CORR))
for r in range(SPR_1 + len(CORR), CORR_END + 1):
    sp[f"S{r}"].border = BORD
    sp[f"T{r}"].border = BORD
# Выпадающие списки в таблице соответствия: левая колонка S (ед. закупки) — из Спис_ЕдЗап,
# правая T (тип пересчёта) — из Спис_ТипПересч. Контроль строгий: опечатка в сопоставлении
# молча обнулит строку F в КОНВЕРТАТОРЕ.
for _col, _src in (("S", "Спис_ЕдЗап"), ("T", "Спис_ТипПересч")):
    _dv = DataValidation(type="list", formula1=_src, allow_blank=True, showErrorMessage=True)
    sp.add_data_validation(_dv)
    _dv.add(f"{_col}{SPR_1}:{_col}{CORR_END}")

# Ширины всех столбцов СПРАВОЧНИКОВ — от контента: max(имя в строке 4, самая длинная длина
# значения) + 3; обрезание исключено по построению, пересчёт автоматический при пересборке.
def _w(name, vals):
    # ширина от фактического содержимого: кириллический знак шире «эталочного» нуля Excel
    # (AutoFit ≈ длина×1.05+2), поэтому ×1.05 + запас 3 — согласовано с _fit_w и порогом
    # accept_check.py (иначе стеки артикулов с длинными описаниями обрезаются).
    return round(max(len(str(name)), max((len(str(v)) for v in vals), default=0)) * 1.05 + 3)

_sp_w = {col: _w(name, vals) for col, (name, vals) in LISTS.items()}
for _col, (_name, _vals) in COUNTERS.items():
    _sp_w[_col] = _w(_name, _vals)
for _col, _rng_name, _vals, _n in ART_COLS:
    _sp_w[_col] = _w(_rng_name, _vals)
_sp_w["X"] = _w("МДФ_Эмаль", ART_NCS + ART_RAL)   # стек: NCS + запас + RAL + запас
_sp_w["Y"] = _w("МДФ_Плёнка", ART_ADET)           # Adilet + запас
_sp_w["S"] = _w("Соотв_Ед_Пересч", [c[0] for c in CORR])
_sp_w["T"] = _w("Соотв_Ед_Пересч", [c[1] for c in CORR])
# Разделители зон R и U — пустые, той же ширины, что левый жёлоб листа (столбец A, 2,5)
widths(sp, {"A": 2.5, "R": 2.5, "U": 2.5, **_sp_w})
sp.freeze_panes = "A5"   # закреплены строки 1–4 (заголовок + имена диапазонов)
sp.print_title_rows = "1:4"   # повторять на каждой странице печати (решение владельца 21.12.2026)
# Область печати — от фактического конца зоны A (стеки артикулов на бумагу не нужны —
# зона C за разделителем U)
_zone_a_end = max(spr_end(len(v)) for _, v in LISTS.values())
_zone_a_end = max(_zone_a_end, max(spr_end(len(v)) for _, v in COUNTERS.values()))
print_setup(sp, f"A1:Q{_zone_a_end}", "landscape")

# =============================================================== TARGET=order: лист «Сводка»
# Шаблон заказа «АвтоСмета_Pro_Проект.xlsx»: лист «Сводка» — ЧИСТАЯ ТАБЛИЦА для Power Query.
# Агрегатор «КП Общее» вытаскивает её из каждого заказа запросом PQ (настройка:
# «Собранная смета\PQ_инструкция.md») и грузит в лист «Данные». Строка 1 — заголовки,
# строка 2 — значения, больше на листе ничего: столбцы не переименовывать, строк над
# таблицей и справа от неё не добавлять. Справочные листы здесь — снимок цен, прячем:
# пользователь работает в СМЕТА / КП / КП МИНИ.
if TARGET == "order":
    sv = wb.create_sheet("Сводка", 3)   # сразу после СМЕТА
    sv.sheet_properties.tabColor = "7030A0"
    sv.sheet_view.showGridLines = False
    for _i, _h in enumerate(("Проект", "Клиент", "Материалы", "Фурнитура", "Услуги", "Итого")):
        put(sv, f"{chr(65 + _i)}1", _h, fill=HDR_FILL, font=HDR_FONT, align=CTR)
    put(sv, "A2", "=IF('СМЕТА'!H2<>\"\",'СМЕТА'!H2,IF('СМЕТА'!D2<>\"\",'СМЕТА'!D2,\"—\"))")
    put(sv, "B2", "='СМЕТА'!D2")
    put(sv, "C2", f"=SUM('СМЕТА'!I{S1_1}:I{S1_N})", fmt=MONEY2, align=RIGHT)
    put(sv, "D2", f"=SUM('СМЕТА'!I{S2_1}:I{S2_N})", fmt=MONEY2, align=RIGHT)
    put(sv, "E2", f"=SUM('СМЕТА'!I{S3_1}:I{S3_N})", fmt=MONEY2, align=RIGHT)
    put(sv, "F2", "=SUM(C2:E2)", fmt=MONEY2, font=Font(bold=True, size=10), align=RIGHT, fill=TOT_FILL)
    for _c, _w in (("A", 28), ("B", 22), ("C", 14), ("D", 14), ("E", 14), ("F", 14)):
        sv.column_dimensions[_c].width = _w
    sv.sheet_state = "hidden"   # «Сводка» — технический лист (её читает PQ), от пользователя скрыт
    for _s in ("МАТЕРИАЛЫ", "ФУРНИТУРА", "УСЛУГИ", "КОНВЕРТАТОР", "Настройки", "СПРАВОЧНИКИ"):
        wb[_s].sheet_state = "hidden"

# =============================================================== именованные диапазоны
NAMES = {
    # Настройки — строки сдвинуты на 1 вниз (пустая строка после заголовка, гайдлайн 20.12.2026).
    # Правило владельца 20.12.2026: КАЖДОЙ ячейке-значению Настроек — имя; ссылки во всех
    # листах идут только через имена (адресные ссылки ломались при перестройке строк).
    "БазоваяНаценка":  "Настройки!$C$4",
    "МетодОкругления": "Настройки!$C$6",
    "Округление":      "Настройки!$C$5",
    "СкидкаПоУм":      "Настройки!$C$8",
    "МонтажПоУм":      "Настройки!$C$9",
    "МонтажБаза":      "Настройки!$C$14",
    "Спис_МонтажБаза": "Настройки!$E$14:$F$14",
    "ДоставкаПоУм":    "Настройки!$C$10",
    "ПодъёмПоУм":      "Настройки!$C$11",
    "ЗамерПоУм":       "Настройки!$C$12",
    "СрокКП":          "Настройки!$C$13",
    # Реквизиты компании (строки 16–21) — шапки КП/КП МИНИ ссылаются только через эти имена
    "НазваниеКомпании": "Настройки!$C$16",
    "ТелефонКомпании":  "Настройки!$C$17",
    "ПочтаКомпании":    "Настройки!$C$18",
    "ИННКомпании":      "Настройки!$C$19",
    "АдресКомпании":    "Настройки!$C$20",
    "КонтактноеЛицо":   "Настройки!$C$21",
    # Динамические списки наименований из блоков ПРАЙСА (высота — от ввода, не от формулы)
    "ПР_МАТ_ИМЕНА":    f"OFFSET('МАТЕРИАЛЫ'!$C${P0_1},0,0,COUNTA('МАТЕРИАЛЫ'!$D${P0_1}:$D${P0_N}),1)",
    "Фурнитура_ИМЕНА": f"OFFSET('ФУРНИТУРА'!$C${P1_1},0,0,COUNTA('ФУРНИТУРА'!$C${P1_1}:$C${P1_N}),1)",
    "Услуги_ИМЕНА":    f"OFFSET('УСЛУГИ'!$C${P2_1},0,0,COUNTA('УСЛУГИ'!$C${P2_1}:$C${P2_N}),1)",
}
# Имена СПРАВОЧНИКОВ строятся от фактических концов зон (граница = именованный диапазон,
# правило 3 ТЗ §4): списки и счётчики — по столбцам LISTS/COUNTERS; таблица — R/S;
# артикулы — по столбцам ART_COLS (зеркало Спис_Бренд) + составные стеки X/Y.
for _col, (_name, _vals) in LISTS.items():
    NAMES[_name] = f"СПРАВОЧНИКИ!${_col}${SPR_1}:${_col}${spr_end(len(_vals))}"
for _col, (_name, _vals) in COUNTERS.items():
    NAMES[_name] = f"СПРАВОЧНИКИ!${_col}${SPR_1}:${_col}${spr_end(len(_vals))}"
NAMES["Соотв_Ед_Пересч"] = f"СПРАВОЧНИКИ!$S${SPR_1}:$T${CORR_END}"
for _col, _rng_name, _vals, _n in ART_COLS:
    NAMES[_rng_name] = f"СПРАВОЧНИКИ!${_col}${SPR_1}:${_col}${spr_end(_n)}"
NAMES["МДФ_Эмаль"] = f"СПРАВОЧНИКИ!$X${SPR_1}:$X${stack_end}"   # общий NCS+RAL (стек с запасом внутри)
NAMES["МДФ_Плёнка"] = f"СПРАВОЧНИКИ!$Y${SPR_1}:$Y${adet_end}"   # артикулы Adilet + запас
NAMES["Adilet"] = NAMES["МДФ_Плёнка"]                           # дубликат — НЕ удалять
for name, ref in NAMES.items():
    wb.defined_names[name] = DefinedName(name, attr_text=ref)

# TARGET=price: в ПРАЙС.xlsx остаются только справочные листы (МАТЕРИАЛЫ, ФУРНИТУРА,
# УСЛУГИ, КОНВЕРТАТОР, Настройки, СПРАВОЧНИКИ). Листы заказа удаляются: именованные
# диапазоны смотрят лишь на справочные листы, областей печати «висящих» ссылок не остаётся.
if TARGET == "price":
    for _s in ("КП", "КП МИНИ", "СМЕТА"):
        if _s in wb.sheetnames:
            wb.remove(wb[_s])

wb.calculation.fullCalcOnLoad = True
wb.active = 0
# Технические атрибуты файла — автор вместо «openpyxl» (по умолчанию у openpyxl)
wb.properties.creator = "mineshanya"
wb.properties.lastModifiedBy = "mineshanya"

# САМОПРОВЕРКА: баланс скобок в формулах — дисбаланс делает файл не открываемым в Excel
_bad = []
for ws in wb.worksheets:
    for row in ws.iter_rows():
        for c in row:
            v = c.value
            if isinstance(v, str) and v.startswith("="):
                depth, in_q = 0, False
                for ch in v:
                    if ch == '"':
                        in_q = not in_q
                    elif not in_q:
                        if ch == "(":
                            depth += 1
                        elif ch == ")":
                            depth -= 1
                        if depth < 0:
                            break
                if depth != 0:
                    _bad.append(f"{ws.title}!{c.coordinate}: {v[:70]}")
if _bad:
    raise SystemExit("Дисбаланс скобок в формулах:\n" + "\n".join(_bad[:10]))

os.makedirs(os.path.dirname(OUT), exist_ok=True)
wb.save(OUT)
print(f"Сохранено: {OUT}")
print("Листы:", wb.sheetnames)
print("Именованные диапазоны:", len(wb.defined_names))
print(f"Артикулы: Egger={nE}, Kronospan={nK}, NCS={nN}, RAL={nR}, Adilet={nA} "
      f"TSS_Smart={nTS}, TSS_Cleaf={nTC}, AGT={nAG}, AGT_Supramat={nAS}, Evogloss={nEV}, "
      f"EP_Top={nET}, EP_Smart={nES}, ХДФ={nHDF} (резерв +{SPR_RESERVE} строк, область не менее {SPR_MIN_ROWS})")