# -*- coding: utf-8 -*-
"""Единый источник истины + агрегатор по гайдлайну 20.12.2026 (v3).
Часть A: «Настройки» заказов -> ссылки на ПРАЙС.xlsx!Настройки (столбец C), включая
реквизиты компании (строки 16–20); каждая ячейка Настроек получает имя, шапки КП/КП МИНИ
ссылаются только через имена; первые 5 строк МАТЕРИАЛЫ/ФУРНИТУРА/УСЛУГИ закрепляются.
Часть B: группы «КП Общее» с тестом переоткрытия после каждой:
  G0 скрытый «Настройки»: метки B, значения C (ссылки), рамка 2..20 A..D, примечание, компания;
  G1 СМЕТА ОБЩАЯ: «База монтажа» убрана, база — в подписи «Монтаж, %» в скобках;
  G9 скрытый «СПРАВОЧНИКИ»: зеркала списков-счётчиков ПРАЙСА (ВНЕ_СПР_* -> INDEX);
  G2 DV правил — из имён списков (Спис_ДаНет/Счёт_Проц/Счёт_Крупные), как в АвтоСмета;
  G10 флаг у каждой доп. услуги, скидка со знаком минус, ИТОГО — от имени «Округление»;
  G11 шапки КП/КП МИНИ — формулы из имён Настроек агрегатора;
  G3 КП строка 24 = ссылка на строку 22 СМЕТЫ ОБЩЕЙ;
  G4 ширина колонки «Проект» +20% (КП, КП МИНИ, СМЕТА ОБЩАЯ);
  G5 КП МИНИ: строка клиента — жирные чёрные метки, значение кремовым;
  G6 «Данные»: три проекта.
NumberFormat через COM НЕ используем (§14 ТЗ п.13).
"""
import os, shutil, pythoncom, win32com.client as win32
import re
FOLDER = r"P:\Projects\Strata_Basalt\Mebel_Calc\Собранная смета"
P = os.path.join(FOLDER, "КП Общее.xlsx")
GOOD = r"P:\Projects\Strata_Basalt\Mebel_Calc\_tmp_good_agg.xlsx"
BLUE = 68 + 114 * 256 + 196 * 65536
CREAM = 0xCCF2FF
BLACK = 0
SET_ROWS = [("БазоваяНаценка", 4), ("МетодОкругления", 6), ("Округление", 5), ("СкидкаПоУм", 8),
            ("МонтажПоУм", 9), ("ДоставкаПоУм", 10), ("ПодъёмПоУм", 11),
            ("ЗамерПоУм", 12), ("СрокКП", 13), ("МонтажБаза", 14)]
# Реквизиты компании (строки 16–21) — те же правила: имя ячейке, ссылки только через имя
COMPANY = [("НазваниеКомпании", 16), ("ТелефонКомпании", 17), ("ПочтаКомпании", 18),
           ("ИННКомпании", 19), ("АдресКомпании", 20), ("КонтактноеЛицо", 21)]
LBL = {"БазоваяНаценка": "Базовая наценка на всё, %", "МетодОкругления": "Метод округления",
       "Округление": "Округлять цены до, ₽ (шаг)",
       "СкидкаПоУм": "Скидка клиента по умолчанию, %", "МонтажПоУм": "Монтаж по умолчанию, %",
       "ДоставкаПоУм": "Доставка по умолчанию, ₽", "ПодъёмПоУм": "Подъём по умолчанию, ₽",
       "ЗамерПоУм": "Замер по умолчанию, ₽", "СрокКП": "Срок действия КП, дн.",
       "МонтажБаза": "Монтаж считать от суммы",
       "НазваниеКомпании": "Наименование компании", "ТелефонКомпании": "Телефон",
       "ПочтаКомпании": "E-mail", "ИННКомпании": "ИНН", "АдресКомпании": "Адрес",
       "КонтактноеЛицо": "Контактное лицо"}
# Зеркала списков-счётчиков ПРАЙСА для выпадающих правил СМЕТЫ ОБЩЕЙ (столбцы СПРАВОЧНИКОВ
# источника; гайдлайн владельца 20.12.2026: DV берёт значения из скрытого СПРАВОЧНИКА агрегатора,
# а он — из ПРАЙС.xlsx; как в АвтоСмета: Спис_ДаНет / Счёт_Проц / Счёт_Крупные)
SPR_MIRROR = [("ДаНет", "L", 5, 19, "Спис_ДаНет"),
              ("Крупные", "O", 5, 114, "Счёт_Крупные"),
              ("Проц", "P", 5, 35, "Счёт_Проц")]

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


# Закрепление верхних строк — НЕ через COM FreezePanes: в headless-среде он ненадёжен
# (при Visible=False закрепляет по сохранённому состоянию вида — тест 20.12.2026 дал
# pane в J33 вместо A6). Делается прямой правкой XML (freeze_surgery.py) после части A,
# когда файлы закрыты Excel.


def make_order_fn(i):
    def fn(wb):
        for nm in [n.Name for n in wb.Names if n.Name.startswith("ВНЕ_НАСТ_")]:
            wb.Names(nm).Delete()
        st = wb.Worksheets("Настройки")
        # параметры + реквизиты компании: каждая ячейка получает имя; ссылка из СМЕТЫ/КП —
        # только через имя (правило владельца 20.12.2026: адресные ссылки ломаются при перестройке)
        for key, row in SET_ROWS + COMPANY:
            wb.Names.Add(f"ВНЕ_НАСТ_{key}", f"='{FOLDER}\\[ПРАЙС.xlsx]Настройки'!$C${row}")
            st.Cells(row, 3).Formula = f"=INDEX(ВНЕ_НАСТ_{key},1)"
            try:
                wb.Names(key).Delete()
            except Exception:
                pass
            wb.Names.Add(key, f"=Настройки!$C${row}")
        # шапки КП/КП МИНИ — через имена (ранее висели на адресах B15:B17 и после сдвига строк
        # смотрели в пустую строку-разделитель — связи были потеряны); раскладка шапки компании
        # (решение владельца 20.12.2026): строка 2 — наименование, строка 3 — адрес слева + ИНН
        # справа, строка 4 — телефон · e-mail · контактное лицо
        ws_kp = wb.Worksheets("КП")
        ws_kp.Range("B2").Formula = "=НазваниеКомпании"
        ws_kp.Range("B3").Formula = '=АдресКомпании&"  ·  ИНН "&ИННКомпании'
        ws_kp.Range("B4").Formula = '=ТелефонКомпании&"  ·  "&ПочтаКомпании&"  ·  "&КонтактноеЛицо'
        ws_kpm = wb.Worksheets("КП МИНИ")
        ws_kpm.Range("B2").Formula = "=НазваниеКомпании"
        ws_kpm.Range("B3").Formula = '=АдресКомпании&"  ·  ИНН "&ИННКомпании'
        ws_kpm.Range("B4").Formula = '=ТелефонКомпании&"  ·  "&ПочтаКомпании&"  ·  "&КонтактноеЛицо'
        excel.CalculateFull()
        print(f"    Проект {i}: скидка C8 =", st.Cells(8, 3).Value,
              "| компания C16 =", st.Cells(16, 3).Value)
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
    for idx, (key, row_src) in enumerate(SET_ROWS + COMPANY):
        r = row_src                      # строки как в источнике (3..20 с разделителями 7 и 15)
        st.Cells(r, 2).Value = LBL[key]
        try:
            wb.Names(f"ВНЕ_НАСТ_{key}").Delete()
        except Exception:
            pass
        wb.Names.Add(f"ВНЕ_НАСТ_{key}", f"='{FOLDER}\\[ПРАЙС.xlsx]Настройки'!$C${row_src}")
        st.Cells(r, 3).Formula = f"=INDEX(ВНЕ_НАСТ_{key},1)"
        try:
            wb.Names(key).Delete()
        except Exception:
            pass
        wb.Names.Add(key, f"=Настройки!$C${r}")
        # стиль как в ПРАЙСе: метка — жирная 10 без рамки и заливки, значение —
        # кремовое с тонкой рамкой 11 пт (иначе строки «сыпятся» и выпадают из гайдлайна)
        st.Cells(r, 2).Font.Bold = True
        st.Cells(r, 2).Font.Size = 10
        st.Cells(r, 3).Interior.Color = 0xCCF2FF
        st.Cells(r, 3).Font.Size = 11
        for col in (2, 3):
            st.Cells(r, col).Borders.LineStyle = 1
            st.Cells(r, col).Borders.Weight = 2
        st.Cells(r, 2).Borders.LineStyle = -4142     # метка без рамки (как B16:B20 ПРАЙСА)
    ring_com(st, 3, 22, 1, 4)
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
    # строка 32 — «Монтаж, %» (после удаления строки 24 блок смещён на -1)
    if str(so.Range("C32").Formula or "").startswith('="Монтаж, % ('):
        print("    g1: база уже в скобках — пропуск (идемпотентно)")
        return
    so.Range("C32").Formula = '="Монтаж, % ("&LOWER(МонтажБаза)&")"'
    so.Range("E33").Formula = ('=IF($B33="Нет",0,ROUND(IF(МонтажБаза="От суммы со скидкой",'
                               'E27,E24)*E32/100,2))')
    so.PageSetup.PrintArea = "A1:G35"


def g9(wb):
    """Скрытый «СПРАВОЧНИКИ» агрегатора: зеркала столбцов-счётчиков ПРАЙСА.
    Значения тянутся из ПРАЙС.xlsx через ВНЕ_СПР_* (единственный источник истины);
    локальные имена списков смотрят на зеркала — DV работают и при закрытом ПРАЙСЕ."""
    names = [wb.Worksheets(j + 1).Name for j in range(wb.Worksheets.Count)]
    if "СПРАВОЧНИКИ" in names:
        wb.Worksheets("СПРАВОЧНИКИ").Delete()
    sp = wb.Worksheets.Add()
    sp.Name = "СПРАВОЧНИКИ"
    sp.Visible = False
    sp.Range("A1").Value = ("СПРАВОЧНИКИ — зеркала списков и счётчиков ПРАЙС.xlsx "
                            "(значения подтягиваются автоматически)")
    sp.Range("A1").Font.Bold = True
    sp.Range("A1").Font.Size = 14
    for key, col, r1, r2, lname in SPR_MIRROR:
        sp.Range(f"{col}4").Value = lname
        sp.Range(f"{col}4").Font.Bold = True
        vne = f"ВНЕ_СПР_{key}"
        try:
            wb.Names(vne).Delete()
        except Exception:
            pass
        wb.Names.Add(vne, f"='{FOLDER}\\[ПРАЙС.xlsx]СПРАВОЧНИКИ'!${col}${r1}:${col}${r2}")
        for r in range(r1, r2 + 1):
            sp.Range(f"{col}{r}").Formula = (
                f'=IF(ISBLANK(INDEX({vne},ROW()-{r1 - 1})),"",INDEX({vne},ROW()-{r1 - 1}))')
        try:
            wb.Names(lname).Delete()
        except Exception:
            pass
        wb.Names.Add(lname, f"=СПРАВОЧНИКИ!${col}${r1}:${col}${r2}")
    sp.Columns("A").ColumnWidth = 2.5
    for col in ("L", "O", "P"):
        sp.Columns(col).ColumnWidth = 14
    excel.CalculateFull()


def g2(wb):
    """DV правил СМЕТЫ ОБЩЕЙ — из имён списков (как в АвтоСмета), а не инлайн-литаллов:
    флаги — Спис_ДаНет, проценты — Счёт_Проц, суммы доп. услуг — Счёт_Крупные."""
    so = wb.Worksheets("СМЕТА ОБЩАЯ")
    try:
        so.Cells.Validation.Delete()      # сносим старые DV (в т.ч. мусор H31, E28:E29)
    except Exception:
        pass
    for addr, lst in (("B29:B33", "Спис_ДаНет"), ("E25", "Счёт_Проц"),
                      ("E29:E31", "Счёт_Крупные"), ("E32", "Счёт_Проц")):
        rng = so.Range(addr)
        # ВАЖНО: Formula1 — ТОЛЬКО с ведущим «=» («=Счёт_Проц»): COM сохраняет имя как
        # ссылку. Без «=» Excel пишет DV литералом <formula1>"Счёт_Проц"</formula1> и в
        # выпадающем списке показывается САМО ИМЯ вместо значений (инцидент 20.12.2026).
        v = rng.Validation.Add(Type=3, AlertStyle=2, Operator=1, Formula1="=" + lst)
        # ShowErrorMessage через COM не ставится (§14); стиль «предупреждение» — ручной ввод возможен


def g10(wb):
    """Единство с АвтоСмета: у каждой доп. услуги свой флаг (в т.ч. «Монтаж, ₽»),
    скидка — со знаком минус, ИТОГО округляется по настройке «Округление» (не литералу 50)."""
    so = wb.Worksheets("СМЕТА ОБЩАЯ")
    src, dst = so.Range("B32"), so.Range("B33")
    src.Copy()
    dst.PasteSpecial(Paste=-4122)         # только оформление флага
    excel.CutCopyMode = False
    dst.Value = "Да"
    so.Range("E33").Formula = ('=IF($B33="Нет",0,ROUND(IF(МонтажБаза="От суммы со скидкой",'
                               'E27,E24)*E32/100,2))')
    so.Range("E26").Formula = "=-ROUND(E24*E25/100,2)"
    so.Range("E27").Formula = "=E24+E26"
    so.Range("E34").Formula = ('=IFERROR(ROUNDUP((E27+E29+E30+E31+E33)/Округление,0)*Округление,'
                               'ROUND(E27+E29+E30+E31+E33,2))')


def g11(wb):
    """Шапка организации на КП и КП МИНИ — цепочка: ПРАЙС!Настройки -> Настройки агрегатора
    (имена НазваниеКомпании/ТелефонКомпании/ПочтаКомпании/АдресКомпании/ИННКомпании) -> строки 2–3.
    Строка 3 — полный состав компании (адрес · телефон · e-mail · ИНН), перенос включён."""
    # раскладка шапки компании агрегатора (решение владельца 20.12.2026):
    # КП — строка 3 адрес слева + ИНН справа, строка 4 телефон·e-mail·контакт;
    # КП МИНИ — строки 3 адрес, 4 ИНН, 5 телефон·e-mail, 6 контактное лицо.
    kp = wb.Worksheets("КП")
    kp.Range("B2").Formula = "=НазваниеКомпании"
    kp.Range("B3").Formula = '=АдресКомпании&"  ·  ИНН "&ИННКомпании'
    kp.Range("B4").Formula = '=ТелефонКомпании&"  ·  "&ПочтаКомпании&"  ·  "&КонтактноеЛицо'
    kpm = wb.Worksheets("КП МИНИ")
    kpm.Range("B2").Formula = "=НазваниеКомпании"
    kpm.Range("B3").Formula = "=АдресКомпании"
    kpm.Range("B4").Formula = '="ИНН "&ИННКомпании'
    kpm.Range("B5").Formula = '=ТелефонКомпании&"  ·  "&ПочтаКомпании'
    kpm.Range("B6").Formula = "=КонтактноеЛицо"


def g3(wb):
    kp = wb.Worksheets("КП")
    # ИТОГО — литерал и суммы колонок таблицы листа (обращение по умной таблице)
    kp.Range("B27").Value = "ИТОГО"
    for col, tcol in (("C", "Материалы, ₽"), ("D", "Фурнитура, ₽"),
                      ("E", "Услуги, ₽"), ("F", "Итого, ₽")):
        kp.Range(f"{col}27").Formula = f"=SUM(Таб_КП_Проекты[{tcol}])"


def g4(wb):
    for sn in ("КП", "КП МИНИ", "СМЕТА ОБЩАЯ"):
        # 30.55 -> в файле 31.285 знака = 26 + 20.3% (Excel пересчитывает единицы ширины)
        wb.Worksheets(sn).Columns("B").ColumnWidth = 30.55


def g7(wb):
    # метка строки итогов КП — копия листа правил (СМЕТА ОБЩАЯ, строка 22): «ИТОГО», в виде ссылки
    wb.Worksheets("КП").Range("B27").Value = "ИТОГО"   # литерал: обращение по ячейке не нужно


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


AGG_SO_B2 = ("Проекты подтягиваются автоматически из файлов заказов АвтоСмета_Pro "
             "(папка «Собранная смета»). Жёлтые ячейки — правила этого заказа: скидка, "
             "монтаж, доп. услуги — их можно менять вручную; всё остальное считается само.")
AGG_DATA_A1 = "ДАННЫЕ — список проектов из файлов АвтоСмета_Pro"
AGG_DATA_A2 = ("Этот лист заполняется сам из файлов заказов АвтоСмета_Pro в папке «Собранная смета». "
               "Чтобы обновить список: «Данные» → «Обновить всё». Столбцы и таблицу не переименовывайте "
               "и не удаляйте — лист берёт из них данные.")


TABLES_W10 = [("КП", "Таб_КП_Проекты", "B11:F26", 11),
              ("СМЕТА ОБЩАЯ", "Таб_СО_Проекты", "B6:F21", 6),
              ("КП МИНИ", "Таб_КПМ_Проекты", "B13:C28", 13)]


def g13(wb):
    """Умные таблицы раздела «Проекты в подборке» (решение владельца 20.12.2026):
    создание при отсутствии + стиль/полосатость/шапка по гайдлайну; идемпотентно.
    Строка ИТОГО и титулы раздела ВНЕ диапазонов таблиц — обращения других листов
    идут по адресам ячеек и не зависят от наличия таблицы."""
    for sn, name, ref, hdr in TABLES_W10:
        ws = wb.Worksheets(sn)
        names = [lo.Name for lo in ws.ListObjects]
        if name in names:
            lo = [x for x in ws.ListObjects if x.Name == name][0]
        else:
            if ws.Range(ref).MergeCells:
                print(f"    g13: {sn}: в {ref} слияния — таблица не создаётся")
                continue
            lo = ws.ListObjects.Add(1, ws.Range(ref), None, 1)
            lo.Name = name
        # стиль как у таблиц КП заказа: без именованного стиля и полосатости;
        # тонкие чёрные границы шапки и данных (решение владельца 20.12.2026)
        lo.TableStyle = ""
        m = re.match(r"([A-Z]+)(\d+):([A-Z]+)(\d+)", ref)
        c1, r1, c2, r2 = m.groups()
        b = ws.Range(f"{c1}{r1}:{c2}{r2}").Borders
        b.LineStyle = 1
        b.Weight = 2
        h = ws.Range(f"{c1}{hdr}:{c2}{hdr}")
        h.Interior.Color = 0xC47244          # 4472C4 в BGR — заливка гайдлайна
        h.Font.Color = 0xFFFFFF
        h.Font.Bold = True
        h.Font.Size = 10
        ws.Range(f"{c1}{int(r1) + 1}:{c2}{r2}").Interior.ColorIndex = -4142

    # Обращения к данным — через имена таблицы и колонок (решение владельца
    # 20.12.2026): слоты — INDEX(Запрос1[Колонка], индекс от строки, страж ROWS());
    # строки ИТОГО — суммы колонок таблиц листа. Переписываются на каждом прогоне.
    for sn, r1, r2, tbl in (("СМЕТА ОБЩАЯ", 7, 21, "Таб_СО_Проекты"),
                            ("КП", 12, 26, "Таб_КП_Проекты")):
        ws = wb.Worksheets(sn)
        off = r1 - 1                      # строка 5 данных = индекс 1
        for r in range(r1, r2 + 1):
            for col, zap in (("B", "Проект"), ("C", "Материалы"),
                             ("D", "Фурнитура"), ("E", "Услуги"), ("F", "Итого")):
                ws.Range(f"{col}{r}").Formula = (
                    f'=IF(ROW()-{off}>ROWS(Запрос1[Проект]),"",IF(INDEX(Запрос1[Проект],ROW()-{off})="","",'
                    f'INDEX(Запрос1[{zap}],ROW()-{off})))')
        itogo = 22 if sn == "СМЕТА ОБЩАЯ" else 27
        for col, tcol in (("C", "Материалы, ₽"), ("D", "Фурнитура, ₽"),
                          ("E", "Услуги, ₽"), ("F", "Итого, ₽")):
            ws.Range(f"{col}{itogo}").Formula = f"=SUM({tbl}[{tcol}])"
    wb.Worksheets("СМЕТА ОБЩАЯ").Range("E24").Formula = "=SUM(Таб_СО_Проекты[Итого, ₽])"
    kpm = wb.Worksheets("КП МИНИ")
    for r in range(14, 29):
        kpm.Range(f"B{r}").Formula = (
            f'=IF(ROW()-13>ROWS(Запрос1[Проект]),"",IF(INDEX(Запрос1[Проект],ROW()-13)="","",'
            f'INDEX(Запрос1[Проект],ROW()-13)))')
        kpm.Range(f"C{r}").Formula = (
            f'=IF(ROW()-13>ROWS(Запрос1[Проект]),"",IF(INDEX(Запрос1[Проект],ROW()-13)="","",'
            f'INDEX(Запрос1[Итого],ROW()-13)))')

    # Данные: таблица — СТРОГО вывод запроса (пустых «резервных» строк в диапазоне
    # быть не должно); фиолетовая заливка следует за строками таблицы, а не живёт
    # «резервом» (заглушка волны 6 снята решением владельца 20.12.2026)
    d = wb.Worksheets("Данные")
    dq = [x for x in d.ListObjects if x.Name == "Запрос1"][0]
    d.Range("A5:F19").Interior.ColorIndex = -4142
    nrows = dq.Range.Rows.Count - 1            # минус строка заголовков
    if nrows > 0:
        d.Range(f"A5:F{4 + nrows}").Interior.Color = 0xECDFF4   # E4DFEC в BGR


def g12(wb):
    """HowTo простым языком (решение владельца 20.12.2026): без «Power Query» —
    «подтягивается из файлов АвтоСмета_Pro»; плюс единая терминология итогов (семья «Итого»)."""
    wb.Worksheets("СМЕТА ОБЩАЯ").Range("B2").Value = AGG_SO_B2
    d = wb.Worksheets("Данные")
    d.Range("A1").Value = AGG_DATA_A1
    d.Range("A2").Value = AGG_DATA_A2
    so = wb.Worksheets("СМЕТА ОБЩАЯ")
    # блок итогов СМЕТЫ ОБЩЕЙ (после удаления строки 24): 24–27
    so.Range("B24").Value = "Итого до скидки, ₽"
    so.Range("B25").Value = "Скидка, %"
    so.Range("B26").Formula = '="Скидка "&E25&" %, ₽"'
    so.Range("B27").Value = "Итого со скидкой, ₽"
    # блок «ПРОМЕЖУТОЧНЫЕ ИТОГИ» КП (после удаления счётчика и строки «Скидка, %»):
    # титул 28, итого до 29, скидка с процентом 30, итого со 31; КП МИНИ — титул 29, суммы 30–32
    kp = wb.Worksheets("КП")
    kp.Range("B28").Value = "ПРОМЕЖУТОЧНЫЕ ИТОГИ"
    kp.Range("B29").Value = "Итого до скидки, ₽"
    kp.Range("B30").Formula = '="Скидка "&\'СМЕТА ОБЩАЯ\'!$E$25&" %, ₽"'
    kp.Range("B31").Value = "Итого со скидкой, ₽"
    kpm = wb.Worksheets("КП МИНИ")
    kpm.Range("B29").Value = "ПРОМЕЖУТОЧНЫЕ ИТОГИ"
    kpm.Range("B30").Value = "Итого до скидки, ₽"
    kpm.Range("B31").Value = "Скидка, %"
    kpm.Range("B32").Value = "Итого со скидкой, ₽"


def g5(wb):
    kpm = wb.Worksheets("КП МИНИ")
    # название компании в шапке — чёрным (не светло-серым), как на всех остальных листах выдачи
    kpm.Range("B2").Font.Color = BLACK
    kpm.Range("B2").Font.Italic = False
    # строки клиента/даты/срока — после расширения шапки компании это строки 7–9
    for addr in ("B7", "B8", "B9"):
        kpm.Range(addr).Font.Bold = True
        kpm.Range(addr).Font.Size = 10
        kpm.Range(addr).Font.Color = BLACK
    kpm.Range("C7").Interior.Color = CREAM
    for addr in ("C7", "C8", "C9"):
        kpm.Range(addr).Font.Size = 10
        kpm.Range(addr).Font.Color = BLACK


def g6(wb):
    ws = wb.Worksheets("Данные")
    ws.Tab.Color = 0xA03070                # фиолетовая вкладка — как «Сводка» заказов (7030A0)
    ws.Range("A5:F12").ClearContents()
    row = 5
    client_first = None
    for i in (1, 2, 3):
        src = excel.Workbooks.Open(os.path.join(FOLDER, f"АвтоСмета_Pro_Проект {i}.xlsx"))
        sv = src.Worksheets("Сводка")
        for c in range(1, 7):
            ws.Cells(row, c).Value = sv.Cells(2, c).Value
        if client_first is None:
            v = sv.Cells(2, 2).Value          # столбец «Клиент» Сводки заказа
            if v not in (None, ""):
                client_first = str(v)
        src.Close(SaveChanges=False)
        row += 1
    # Предзаполнение клиента (решение владельца 20.12.2026): первое непустое имя клиента
    # среди файлов заказов; клетки клиента КП/КП МИНИ остаются РУЧНЫМ вводом — правку
    # цепочка перезапишет при следующем прогоне.
    if client_first:
        wb.Worksheets("КП").Range("C5").Value = client_first
        wb.Worksheets("КП МИНИ").Range("C7").Value = client_first
        print(f"    клиент предзаполнен: {client_first}")


try:
    pw = excel.Workbooks.Open(os.path.join(FOLDER, "ПРАЙС.xlsx"))
    for i in (1, 2, 3):
        cycle(f"A Проект {i} Настройки->C", make_order_fn(i),
              path=os.path.join(FOLDER, f"АвтоСмета_Pro_Проект {i}.xlsx"), backup=False)
    pw.Close(SaveChanges=False)
    # закрепить первые 5 строк МАТЕРИАЛЫ/ФУРНИТУРА/УСЛУГИ заказов + повтор при печати —
    # XML-равка (файлы закрыты)
    import freeze_surgery
    for i in (1, 2, 3):
        p = os.path.join(FOLDER, f"АвтоСмета_Pro_Проект {i}.xlsx")
        freeze_surgery.set_freeze(p)
        freeze_surgery.set_print_titles(p, freeze_surgery.PRINT_TITLES_5)
        print(f"    Проект {i}: закрепление:", freeze_surgery.verify(p))
    pw = excel.Workbooks.Open(os.path.join(FOLDER, "ПРАЙС.xlsx"))
    cycle("G0 Настройки агрегатора (C + рамка + компания)", g0)
    cycle("G1 база монтажа -> скобки", g1)
    cycle("G9 СПРАВОЧНИКИ-зеркала из ПРАЙСА", g9)
    cycle("G2 DV-имена на правилах", g2)
    cycle("G10 флаги/скидка минус/округление", g10)
    cycle("G11 шапки КП из Настроек", g11)
    cycle("G3 ИТОГО КП по колонкам таблицы", g3)
    cycle("G4 ширина Проект +20%", g4)
    cycle("G5 стиль клиента КП МИНИ", g5)
    cycle("G6 данные 3 проектов", g6)
    cycle("G7 метка ИТОГО в КП", g7)
    cycle("G8 переносы и ширины", g8)
    cycle("G12 HowTo простым языком", g12)
    cycle("G13 умные таблицы «Проекты в подборке»", g13)
    pw.Close(SaveChanges=False)
    wb = excel.Workbooks.Open(P)
    so = wb.Worksheets("СМЕТА ОБЩАЯ")
    kpm = wb.Worksheets("КП МИНИ")
    kp = wb.Worksheets("КП")
    print("ИТОГ: E26 =", so.Range("E26").Value, "| C33 =", so.Range("C33").Value,
          "| E27 =", so.Range("E27").Value, "| E34 =", so.Range("E34").Value,
          "| E35 =", so.Range("E35").Value,
          "| КП C24 =", kp.Range("C24").Value,
          "| КП B2 =", kp.Range("B2").Value, "| КП B3 =", kp.Range("B3").Value,
          "| КП МИНИ B2 =", kpm.Range("B2").Value,
          "| ширина B КП =", kp.Columns("B").ColumnWidth)
    wb.Close(SaveChanges=False)
finally:
    excel.Quit(); pythoncom.CoUninitialize()
print("ГОТОВО")