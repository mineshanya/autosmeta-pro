# -*- coding: utf-8 -*-
"""Три примера заказов из нового шаблона (ровно 3, решение владельца 20.12.2026).
Данные — только из каталога ПРАЙСА. Имена материалов собираются по правилу ТЗ §6.1
(генератор пишет их формулой без кэша), фурнитура/услуги — поиск по артикулу.
"""
import openpyxl, os, shutil

ROOT = r"P:\Projects\Strata_Basalt\Mebel_Calc"
FOLDER = os.path.join(ROOT, "Собранная смета")
TPL = os.path.join(ROOT, "АвтоСмета_Pro_Проект.xlsx")
PRICE = os.path.join(FOLDER, "ПРАЙС.xlsx")

# карта «артикул -> наименование» из ФУРНИТУРЫ и УСЛУГ (столбец C — статика)
art2name = {}
pw = openpyxl.load_workbook(PRICE)
for sn, r1, r2 in (("ФУРНИТУРА", 6, 66), ("УСЛУГИ", 6, 20)):
    ws = pw[sn]
    for r in range(r1, r2 + 1):
        art = ws.cell(row=r, column=5).value   # E — Артикул
        nm = ws.cell(row=r, column=3).value    # C — Наименование
        if art and nm:
            art2name[str(art)] = str(nm)
pw.close()


def mat_name(vid, brand, var, thr):
    """Правило ТЗ §6.1: первое слово Вида, толщина мм, остаток Вида, бренд, (склейка)."""
    parts = [vid.split(" ", 1)[0], f"{thr} мм"]
    if " " in vid:
        parts.append(vid.split(" ", 1)[1])
    if brand not in ("—", "", None):
        parts.append(str(brand))
    if var == "склейка":
        parts.append("(склейка)")
    return " ".join(parts)


EXAMPLES = [
    dict(n=1, obj="Шкаф купе — прихожая", client="ООО «Ромашка»", order="2026-015",
         mat=[("Корпус", mat_name("ЛДСП", "Egger", "—", 16), 8.5),
              ("Цоколь", mat_name("ЛДСП", "Egger", "—", 25), 1.2)],
         fur=[("Фасады", "AR-01", 3), ("Фасады", "DV-01", 2), ("Прочее", "KR-04", 25)],
         usl=[]),
    dict(n=2, obj="Глухой платяной шкаф — распашной ЛДСП", client="ИП Смирнов А. А.", order="2026-016",
         mat=[("Корпус", mat_name("ЛДСП", "Egger", "—", 16), 9.5),
              ("Фасады", mat_name("ЛДСП", "Egger", "—", 25), 3.2)],
         fur=[("Фасады", "PT-102", 12), ("Ящики", "YW-02", 2),
              ("Ящики", "NP-03", 2), ("Корпус", "OP-01", 4),
              ("Фасады", "RK-01", 2), ("Прочее", "KR-04", 30)],
         usl=[]),
    dict(n=3, obj="Витрина: стекло, алюминий, подсветка", client="ТК «Мельница»", order="2026-017",
         mat=[("Корпус", mat_name("ЛДСП", "Egger", "—", 16), 6.0),
              ("Полки", mat_name("Стекло", "Осветлённое", "—", 4), 3.5)],
         fur=[("Фасады", "PF-01", 12), ("Фасады", "PT-08", 4),
              ("Подсветка", "PR-01", 6), ("Подсветка", "LT-01", 6),
              ("Подсветка", "TR-01", 1), ("Подсветка", "SW-01", 1)],
         usl=[("Подсветка", "У-13", 1)]),
]

def block_first(sm, title):
    # первая строка ДАННЫХ блока: титул в столбце B, заголовок +1, данные +2
    for r in range(1, 120):
        v = sm.cell(row=r, column=2).value
        if isinstance(v, str) and v.strip() == title:
            return r + 2
    raise SystemExit(f"Блок «{title}» не найден в СМЕТЕ")

for ex in EXAMPLES:
    dest = os.path.join(FOLDER, f"АвтоСмета_Pro_Проект {ex['n']}.xlsx")
    shutil.copy(TPL, dest)
    wb = openpyxl.load_workbook(dest)
    sm = wb["СМЕТА"]
    M1 = block_first(sm, "МАТЕРИАЛЫ")
    M2 = block_first(sm, "ФУРНИТУРА")
    M3 = block_first(sm, "УСЛУГИ")
    for i, (prim, name, qty) in enumerate(ex["mat"]):
        sm.cell(row=M1 + i, column=3).value = prim    # C — Применение
        sm.cell(row=M1 + i, column=4).value = name    # D — Наименование
        sm.cell(row=M1 + i, column=7).value = qty     # G — Кол-во
    for i, (prim, art, qty) in enumerate(ex["fur"]):
        nm = art2name[art]
        sm.cell(row=M2 + i, column=3).value = prim
        sm.cell(row=M2 + i, column=4).value = nm
        sm.cell(row=M2 + i, column=7).value = qty
    for i, (prim, art, qty) in enumerate(ex["usl"]):
        nm = art2name[art]
        sm.cell(row=M3 + i, column=3).value = prim
        sm.cell(row=M3 + i, column=4).value = nm
        sm.cell(row=M3 + i, column=7).value = qty
    sm["H2"] = ex["obj"]
    sm["D2"] = ex["client"]
    sm["H3"] = ex["order"]
    wb.save(dest)
    print(f"Проект {ex['n']}: {ex['obj']} — мат {len(ex['mat'])}, фур {len(ex['fur'])}, усл {len(ex['usl'])}")

# лишнее удалить: ровно 3 примера
old4 = os.path.join(FOLDER, "АвтоСмета_Pro_Проект 4.xlsx")
if os.path.exists(old4):
    os.remove(old4)
    print("Удалён Проект 4 (лишний)")
print("ГОТОВО")