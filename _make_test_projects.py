# -*- coding: utf-8 -*-
"""Два тестовых заказа для системы из трёх файлов: «Проект 1» и «Проект 2».

Создаются копиями шаблона «АвтоСмета_Pro_Проект.xlsx»:
  • «Проект 1» — демо-данные СМЕТЫ как есть;
  • «Проект 2» — те же позиции с удвоенным количеством (итог ровно в 2 раза больше).
Название проекта пишется в СМЕТА!H2 (Объект) — его «Сводка» читает в поле «Проект».
Имена файлов соответствуют шаблону скана агрегатора «АвтоСмета_Pro_Проект*.xlsx»
(шаблон без суффикса агрегатор пропускает).
"""
import os
from openpyxl import load_workbook

HERE = os.path.dirname(os.path.abspath(__file__))
FOLDER = os.path.join(HERE, "Собранная смета")
TEMPLATE = os.path.join(FOLDER, "АвтоСмета_Pro_Проект.xlsx")

# Строки блоков СМЕТЫ (как в генераторе): МАТЕРИАЛЫ 7–21, ФУРНИТУРА 24–43, УСЛУГИ 46–55
BLOCKS = [(7, 21), (24, 43), (46, 55)]


def make(file_name, project_name, qty_mult):
    wb = load_workbook(TEMPLATE)
    sm = wb["СМЕТА"]
    sm["H2"] = project_name  # Объект — «Сводка» берёт отсюда название проекта
    changed = 0
    for r1, r2 in BLOCKS:
        for r in range(r1, r2 + 1):
            if sm[f"D{r}"].value not in (None, ""):  # в строке есть наименование
                g = sm[f"G{r}"].value
                if isinstance(g, (int, float)):
                    sm[f"G{r}"] = g * qty_mult
                    changed += 1
    out = os.path.join(FOLDER, file_name)
    wb.save(out)
    print(f"Сохранено: {out}  (проект «{project_name}», строк с qty: {changed})")


make("АвтоСмета_Pro_Проект 1.xlsx", "Проект 1", 1)
make("АвтоСмета_Pro_Проект 2.xlsx", "Проект 2", 2)