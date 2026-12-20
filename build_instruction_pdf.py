# -*- coding: utf-8 -*-
"""Сборка PDF-инструкции «АвтоСмета Pro» — прямая вёрстка через PyMuPDF.

Текст инструкции берётся ИЗ md-файла (`Инструкция_АвтоСмета.md` — единственный
источник текста, ТЗ §15.2): скрипт рендерит его помощниками вёрстки (заголовки →
синие полосы, списки → буллеты, врезки «Совет/Осторожно/Пример» → цветные блоки,
таблицы → таблицы, директивы ![](...) → изображения, ![chain] → схема системы).
Отдельного текста в скрипте нет — менять инструкцию = править md и перезапускать.

Скриншоты: Инструкция пользователя/Скриншоты/*.png (рендер — render_shots.py).

Запуск: python render_shots.py, затем python build_instruction_pdf.py.
"""
import os
import re

import pymupdf

HERE = os.path.dirname(os.path.abspath(__file__))
SHOTS = os.path.join(HERE, "Инструкция пользователя", "Скриншоты")
MD_SRC = os.path.join(HERE, "Инструкция пользователя", "Инструкция_АвтоСмета.md")
OUT = r"P:\Projects\Strata_Basalt\Mebel_Calc\Инструкция пользователя\Инструкция_АвтоСмета.pdf"

BLUE = (0.267, 0.447, 0.769)        # 4472C4
LBLUE = (0.867, 0.922, 0.969)       # DDEBF7
CREAM = (1.0, 0.949, 0.8)           # FFF2CC
SALMON = (1.0, 0.78, 0.808)         # FFC7CE
DARK = (0.1, 0.1, 0.1)
GRAY = (0.5, 0.5, 0.5)
LINE = (0.75, 0.75, 0.75)
WHITE = (1, 1, 1)

F_REG = r"C:\Windows\Fonts\calibri.ttf"
F_BOLD = r"C:\Windows\Fonts\calibrib.ttf"
if not os.path.exists(F_REG):
    F_REG, F_BOLD = r"C:\Windows\Fonts\arial.ttf", r"C:\Windows\Fonts\arialbd.ttf"
FR = pymupdf.Font(fontfile=F_REG)
FB = pymupdf.Font(fontfile=F_BOLD)

doc = pymupdf.open()
W, H = 595, 842                      # A4
ML, MR, MT, MB = 45, 45, 42, 46
TW = W - ML - MR
BOTTOM = H - MB
page = None
y = 0.0
pageno = 0


def T(pt, s, size=10.5, bold=False, color=DARK):
    page.insert_text(pt, s, fontname="FB" if bold else "FR",
                     fontfile=F_BOLD if bold else F_REG, fontsize=size, color=color)


def tw(s, size, bold=False):
    return (FB if bold else FR).text_length(s, fontsize=size)


def new_page():
    global page, y, pageno
    if page is not None:
        T((ML, H - 24), "АвтоСмета Pro · инструкция пользователя", 8, color=GRAY)
        T((W - MR - 40, H - 24), f"стр. {pageno}", 8, color=GRAY)
    page = doc.new_page(width=W, height=H)
    pageno += 1
    y = MT


def need(h):
    global page
    if page is None or y + h > BOTTOM:
        new_page()


def parse_md(s):
    runs = []
    for i, part in enumerate(s.split("**")):
        if part:
            runs.append((part, i % 2 == 1))
    return runs


def wrap_runs(runs, size, width):
    words = []
    prev_ends_space = False
    for txt, bold in runs:
        starts_space = txt.startswith(" ")
        for i, p in enumerate(txt.split(" ")):
            if not p:
                continue
            words.append(((" " if words and (i or starts_space or prev_ends_space) else "") + p, bold))
        prev_ends_space = txt.endswith(" ")
    lines, cur, cur_w = [], [], 0.0
    for wtxt, bold in words:
        wl = tw(wtxt, size, bold)
        if cur and cur_w + wl > width:
            lines.append(cur)
            cur, cur_w = [(wtxt.lstrip(), bold)], tw(wtxt.lstrip(), size, bold)
        else:
            cur.append((wtxt, bold))
            cur_w += wl
    if cur:
        lines.append(cur)
    return lines


def draw_runs(line, x, ybase, size):
    for txt, bold in line:
        T((x, ybase), txt, size, bold)
        x += tw(txt, size, bold)


def para(runs, size=10.5, lead=1.35, gap_before=4, gap_after=4):
    global y
    if isinstance(runs, str):
        runs = parse_md(runs)
    lines = wrap_runs(runs, size, TW)
    need(len(lines) * size * lead + gap_before + gap_after)
    y += gap_before
    for ln in lines:
        draw_runs(ln, ML, y + size, size)
        y += size * lead
    y += gap_after


def bullets(items, size=10.5, lead=1.35):
    global y
    for it in items:
        runs = parse_md(it) if isinstance(it, str) else it
        lines = wrap_runs(runs, size, TW - 16)
        need(len(lines) * size * lead + 3)
        T((ML + 2, y + size), "•", size, color=BLUE)
        yy = y
        for ln in lines:
            draw_runs(ln, ML + 16, yy + size, size)
            yy += size * lead
        y = yy + 3


def band(text, size=12.5):
    global y
    need(34)
    page.draw_rect(pymupdf.Rect(ML, y, W - MR, y + 24), color=None, fill=BLUE)
    T((ML + 8, y + 16.5), text, size, bold=True, color=WHITE)
    y += 32


def callout(label, runs, fill=CREAM):
    global y
    if isinstance(runs, str):
        runs = parse_md(runs)
    runs = [(label, True)] + runs
    lines = wrap_runs(runs, 10, TW - 16)
    h = len(lines) * 13.5 + 12
    need(h + 8)
    page.draw_rect(pymupdf.Rect(ML, y, W - MR, y + h), color=None, fill=fill)
    yy = y + 6
    for ln in lines:
        draw_runs(ln, ML + 8, yy + 10, 10)
        yy += 13.5
    y += h + 8


def image(name, width):
    global y
    path = os.path.join(SHOTS, name)
    src = pymupdf.Pixmap(path)
    h = width * src.height / src.width
    need(h + 14)
    rect = pymupdf.Rect(ML, y, ML + width, y + h)
    page.insert_image(rect, filename=path)
    page.draw_rect(rect, color=LINE, width=0.8)
    y += h + 10


def chain():
    """Схема системы: ПРАЙС → ЗАКАЗ → АГРЕГАТОР (директива ![chain] в md)."""
    global y
    labels = ["ПРАЙС", "ЗАКАЗ", "АГРЕГАТОР"]
    aw = 16
    bw = (TW - aw * (len(labels) - 1)) / len(labels)
    x = ML
    need(26)
    for i, lab in enumerate(labels):
        page.draw_rect(pymupdf.Rect(x, y, x + bw, y + 20), color=None, fill=BLUE)
        w = tw(lab, 9, True)
        T((x + (bw - w) / 2, y + 13.5), lab, 9, bold=True, color=WHITE)
        x += bw
        if i < len(labels) - 1:
            T((x + 3, y + 14), "→", 11, color=BLUE)
            x += aw
    y += 28


def table3(rows, widths, size=9.5):
    global y
    for ri, row in enumerate(rows):
        cells = [wrap_runs(parse_md(c), size, w - 10) for c, w in zip(row, widths)]
        h = max(len(c) for c in cells) * (size * 1.3) + 8
        need(h)
        x = ML
        for cell, w in zip(cells, widths):
            rect = pymupdf.Rect(x, y, x + w, y + h)
            page.draw_rect(rect, color=LINE, width=0.8, fill=LBLUE if ri == 0 else None)
            yy = y + 4 + size
            for ln in cell:
                draw_runs(ln, x + 5, yy, size)
                yy += size * 1.3
            x += w
        y += h
    y += 8


# ================================================================== рендер md

def render_md(path):
    """Подмножество md: # (пропуск — титул нарисован), ## band, ### подзаголовок,
    - буллеты, 1. нумерованные (как буллеты с номером), > врезки, | таблицы,
    ![](путь[|ширина]) изображения, ![chain] схема. Пустые строки — разделители."""
    with open(path, encoding="utf-8") as f:
        lines = f.read().split("\n")
    i, h1_seen = 0, False
    while i < len(lines):
        s = lines[i].strip()
        if not s:
            i += 1
            continue
        if s.startswith("# ") and not h1_seen:
            h1_seen = True
            i += 1
            continue
        if s.startswith("## "):
            band(s[3:].strip())
        elif s.startswith("### "):
            para([(s[4:].strip(), True)], size=11.5, gap_before=10)
        elif s == "![chain]":
            chain()
        elif s.startswith("![]("):
            m = re.match(r"!\[\]\(([^)|]+?)(?:\|(\d+))?\)$", s)
            if not m:
                raise SystemExit(f"md: не разобрана директива изображения: {s}")
            image(os.path.basename(m.group(1)), int(m.group(2)) if m.group(2) else 470)
        elif s.startswith("> "):
            body = s[2:].strip()
            m = re.match(r"\*\*([^*]+?):\*\*\s*(.*)", body)
            if m:
                label, text = m.group(1) + ": ", m.group(2)
            else:
                label, text = "Примечание: ", body
            fill = SALMON if label.startswith("Осторожно") else (LBLUE if label.startswith("Пример") else CREAM)
            callout(label, text, fill=fill)
        elif s.startswith("|"):
            rows = []
            while i < len(lines) and lines[i].strip().startswith("|"):
                row = [c.strip() for c in lines[i].strip().strip("|").split("|")]
                if not all(re.fullmatch(r":?-{3,}:?", c) for c in row):
                    rows.append(row)
                i += 1
            ncols = max(len(r) for r in rows)
            table3(rows, [TW / ncols] * ncols)
            continue
        elif s.startswith("- "):
            items = []
            while i < len(lines) and lines[i].strip().startswith("- "):
                items.append(lines[i].strip()[2:].strip())
                i += 1
            bullets(items)
            continue
        elif re.match(r"^\d+\.\s", s):
            items = []
            while i < len(lines) and re.match(r"^\d+\.\s", lines[i].strip()):
                num, text = lines[i].strip().split(".", 1)
                items.append(f"**{num}.**{text}")
                i += 1
            bullets(items)
            continue
        else:
            para(s)
        i += 1


# ================================================================== вёрстка
new_page()
page.draw_rect(pymupdf.Rect(ML, MT, W - MR, MT + 78), color=None, fill=BLUE)
T((ML + 16, MT + 34), "АВТОСМЕТА PRO", 21, bold=True, color=WHITE)
T((ML + 16, MT + 54), "Инструкция для пользователя: от закупки до клиентского предложения", 11, color=WHITE)
T((ML + 16, MT + 70), "Excel 2016 и новее  ·  без макросов  ·  при открытии пересчитывается сама", 8.5, color=LBLUE)
y = MT + 78 + 16

render_md(MD_SRC)

T((ML, H - 24), "АвтоСмета Pro · инструкция пользователя", 8, color=GRAY)
T((W - MR - 40, H - 24), f"стр. {pageno}", 8, color=GRAY)

doc.subset_fonts()
# Автор документа — в свойствах PDF (атрибут файла)
doc.set_metadata({"author": "mineshanya"})
doc.save(OUT, garbage=3, deflate=True)
print("PDF сохранён:", OUT, "| страниц:", pageno, "| размер:", os.path.getsize(OUT))
