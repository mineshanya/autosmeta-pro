# -*- coding: utf-8 -*-
"""Закрепление верхних строк через прямую правку XML (детерминированно).

COM FreezePanes в headless-среде ненадёжен: при Visible=False True закрепляет по
сохранённому состоянию вида листа (в тестах 20.12.2026 — закрепляло в J33 вместо
A6), поэтому раскладка pane прописывается напрямую в sheetN.xml — ровно та же
запись, что Excel создаёт при закреплении в A6:
    <pane ySplit="5" topLeftCell="A6" activePane="bottomLeft" state="frozen"/>
Идемпотентно: повторный запуск не меняет уже верный pane.
Файл должен быть закрыт в Excel.

Также: set_print_titles — «Строки повторять сверху» (заголовки печати) для
закреплённых листов через запись Print_Titles в workbook.xml; тоже идемпотентно
(решение владельца 21.12.2026: закреплённые строки повторяются на каждой странице печати).
"""
import os
import re
import zipfile

PANE = '<pane ySplit="5" topLeftCell="A6" activePane="bottomLeft" state="frozen"/>'
SHEETS_5 = ("МАТЕРИАЛЫ", "ФУРНИТУРА", "УСЛУГИ")
# Заголовки печати по умолчанию: закреплённые строки повторяются на каждой странице
PRINT_TITLES_5 = {"МАТЕРИАЛЫ": 5, "ФУРНИТУРА": 5, "УСЛУГИ": 5, "КОНВЕРТАТОР": 4, "СПРАВОЧНИКИ": 4}


def _sheet_targets(z):
    wbxml = z.read("xl/workbook.xml").decode("utf-8")
    rels = z.read("xl/_rels/workbook.xml.rels").decode("utf-8")
    rid = {m.group(1): m.group(2)
           for m in re.finditer(r'Id="([^"]+)"[^>]*Target="([^"]+)"', rels)}
    out = {}
    for m in re.finditer(r'<sheet name="([^"]+)"[^>]*r:id="([^"]+)"', wbxml):
        t = rid[m.group(2)].lstrip("/")
        if not t.startswith("xl/"):
            t = "xl/" + t
        out[m.group(1)] = t
    return out


def set_freeze(path, sheet_names=SHEETS_5, ysplit=5, cell="A6"):
    """Вернуть список листов, которым pane прописан/заменён сейчас."""
    with zipfile.ZipFile(path) as z:
        targets = {n: t for n, t in _sheet_targets(z).items() if n in sheet_names}
        missing = set(sheet_names) - set(targets)
        if missing:
            raise SystemExit(f"{path}: нет листов {missing}")
        data = {n: z.read(n) for n in z.namelist()}
    pane = f'<pane ySplit="{ysplit}" topLeftCell="{cell}" activePane="bottomLeft" state="frozen"/>'
    # ВНИМАНИЕ: вставка в «<sheetView …>» (одиночный!), а НЕ в контейнер «<sheetViews>»:
    # pane — ПЕРВЫЙ РЕБЁНОК <sheetView>; иначе файл не открывается в Excel
    # (инцидент 20.12.2026: <sheetView[^>]*> захватывал и <sheetViews>).
    sv_open = re.compile(r"(<sheetView(?:\s[^>]*)?>)")
    done = []
    for name, target in targets.items():
        xml = data[target].decode("utf-8")
        xml = re.sub(r"<pane[^>]*/>", "", xml)                    # убрать все pane
        xml = sv_open.sub(lambda m: m.group(1) + pane, xml, count=1)  # pane первым ребёнком
        data[target] = xml.encode("utf-8")
        done.append(name)
    tmp = path + ".tmp"
    with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as z:
        for n, d in data.items():
            z.writestr(n, d)
    os.replace(tmp, path)
    return done


def verify(path, sheet_names=SHEETS_5, ysplit=5):
    with zipfile.ZipFile(path) as z:
        targets = _sheet_targets(z)
        res = {}
        for name in sheet_names:
            xml = z.read(targets[name]).decode("utf-8")
            m = re.search(r'<pane([^>]*)/?>', xml)
            res[name] = bool(m and f'ySplit="{ysplit}"' in m.group(1))
    return res


def _q(name):
    """Имя листа для ссылки: в кавычках, если содержит пробелы/спецсимволы."""
    return name if re.fullmatch(r"[A-Za-zА-Яа-яЁё_][A-Za-zА-Яа-яЁё0-9_.]*", name) else "'" + name + "'"


def set_print_titles(path, sheet_ysplit):
    """Заголовки печати — «Строки повторять сверху» ($1:$N) для листов {имя: число_строк}.

    Идемпотентно: существующие Print_Titles целевых листов заменяются, чужие — не трогаются;
    листов, которых нет в файле, пропускает (возвращает список настроенных листов).
    Файл должен быть закрыт в Excel.
    """
    with zipfile.ZipFile(path) as z:
        wbxml = z.read("xl/workbook.xml").decode("utf-8")
        data = {n: z.read(n) for n in z.namelist()}
    order = re.findall(r'<sheet\b[^>]*\bname="([^"]+)"', wbxml)
    targets = {n: y for n, y in sheet_ysplit.items() if n in order}
    if not targets:
        return []

    def _drop(m):
        tag = m.group(0)
        if "_xlnm.Print_Titles" not in tag:
            return tag
        lm = re.search(r'localSheetId="(\d+)"', tag)
        if lm and int(lm.group(1)) < len(order) and order[int(lm.group(1))] in targets:
            return ""
        return tag

    wbxml = re.sub(r"<definedName\b[^>]*>.*?</definedName>", _drop, wbxml, flags=re.S)
    add = ""
    for i, n in enumerate(order):
        if n in targets:
            add += (f'<definedName name="_xlnm.Print_Titles" localSheetId="{i}">'
                    f"{_q(n)}!$1:${targets[n]}</definedName>")
    if "</definedNames>" in wbxml:
        wbxml = wbxml.replace("</definedNames>", add + "</definedNames>", 1)
    else:
        wbxml = wbxml.replace("</sheets>", "</sheets><definedNames>" + add + "</definedNames>", 1)
    data["xl/workbook.xml"] = wbxml.encode("utf-8")
    tmp = path + ".tmp"
    with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as z:
        for n, d in data.items():
            z.writestr(n, d)
    os.replace(tmp, path)
    return [n for n in order if n in targets]


if __name__ == "__main__":
    import sys
    for p in sys.argv[1:]:
        print(p, "->", set_freeze(p))
