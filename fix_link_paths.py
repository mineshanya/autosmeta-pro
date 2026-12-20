# -*- coding: utf-8 -*-
"""Нормализация путей внешних ссылок в xlsx.

Excel при создании имён вида =[ПРАЙС.xlsx]Лист!... записывает в rels внешней
ссылки ЦЕЛЕВОЙ путь ОТНОСИТЕЛЬНО ('ПРАЙС.xlsx'). В новой сессии из другого
каталога Excel такой путь не находит, внешние диапазоны становятся пустыми —
снапшоты/параметры обнуляются (обнаружено 20.12.2026 через control_check).
Лечится заменой Target той relationship, на которую ссылается externalBook,
на абсолютный file:/// путь; дубликаты удаляются.

Запуск: python fix_link_paths.py файл1.xlsx файл2.xlsx ...
"""
import os
import re
import sys
import zipfile


def _abs_uri(p):
    return "file:///" + os.path.abspath(p).replace(" ", "%20")


def normalize(path):
    folder = os.path.dirname(os.path.abspath(path))
    zin = zipfile.ZipFile(path)
    names = zin.namelist()
    data = {n: zin.read(n) for n in names}
    infos = {n: zin.getinfo(n) for n in names}
    zin.close()
    changed = False
    for n in [x for x in names if re.match(r"xl/externalLinks/externalLink\d+\.xml$", x)]:
        xml = data[n].decode("utf-8")
        m = re.search(r"<externalBook[^>]*r:id=\"([^\"]+)\"", xml)
        if not m:
            continue
        rid = m.group(1)
        rels_name = n.replace("externalLinks/", "externalLinks/_rels/") + ".rels"
        if rels_name not in data:
            continue
        rels = data[rels_name].decode("utf-8")
        entries = re.findall(r"<Relationship[^>]*/>", rels)
        target_of = {}
        for e in entries:
            rm = re.search(r'Id="([^"]+)"', e)
            tm = re.search(r'Target="([^"]+)"', e)
            if rm and tm:
                target_of[rm.group(1)] = (e, tm.group(1))
        if rid not in target_of:
            continue
        cur = target_of[rid][1]
        if "://" in cur:
            continue                      # уже абсолютный
        abs_uri = _abs_uri(os.path.join(folder, cur))
        new_entry = re.sub(r'Target="[^"]*"', lambda m: f'Target="{abs_uri}"', target_of[rid][0])
        rels_new = rels.replace(target_of[rid][0], new_entry)
        # удаляем дубликаты с тем же абсолютным таргетом
        for i, (e, t) in list(target_of.items()):
            if i != rid and t.replace(" ", "%20") == abs_uri.replace(" ", "%20"):
                rels_new = rels_new.replace(e, "")
        data[rels_name] = rels_new.encode("utf-8")
        changed = True
        print(f"  {os.path.basename(path)}: {rid} -> {abs_uri}")
    if changed:
        tmp = path + ".fixpaths"
        zout = zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED)
        for n in names:
            zout.writestr(n, data[n])   # по имени: переиспользованный ZipInfo ломает файл для Excel
        zout.close()
        os.replace(tmp, path)
    return changed


if __name__ == "__main__":
    for p in sys.argv[1:]:
        normalize(p)
    print("ГОТОВО")