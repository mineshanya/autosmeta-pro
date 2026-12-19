# -*- coding: utf-8 -*-
"""Реинъекция Power Query-частей в «КП Общее» после сохранения openpyxl.

openpyxl при сохранении теряет customXml (данные запроса), queryTables,
connections и rels таблицы — Excel такой файл не открывает. Восстанавливаем
эти части из _kp_backup_v2.xlsx и чиним [Content_Types].xml + workbook.xml.rels.
"""
import os, re, shutil, zipfile

REPO = r"P:\Projects\Strata_Basalt\Mebel_Calc"
CUR = os.path.join(REPO, "Собранная смета", "КП Общее.xlsx")
BAK = os.path.join(REPO, "_kp_backup_v2.xlsx")
TMP = os.path.join(REPO, "_kp_tmp.xlsx")

Injected = [
    "customXml/item1.xml",
    "customXml/itemProps1.xml",
    "customXml/_rels/item1.xml.rels",
    "xl/queryTables/queryTable1.xml",
    "xl/connections.xml",
    "xl/tables/table1.xml",
    "xl/tables/_rels/table1.xml.rels",
    "xl/worksheets/_rels/sheet4.xml.rels",
]

cur = zipfile.ZipFile(CUR)
bak = zipfile.ZipFile(BAK)
cur_parts = {n: cur.read(n) for n in cur.namelist()}
bak_parts = {n: bak.read(n) for n in bak.namelist()}
cur.close(); bak.close()

# 1. копируем недостающие/заменяемые PQ-части из бэкапа
for p in Injected:
    if p in bak_parts:
        cur_parts[p] = bak_parts[p]
        print(f"восстановлена часть: {p}")
    else:
        print(f"ВНИМАНИЕ: в бэкапе нет {p}")

# 2. [Content_Types].xml: добавляем Override для каждой восстановленной части
ct = cur_parts["[Content_Types].xml"].decode("utf-8")
bak_ct = zipfile.ZipFile(BAK).read("[Content_Types].xml").decode("utf-8")
bak_over = dict(re.findall(r'<Override PartName="([^"]+)" ContentType="([^"]+)"/>', bak_ct))
for p in Injected:
    partname = "/" + p
    if partname in bak_over and f'PartName="{partname}"' not in ct:
        ct = ct.replace("</Types>",
                        f'<Override PartName="{partname}" ContentType="{bak_over[partname]}"/></Types>')
        print(f"Content_Types: добавлен Override {partname}")
cur_parts["[Content_Types].xml"] = ct.encode("utf-8")

# 3. xl/_rels/workbook.xml.rels: связи connections + customXml
wr = cur_parts["xl/_rels/workbook.xml.rels"].decode("utf-8")
ids = [int(x) for x in re.findall(r'Id="rId(\d+)"', wr)]
next_id = max(ids) + 1 if ids else 1
adds = []
if 'relationships/connections' not in wr:
    adds.append(f'<Relationship Id="rId{next_id}" '
                f'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/connections" '
                f'Target="connections.xml"/>')
    next_id += 1
if 'relationships/customXml' not in wr:
    adds.append(f'<Relationship Id="rId{next_id}" '
                f'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXml" '
                f'Target="../customXml/item1.xml"/>')
    next_id += 1
if adds:
    wr = wr.replace("</Relationships>", "".join(adds) + "</Relationships>")
    print(f"workbook.xml.rels: добавлено связей: {len(adds)}")
cur_parts["xl/_rels/workbook.xml.rels"] = wr.encode("utf-8")

# 4. sheet4.xml.rels: таблица должна указывать на rId1 (как в tableParts)
s4rels = cur_parts.get("xl/worksheets/_rels/sheet4.xml.rels", b"").decode("utf-8")
print("sheet4.xml.rels:", s4rels[:300])
s4 = cur_parts["xl/worksheets/sheet4.xml"].decode("utf-8")
m = re.search(r'<tableParts count="\d+"><tablePart r:id="(rId\d+)"/>', s4)
print("sheet4.xml tablePart r:id:", m.group(1) if m else "НЕТ")

# 5. запись нового файла
with zipfile.ZipFile(TMP, "w", zipfile.ZIP_DEFLATED) as z:
    for name, data in cur_parts.items():
        z.writestr(name, data)
shutil.move(TMP, CUR)
print("Готово. Части:", len(cur_parts))