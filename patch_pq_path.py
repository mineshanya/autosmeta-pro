# -*- coding: utf-8 -*-
"""Точечная правка M-кода запроса в «КП Общее.xlsx» (DataMashup, Section1.m).

Проблема 1 (смысл): CELL("filename",A1) возвращает «путь\[файл.xlsx]лист», а
прежний reverse-трюк (Text.BeforeDelimiter(Text.Reverse(Путь), "\\")) отдаёт
последний сегмент («[КП Общее.xlsx]Данные»), а не папку — Folder.Files не работает.
Исправление: Папка = Text.Start(Путь, Text.PositionOf(Путь, "[") - 1).

Проблема 2 (формат): DataMashup — это НЕ просто zip. Контейнер:
  [8 байт префикса: 00000000 + uint32 длина zip-секции]
  [zip: локальные записи + центральный каталог + EOCD]
  [дополнительные блоки: XML-метаданные (PermissionList и т.п.), второй EOCD, property set]
При замене размера записи обязательно обновлять:
  1) локальный заголовок записи (crc/csize/usize);
  2) запись в центральном каталоге (crc/csize/usize);
  3) cdOffset в EOCD (сдвиг на delta);
  4) длину zip-секции в префиксе (+delta).
Иначе Excel считает запросы повреждёнными («запросы в этой книге повреждены…»).

Источник правки — валидный бэкап _kp_pre_pathfix.xlsx (до первой, дефектной правки).
"""
import base64
import re
import shutil
import struct
import zipfile
import zlib

CUR = r"P:\Projects\Strata_Basalt\Mebel_Calc\Собранная смета\КП Общее.xlsx"
BAK = r"P:\Projects\Strata_Basalt\Mebel_Calc\_kp_pre_pathfix.xlsx"

OLD = '    Папка = Text.Reverse(Text.BeforeDelimiter(Text.Reverse(Путь), "\\")),'
NEW = ('    //CELL("filename",A1) возвращает «путь\\[файл.xlsx]лист»:\n'
       '    // папка поиска — всё до первого «[» (распаковка релиза в любое место)\n'
       '    Папка = Text.Start(Путь, Text.PositionOf(Путь, "[") - 1),')

# --- старт из валидного бэкапа (перезаписываем дефектную версию)
shutil.copy2(BAK, CUR)
print("восстановлено из бэкапа:", BAK)

zb = zipfile.ZipFile(BAK)
txt = zb.read("customXml/item1.xml").decode("utf-16")
parts = {n: zb.read(n) for n in zb.namelist()}
zb.close()

m = re.search(r"(DataMashup[^>]*>)([A-Za-z0-9+/=\s]+)(</DataMashup>)", txt)
blob = bytearray(base64.b64decode(re.sub(r"\s+", "", m.group(2))))

# --- локальные записи
entries = []
i = bytes(blob).find(b"PK\x03\x04")
while i >= 0:
    ver, flags, method, mt, mdate, crc, csize, usize, nlen, xlen = \
        struct.unpack("<HHHHHIIIHH", blob[i + 4:i + 30])
    name = bytes(blob[i + 30:i + 30 + nlen]).decode("utf-8")
    dstart = i + 30 + nlen + xlen
    entries.append({"name": name, "hdr": i, "dstart": dstart,
                    "dend": dstart + csize, "crc": crc, "csize": csize})
    i = bytes(blob).find(b"PK\x03\x04", dstart + csize)
print("записи:", [(e["name"], e["csize"]) for e in entries])

sec = next(e for e in entries if e["name"] == "Formulas/Section1.m")
code = zlib.decompressobj(-15).decompress(
    bytes(blob[sec["dstart"]:sec["dend"]])).decode("utf-8")
assert OLD in code, "строка Папка не найдена"
new_code = code.replace(OLD, NEW)
new_bytes = new_code.encode("utf-8")
raw = zlib.compressobj(9, zlib.DEFLATED, -15)
new_data = raw.compress(new_bytes) + raw.flush()
new_crc = zlib.crc32(new_bytes) & 0xFFFFFFFF
delta = len(new_data) - sec["csize"]
print("delta:", delta, "| новых байт кода:", len(new_bytes))

# --- EOCD и префикс (до правки)
last_end = max(e["dend"] for e in entries)
eocd = bytes(blob).find(b"PK\x05\x06", last_end)
assert eocd >= 0
disk, diskcd, n1, n2, cdsize, cdoff, clen = struct.unpack(
    "<HHHHIIH", blob[eocd + 4:eocd + 22])
assert n2 == len(entries), (n2, len(entries))
old_zip_len = struct.unpack("<I", blob[4:8])[0]
assert old_zip_len == eocd + 22 - 8, (old_zip_len, eocd + 22 - 8)
print("EOCD@", eocd, "| cdOffset:", cdoff, "| cdSize:", cdsize,
      "| zip-длина в префиксе:", old_zip_len, "— сходится")

# --- вставка новых данных
new_blob = bytearray(bytes(blob[:sec["dstart"]]) + new_data + bytes(blob[sec["dend"]:]))

# 1) локальный заголовок
struct.pack_into("<III", new_blob, sec["hdr"] + 14, new_crc, len(new_data), len(new_bytes))

# 2) запись в центральном каталоге (в новых координатах: cdOffset + delta)
cd_pos = 8 + cdoff + delta
k = cd_pos
fixed = False
while k < cd_pos + cdsize:
    assert bytes(new_blob[k:k + 4]) == b"PK\x01\x02", k
    nlen, elen, clen2 = struct.unpack("<HHH", new_blob[k + 28:k + 34])
    name = bytes(new_blob[k + 46:k + 46 + nlen]).decode("utf-8")
    if name == "Formulas/Section1.m":
        struct.pack_into("<III", new_blob, k + 16, new_crc, len(new_data), len(new_bytes))
        fixed = True
    k += 46 + nlen + elen + clen2
assert fixed, "запись Section1.m не найдена в каталоге"

# 3) cdOffset в EOCD
new_eocd = eocd + delta
struct.pack_into("<I", new_blob, new_eocd + 16, cdoff + delta)

# 4) длина zip-секции в префиксе
struct.pack_into("<I", new_blob, 4, old_zip_len + delta)
print("обновлено: локальный заголовок, каталог, cdOffset ->", cdoff + delta,
      ", zip-длина ->", old_zip_len + delta)

# --- кладём base64 обратно и пересобираем xlsx
new_txt = txt[:m.start(2)] + base64.b64encode(bytes(new_blob)).decode("ascii") + txt[m.end(2):]
parts["customXml/item1.xml"] = new_txt.encode("utf-16")
with zipfile.ZipFile(CUR, "w", zipfile.ZIP_DEFLATED) as zo:
    for n, d in parts.items():
        zo.writestr(n, d)

# --- контроль: читаем обратно и сверяем всю структуру
z2 = zipfile.ZipFile(CUR)
t2 = z2.read("customXml/item1.xml").decode("utf-16")
b2 = bytearray(base64.b64decode(re.sub(r"\s+", "", re.search(
    r"DataMashup[^>]*>([A-Za-z0-9+/=\s]+)</DataMashup>", t2).group(1))))
z2.close()
zl = struct.unpack("<I", b2[4:8])[0]
e2 = bytes(b2).find(b"PK\x05\x06", 100)
d2, dc2, n22, nt2, cs2, co2, cl2 = struct.unpack("<HHHHIIH", b2[e2 + 4:e2 + 22])
print("контроль: zip-длина", zl, "= EOCD+22-8:", e2 + 22 - 8, "| записей:", nt2,
      "| cdOffset:", co2, "-> сигнатура:", bytes(b2[8 + co2:8 + co2 + 4]))
i = bytes(b2).find(b"PK\x03\x04")
while i >= 0:
    ver, flags, method, mt, mdate, crc, csize, usize, nlen, xlen = \
        struct.unpack("<HHHHHIIIHH", b2[i + 4:i + 30])
    name = bytes(b2[i + 30:i + 30 + nlen]).decode("utf-8")
    if name == "Formulas/Section1.m":
        d = bytes(b2[i + 30 + nlen + xlen:i + 30 + nlen + xlen + csize])
        chk = zlib.crc32(zlib.decompressobj(-15).decompress(d)) & 0xFFFFFFFF
        print("контроль Section1.m: crc", hex(crc), "== crc данных", hex(chk), "->", chk == crc)
        print(zlib.decompressobj(-15).decompress(d).decode("utf-8")[:500])
        break
    i = bytes(b2).find(b"PK\x03\x04", i + 30 + nlen + xlen + csize)
print("ГОТОВО")