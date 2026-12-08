# -*- coding: utf-8 -*-
"""Сборка PDF-инструкции «АвтоСмета Pro» — прямая вёрстка через PyMuPDF.
Скриншоты: Инструкция пользователя/Скриншоты/*.png (рендер Excel при зуме 200%)."""
import os
import pymupdf

HERE = os.path.dirname(os.path.abspath(__file__))
SHOTS = os.path.join(HERE, "Инструкция пользователя", "Скриншоты")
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
            # пробел на стыке фрагментов: внутри строки — по i>0, между строками —
            # если в исходнике он есть (предыдущий фрагмент кончается пробелом
            # или этот начинается)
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
    global y
    labels = ["НАСТРОЙКИ", "КОНВЕРТАТОР", "ПРАЙС", "СМЕТА", "КП"]
    bw, aw = 88, 14
    x = ML + (TW - (bw * 5 + aw * 4)) / 2
    need(26)
    for i, lab in enumerate(labels):
        page.draw_rect(pymupdf.Rect(x, y, x + bw, y + 20), color=None, fill=BLUE)
        w = tw(lab, 8.5, True)
        T((x + (bw - w) / 2, y + 13.5), lab, 8.5, bold=True, color=WHITE)
        x += bw
        if i < 4:
            T((x + 2, y + 14), "→", 11, color=BLUE)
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


# ================================================================== вёрстка
new_page()
page.draw_rect(pymupdf.Rect(ML, MT, W - MR, MT + 78), color=None, fill=BLUE)
T((ML + 16, MT + 34), "АВТОСМЕТА PRO", 21, bold=True, color=WHITE)
T((ML + 16, MT + 54), "Инструкция для пользователя: от закупки до клиентского предложения", 11, color=WHITE)
T((ML + 16, MT + 70), "Excel 2016 и новее  ·  без макросов  ·  при открытии пересчитывается сама", 8.5, color=LBLUE)
y = MT + 78 + 16
para("Эта таблица считает сметы мебели и коммерческие предложения сама. Вручную вводится совсем "
     "немного: заказ — в смете, закупка — в прайсе и конвертаторе. Всё остальное (цены, наценки, "
     "итоги, клиентский документ) программа собирает по цепочке:", gap_after=8)
chain()
table3([
    ["**Лист**", "**Зачем он**", "**Кто заполняет**"],
    ["**НАСТРОЙКИ**", "Реквизиты компании, наценка, округление цен, значения по умолчанию", "Один раз, при запуске"],
    ["**КОНВЕРТАТОР**", "Сколько стоит закупка: за лист, за упаковку, за хлыст → в м², шт, пог. м", "Когда меняются закупочные цены"],
    ["**ПРАЙС**", "Сколько продаём: наценки и цены клиента по всему каталогу", "Когда меняется ассортимент"],
    ["**СМЕТА**", "Сам заказ: позиции, количества, скидка, услуги", "На каждый заказ"],
    ["**КП**", "Клиентский документ: то же, что смета, но красивее и для печати", "Никто — печатается как есть"],
], [95, 265, 145])

new_page()
band("Шаг 1. НАСТРОЙКИ — из чего весь файл собран")
image("01_Настройки.png", 330)
bullets([
    "**B13–B17** — наименование компании, телефон, e-mail, ИНН, адрес. Они печатаются в шапке и подвале клиентского КП.",
    "**B2** — базовая наценка в %: прибавляется к наценке каждой позиции каталога.",
    "**B3** — шаг округления цен (50 ₽): цена клиента всегда округляется вверх до этого числа.",
    "**B6–B11** — значения по умолчанию: скидка %, монтаж %, доставка, подъём, замер, срок действия КП. На отдельный заказ их можно поменять прямо в смете.",
])
callout("Совет: ", "остальные цифры во всём файле берутся отсюда. Поменяли настройку — все листы пересчитались сами, ничего трогать не нужно.")

new_page()
band("Шаг 2. КОНВЕРТАТОР — говорим программе, сколько мы платим за закупку")
para("Плиты мы покупаем листами, петли — упаковками, профиль — хлыстами. А продаём — в квадратных "
     "метрах, штуках и погах. Конвертатор — место, где программа узнаёт курсы обмена:")
bullets([
    "**Плита:** размеры листа (мм) и цена за лист → программа сама считает цену за м².",
    "**Упаковка** (петли): количество в упаковке и цена упаковки → цена за штуку.",
    "**Хлыст** (профиль, лента, кромка, ручки GOLA): длина хлыста и цена → цена за пог. м.",
    "**Наименование (столбец D) выбирайте из выпадающего списка** — оно должно быть таким же, как в прайсе. По нему программа сопоставляет позиции; имя руками не печатают.",
])
image("02_Конвертатор.png", 505)
callout("Пример: ", "лист 2800×2070 мм за 3 500 ₽ — программа сама поймёт, что это 5,796 м², и посчитает цену за квадрат. Вы ничего не пересчитываете.")

new_page()
band("Шаг 3. ПРАЙС — каталог: сколько мы продаём")
para("**Блок МАТЕРИАЛЫ.** Для каждой плиты выбираете: вид (ЛДСП / МДФ / МДФ Плёнка ПВХ / МДФ Пластик / Стекло / Зеркало / З/С / ДВП), "
     "бренд (Egger, Kronospan, Эмаль, Adilet, TSS, AGT, Evogloss, Egger PerfectSense, ХДФ и др.), вариант "
     "(«—» или «склейка»), толщину и наценку позиции в % (столбец J). Наименование, единица, закупка и "
     "цена клиента собираются сами: имя = вид + толщина + бренд (при «склейке» — хвост « (склейка)»), "
     "закупка — из конвертатора, цена = закупка с наценкой, округлённая вверх.")
image("03_Прайс_Материалы.png", 470)
image("04_Прайс_Фурнитура_и_Услуги.png", 470)
para("**Блоки ФУРНИТУРА и УСЛУГИ.** Вводите: наименование, тип, артикул, закупку (столбец F), наценку "
     "в % (I), фиксированную наценку в ₽ при необходимости (K). Столбец **L — флаг Да/Нет**: у услуг "
     "«Нет» значит «услуга не входит в цену»; у фурнитуры — «продаём по закупке без наценки».")
bullets([
    "**Красная подсветка** — дубликат наименования или артикула: так быть не должно.",
    "**Розовая подсветка** — строка ещё без закупки или цены: допишите данные или строку в конвертаторе.",
])
callout("Осторожно: ", "цену плиты в прайсе руками не вбивают — она приходит из конвертатора. Поменяли закупку там — все цены обновились сами.", fill=SALMON)

new_page()
band("Шаг 4. СМЕТА — сам заказ")
image("05_Смета_Позиции.png", 430)
bullets([
    "**Строки 2–3:** клиент, объект, дата и номер заказа — они уезжают в шапку клиентского КП.",
    "**В строках позиций вводятся только четыре вещи:** применение (Корпус / Фасады / Вставка; в блоке ФУРНИТУРА — типы ПРАЙСА), наименование (выпадающий список; у ФУРНИТУРЫ — позиции выбранного типа), артикул (выпадающий список по бренду плиты) и количество. Единица, цена, сумма и маржа — сами. Блоки: МАТЕРИАЛЫ — 15 строк, ФУРНИТУРА — 20, УСЛУГИ — 10.",
])
image("06_Смета_Итоги.png", 430)
bullets([
    "**ПРОМЕЖУТОЧНЫЕ ИТОГИ:** мебель и фурнитура, услуги, скидка % (вводится в строке скидки), скидка в ₽, сумма со скидкой.",
    "**ОБЯЗАТЕЛЬНЫЕ УСЛУГИ:** замер, доставка, подъём, монтаж % и монтаж ₽. Флаг Да/Нет в столбце E: «Нет» убирает услугу из итога.",
    "**ИТОГО К ОПЛАТЕ** в конце — уже с округлением до шага.",
])
callout("Осторожно: ", "скрытые столбцы J (закупка) и L (ключ списков артикулов) — внутренние; маржа (K) видна. Скрытые столбцы не разворачивайте и не правьте.", fill=SALMON)

new_page()
band("Шаг 5. КП — что получает клиент")
image("07_Коммерческое_предложение.png", 400)
bullets([
    "Лист собирается сам: в клиентский документ попадают только позиции, у которых есть сумма из сметы.",
    "Ниже — промежуточные итоги, скидка, обязательные услуги и ИТОГО К ОПЛАТЕ.",
    "Реквизиты компании внизу — из НАСТРОЕК.",
    "Печать уже настроена: A4, книжная, всё влезает по ширине. **Файл → Печать (Ctrl+P)** — и документ готов к отправке клиенту.",
])
callout("Совет: ", "КП руками не правят. Хотите изменить позицию или скидку — меняйте смету, КП подтянется автоматически.")

band("Если чего-то не хватает")
bullets([
    "**Новая позиция в каталоге:** каталог живёт в CSV-файлах папки База каталога (ПРАЙС_МАТЕРИАЛЫ / ПРАЙС_ФУРНИТУРА / ПРАЙС_УСЛУГИ / КОНВЕРТАТОР / СМЕТА_ДЕМО). Допишите строку в нужный CSV (для плиты — ещё и в КОНВЕРТАТОР с тем же наименованием), затем пересоберите книгу: python build_autosmeta_pro.py.",
    "**Новый артикул:** добавьте его в список артикулов (папка «База артикулов материалов», txt-файлы по брендам; в самом файле — лист СПРАВОЧНИКИ, зона артикулов, столбцы U–AF — по столбцу на бренд, порядок столбцов зеркалит список брендов, с запасом +10 строк).",
    "**Цены закупки выросли:** поправьте цены в конвертаторе — прайс, смета и КП пересчитаются сами.",
])
rules = [
    "**1.** Наименования — только из выпадающих списков. Наименование, набранное руками, рвёт связи между листами.",
    "**2.** Не вбивайте значения в серые и голубые ячейки с формулами — их программа считает сама.",
    "**3.** Не округляйте цены вручную — округление делает прайс автоматически (до шага из НАСТРОЕК).",
    "**4.** Новая позиция — сначала каталог-CSV (База каталога + пересборка книги), потом смета. КП не трогаем никогда.",
    "**5.** Что-то посчиталось не так? Проверьте, что наименование совпадает на всех трёх листах: конвертатор ↔ прайс ↔ смета.",
]
# «Пять золотых правил» не рвать по страницам: если блок целиком не влезает —
# переносим заголовок и все пункты на новую страницу
_rules_h = 32.0
for _it in rules:
    _lines = wrap_runs(parse_md(_it), 10.5, TW - 16)
    _rules_h += len(_lines) * 10.5 * 1.35 + 3
if y + _rules_h > BOTTOM:
    new_page()
band("Пять золотых правил")
bullets(rules)

T((ML, H - 24), "АвтоСмета Pro · инструкция пользователя", 8, color=GRAY)
T((W - MR - 40, H - 24), f"стр. {pageno}", 8, color=GRAY)

doc.subset_fonts()
# Автор документа — в свойствах PDF (атрибут файла)
doc.set_metadata({"author": "mineshanya"})
doc.save(OUT, garbage=3, deflate=True)
print("PDF сохранён:", OUT, "| страниц:", pageno, "| размер:", os.path.getsize(OUT))