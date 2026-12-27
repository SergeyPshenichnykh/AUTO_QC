# -*- coding: utf-8 -*-
"""Оформлення дейліка: карти, фото, рисунок погоди, графік ф.с. за місяць і сторінки A4.

Перша сторінка: роботи, друга: темп, витрати часу, погода й тривоги. Усе нижче таблиці тривог
щоразу складається наново: карти у сталому порядку, на всю ширину заголовків і без розтягування,
по дві на сторінку, а в кінці фото. Малюнки прив'язано до двох кутів: ширина стовпців у вікні
Excel залежить від екрана, і малюнок сталого розміру виходив би за правий край на зайву сторінку.
Підписи й формули таблиць беруться із шаблону; сам шаблон лишається яким був.
"""
import calendar
import html
import io
import math
import re
from pathlib import PurePosixPath
from xml.sax.saxutils import escape

import mesa
import xlsx

SURVEY = "Прогрес топогеодезичної зйомки"
# (назва файлу карти, заголовок розділу); таблиці займають дві сторінки, карти по дві з третьої
MAPS = (("Topo_Progress_RP", SURVEY + ", ПП / Surveying Progress Map, Receivers"),
        ("Topo_Progress_SP", SURVEY + ", ПЗ / Surveying Progress Map, Sources"),
        ("Layout_Progress", "Прогрес встановлення обладнання / Lay-out Progress Map"),
        ("Node_Status", "Карта стану нод / Node Status Map"),
        ("Lost_Equipment", "Карта втраченого та пошкодженого обладнання / Lost and Damaged Equipment Map"),
        ("Land_Access", "Карта сільгоспугідь / Agricultural access map"),
        ("Drilling_Progress", "Прогрес буріння / Drilling Progress Map"),
        ("Recording_Progress", "Прогрес відпрацювання / Recording Progress Map"))
# вкладка місячного: (початок заголовка розділу, карта під ним)
MONTH = "Місячний"
MONTH_MAPS = ((SURVEY, "Topo_Progress_RP"), ("Прогрес встановлення обладнання", "Layout_Progress"),
              ("Прогрес відпрацювання", "Recording_Progress"))
MONTH_COLUMNS, MONTH_ROWS = 10, 29              # ширина й висота розділу з картою
LOST = "Lost_Equipment"         # ця карта лише коли за день є перелік втрат
PHOTOS = "Фотозвіт / Daily Photo report"
PICTURES = (".jpg", ".jpeg", ".png")            # формати фото
PHOTO_LIMIT = 4                                 # більше фото на сторінку не ставимо
PACE, RAIN, ALERTS = "Темп відпрацювання", "Періоди дощу", "Повітряні тривоги"     # PACE починає другу сторінку

SCALE = 67                      # масштаб друку, %; за 67 ширина стовпців на друці точно така, як у малюнків
TOP, BOTTOM = 0.5, 0.12         # поля вгорі та внизу, дюймів; рядки Excel друкує нижчими, тож насправді внизу теж 0,5
LEFT, RIGHT = 0.7, 0.3          # поля з боків, дюймів; таблиця трохи вужча, щоб не переходила на ще одну сторінку
PAGE = 1186.5                   # висота рядків на сторінці, пт
HEAD = 10                       # рядок заголовка карти, пт; заголовок займає два рядки
STEP = 0.75                     # висота рядка Excel кратна пікселю, пт
MAP_ROWS, PHOTO_ROW = 38, 14
PHOTO_GAP = 10                  # між фото, пікселів
PHOTO_FRAME, PHOTO_SIDE = 1, 1200               # рамка фото: ширина до висоти, ширина у пікселях
SPARE = 1.04                    # на друці Excel рядки на 3% нижчі, ніж малюнок такої самої висоти
DETAIL = 2480                   # ширина карти у файлі дейліка, пікселів
EMU = 9525                      # одиниць малюнка в пікселі
LINK = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
ANCHOR = re.compile(r"<xdr:(twoCell|oneCell|absolute)Anchor\b.*?</xdr:\1Anchor>", re.S)


# ---------------------------------------------------------------- аркуш

def cell_texts(sheet, shared):
    """{адреса: текст} клітинок з текстом."""
    items = [plain(i) for i in re.findall(r"<si>(.*?)</si>|<si\s*/>", shared, re.S)]
    found = {}
    for at, kind, body in re.findall(r'<c r="([A-Z]+\d+)"[^>]*?\bt="(s|inlineStr)"[^>]*>(.*?)</c>', sheet, re.S):
        found[at] = items[int(re.search(r"<v>(\d+)</v>", body)[1])] if kind == "s" else plain(body)
    return found


def plain(xml):
    return html.unescape("".join(re.findall(r"<t(?: [^>]*)?>(.*?)</t>", xml, re.S))).strip()


def split(address):
    letters, row = re.fullmatch(r"([A-Z]+)(\d+)", address).groups()
    return xlsx.column(letters), int(row)


def find(texts, start):
    """(стовпець, рядок) першого напису, що починається так."""
    places = sorted((split(a)[::-1] for a, t in texts.items() if t.startswith(start)))
    if not places:
        raise mesa.MesaError(f"змінилася форма дейліка: немає напису «{start}»")
    return places[0][::-1]


def row_heights(sheet):
    usual = float(m[1]) if (m := re.search(r'defaultRowHeight="([\d.]+)"', sheet)) else 15
    return usual, {int(r): float(h[1]) for r, tail in re.findall(r'<row r="(\d+)"([^>]*)>', sheet)
                   if (h := re.search(r'\bht="([\d.]+)"', tail))}


def fixed_heights(sheet, below, usual, tall):
    """Записує висоту кожного рядка до below: інакше малюнки можуть зсунутися на сусідній розділ."""
    ready = {int(m[1]): m[0] for m in re.finditer(r'<row r="(\d+)"[^>]*?(?:/>|>.*?</row>)', sheet, re.S)
             if int(m[1]) < below}
    fresh = []
    for number in range(1, below):
        row = ready.get(number, f'<row r="{number}"/>')
        head = re.match(r"<row[^>]*?(/?)>", row)
        kept = re.sub(r'\s(ht|customHeight)="[^"]*"', "", head[0][:len(head[0]) - 1 - len(head[1])]).rstrip()
        fresh.append(f'{kept} ht="{tall.get(number, usual):g}" customHeight="1"{head[1]}>{row[head.end():]}')
    start = sheet.index(">", sheet.index("<sheetData")) + 1
    return sheet[:start] + "".join(fresh) + "</sheetData>" + sheet.split("</sheetData>", 1)[1]


def column_widths(sheet, count):
    """Ширина перших count стовпців у пікселях."""
    usual = float(m[1]) if (m := re.search(r'defaultColWidth="([\d.]+)"', sheet)) else 9.14
    widths = [usual] * count
    for tag in re.findall(r"<col [^>]*>", sheet):
        first, last, width = (re.search(rf'\b{n}="([\d.]+)"', tag) for n in ("min", "max", "width"))
        for at in range(int(first[1]), min(int(last[1]), count) + 1):
            widths[at - 1] = float(width[1]) if width else usual
    return [int(w * 7 + 5) for w in widths]


def filled(heights, total):
    """Висоти, пропорційно розтягнуті до total; остачу округлення розкладено по рядках."""
    share, whole, done, result = total / sum(heights), 0, 0, []
    for height in heights:
        whole += height * share
        result.append(round((whole - done) / STEP) * STEP)
        done += result[-1]
    return result


def page_heights(tall, usual, second, top):
    """{рядок: висота} таблиць: кожна з двох сторінок заповнена до PAGE."""
    result = dict(tall)
    for rows in (range(1, second), range(second, top)):
        now = [tall.get(r, usual) for r in rows]
        if abs(sum(now) - PAGE) >= STEP:         # уже заповнена сторінка не міняється
            result.update(zip(rows, filled(now, PAGE)))
    return result


def pairs(count):
    """Номери карт на сторінках, по дві."""
    return [tuple(range(i, min(i + 2, count))) for i in range(0, count, 2)]


def map_rows(width, ratio, least=0):
    """Висоти рядків під картою, пт: у сумі на карту з запасом, але не менше least; остача по пікселю на рядок."""
    pixels, more = divmod(max(math.ceil(width * ratio * SPARE + 6), int(least / STEP)), MAP_ROWS)
    return [(pixels + (i < more)) * STEP for i in range(MAP_ROWS)]


def map_width(ratios, table, pages):
    """Найбільша спільна ширина карт, за якої кожна сторінка вміщається на A4."""
    for width in range(table, 300, -1):
        if all(sum(2 * HEAD + sum(map_rows(width, ratios[i])) for i in page) <= PAGE for page in pages):
            return width
    raise mesa.MesaError("карти не вміщаються на сторінки A4")


def photo_places(count, width):
    """(ширина рамки, висота рамки, [(x, y)]): рамки однакові за будь-якої кількості фото, по дві в ряду."""
    wide = int((width - PHOTO_GAP) / 2)
    tall = int(wide / PHOTO_FRAME)
    places = []
    for i in range(count):
        row = min(2, count - i // 2 * 2)        # непарне останнє фото стає посередині
        left = (width - row * wide - (row - 1) * PHOTO_GAP) / 2
        places.append((left + i % 2 * (wide + PHOTO_GAP), i // 2 * (tall * SPARE + PHOTO_GAP)))
    return wide, tall, places


def photo_rows(tall, places):
    """Висоти рядків під фото, пт."""
    return [PHOTO_ROW] * math.ceil((places[-1][1] + tall * SPARE + 12) * STEP / PHOTO_ROW)


def framed(image):
    """Фото на всю рамку PHOTO_FRAME без полів і розтягування: зайве обрізано.

    Високе фото обрізається майже все знизу, бо люди й обрій угорі; широке порівну з боків.
    """
    from PIL import Image, ImageOps
    top = 0.05 if image.width / image.height < PHOTO_FRAME else 0.5
    return ImageOps.fit(image, (PHOTO_SIDE, round(PHOTO_SIDE / PHOTO_FRAME)), Image.LANCZOS, centering=(0.5, top))


# ---------------------------------------------------------------- малюнки

class Drawing:
    """Малюнки вкладки: прибирає старі, ставить нові."""

    def __init__(self, xml, links, widths):
        self.xml, self.links, self.widths, self.media = xml, links, widths, {}

    def drop(self, unwanted):
        """Прибирає об'єкти, для яких unwanted(рядок від 1, чи це малюнок) істинне."""
        def judge(match):
            at = re.search(r"<xdr:from>.*?<xdr:row>(\d+)</xdr:row>", match[0], re.S)
            return "" if at and unwanted(int(at[1]) + 1, "<xdr:pic>" in match[0]) else match[0]
        self.xml = ANCHOR.sub(judge, self.xml)
        for link in re.findall(r"<Relationship\b[^>]*>", self.links):
            if '"{}"'.format(re.search(r'\bId="([^"]+)', link)[1]) not in self.xml:
                self.links = self.links.replace(link, "")

    def add(self, name, image, x, y, width, height, row, heights):
        """Ставить малюнок на x, y пікселів від лівого краю і верху рядка row."""
        kind = "png" if name == "weather" else "jpeg"
        body = io.BytesIO()
        image.save(body, "PNG") if kind == "png" else image.save(body, "JPEG", quality=92, dpi=(300, 300))
        file = f"auto_{name}.{kind}"
        self.media[f"xl/media/{file}"] = body.getvalue()

        def corner(name, x, y, row):
            column = 0
            while y > heights(row) / STEP:
                y -= heights(row) / STEP
                row += 1
            while x > self.widths[column]:
                x -= self.widths[column]
                column += 1
            return (f"<xdr:{name}><xdr:col>{column}</xdr:col><xdr:colOff>{int(x * EMU)}</xdr:colOff>"
                    f"<xdr:row>{row - 1}</xdr:row><xdr:rowOff>{int(y * EMU)}</xdr:rowOff></xdr:{name}>")
        # правий край на волосину лівіше за край таблиці, інакше Excel додає сторінку
        ends = corner("from", x, y, row) + corner("to", min(x + width, sum(self.widths) - 0.4), y + height, row)
        number = max(map(int, re.findall(r'<xdr:cNvPr id="(\d+)"', self.xml)), default=1) + 1
        size = f'cx="{int(width * EMU)}" cy="{int(height * EMU)}"'
        self.links = self.links.replace("</Relationships>", (
            f'<Relationship Id="rIdAuto{number}" Type="{LINK}/image" Target="../media/{file}"/></Relationships>'))
        self.xml = self.xml.replace("</xdr:wsDr>", (
            f"<xdr:twoCellAnchor>{ends}"
            f'<xdr:pic><xdr:nvPicPr><xdr:cNvPr id="{number}" name="{name}"/><xdr:cNvPicPr>'
            f'<a:picLocks noChangeAspect="1"/></xdr:cNvPicPr></xdr:nvPicPr><xdr:blipFill>'
            f'<a:blip xmlns:r="{LINK}" r:embed="rIdAuto{number}"/><a:stretch><a:fillRect/></a:stretch>'
            f'</xdr:blipFill><xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext {size}/></a:xfrm>'
            f'<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic><xdr:clientData/>'
            f"</xdr:twoCellAnchor></xdr:wsDr>"))


def open_picture(path, limit):
    """Зображення не ширше і не вище limit, повернуте так, як його знято."""
    from PIL import Image, ImageOps
    with Image.open(path) as image:
        image = ImageOps.exif_transpose(image).convert("RGB")
    if max(image.size) > limit:
        image.thumbnail((limit, limit), Image.LANCZOS)
    return image


def photo_order(name):
    """Порядок фото за назвою, числа за величиною: 2.jpg раніше за 10.jpg."""
    return [(0, int(part), "") if part.isdecimal() else (1, 0, part)
            for part in re.split(r"(\d+)", name.lower()) if part]


def photos(place):
    """(зображення, [зауваження]): від двох до чотирьох фото з папки дня або зі списку файлів."""
    files = place if isinstance(place, list) else sorted(
        (p for p in place.glob("*") if p.suffix.lower() in PICTURES),
        key=lambda p: photo_order(p.name)) if place.is_dir() else []
    notes, images = [], []
    for path in files:
        try:
            images.append(open_picture(path, 1800))
        except OSError as exc:
            notes.append(f"УВАГА, фото не прочитано: {path.name} ({exc})")
    if len(images) > PHOTO_LIMIT:
        notes.append(f"УВАГА, фото {len(images)}, у дейлік стали перші чотири")
    elif len(images) < 2:
        where = "за день" if isinstance(place, list) else f"у папці {place}"
        notes.append(f"УВАГА, фото {where}: {len(images)}, а потрібно від 2 до 4")
    return images[:PHOTO_LIMIT], notes


# ---------------------------------------------------------------- графік ф.с.

def cache(values, code):
    points = "".join(f'<c:pt idx="{i}"><c:v>{v:g}</c:v></c:pt>' for i, v in enumerate(values) if v is not None)
    return (f'<c:numCache><c:formatCode>{code}</c:formatCode><c:ptCount val="{len(values)}"/>'
            f"{points}</c:numCache>")


def month_chart(chart, sheet, rows, cells, day):
    """Графік записаних без браку ф.с. за весь місяць звіту, або None, якщо це інший графік."""
    ranges = re.findall(rf"<c:f>'?{sheet}'?!\$([A-Z]+)\$\d+:\$\1\$\d+</c:f>", chart)
    if "<c:barChart>" not in chart or len(ranges) != 2 or ranges[0] != "C":
        return None
    last = calendar.monthrange(day.year, day.month)[1]
    numbers = [rows[day.replace(day=d)] for d in range(1, last + 1)]
    if numbers != list(range(numbers[0], numbers[0] + last)):
        raise mesa.MesaError("дати місяця на вкладці стоять не поспіль, графік ф.с. не оновлено")
    for column, code in zip(ranges, ("m/d/yyyy", "General")):
        chart = re.sub(rf"(<c:f>'?{sheet}'?!\$){column}\$\d+:\${column}\$\d+(</c:f>)\s*(?:<c:numCache>.*?</c:numCache>)?",
                       lambda m: f"{m[1]}{column}${numbers[0]}:${column}${numbers[-1]}{m[2]}"
                       + cache([cells.get(f"{column}{n}") for n in numbers], code), chart, count=1, flags=re.S)

    def dates(match):                       # вісь дат: кожен день, підпис дд.мм сторч
        axis = re.sub(r"<c:(majorUnit|majorTimeUnit|minorUnit|minorTimeUnit) [^>]*>", "", match[0])
        axis = re.sub(r"<c:numFmt [^>]*>", lambda _: '<c:numFmt formatCode="dd\\.mm" sourceLinked="0"/>', axis)
        axis = re.sub(r"(<c:baseTimeUnit [^>]*>)", r'\1<c:majorUnit val="1"/><c:majorTimeUnit val="days"/>', axis)
        axis = re.sub(r"<a:bodyPr[^>]*>", '<a:bodyPr rot="-5400000" vert="horz"/>', axis, count=1)
        return re.sub(r"<a:defRPr\s*/>", '<a:defRPr sz="900"/>', axis, count=1)
    chart = re.sub(r"<c:dateAx>.*?</c:dateAx>", dates, chart, flags=re.S)
    chart = re.sub(r"(<c:valAx>.*?)<c:max [^>]*>", r"\1", chart, count=1, flags=re.S)
    if "<c:dLbls>" not in chart[:chart.index("<c:cat>")]:
        flags = "".join(f'<c:show{n} val="{int(n == "Val")}"/>'
                        for n in ("LegendKey", "Val", "CatName", "SerName", "Percent", "BubbleSize"))
        chart = chart.replace("<c:cat>", '<c:dLbls><c:numFmt formatCode="0;;" sourceLinked="0"/><c:spPr><a:noFill/>'
                              f'<a:ln><a:noFill/></a:ln></c:spPr><c:dLblPos val="outEnd"/>{flags}</c:dLbls><c:cat>', 1)
    frame = re.search(r"<c:plotArea>\s*<c:layout>.*?</c:layout>", chart, re.S)
    if frame:                               # місце під підписи дат
        fresh = re.sub(r'<c:h val="[^"]*"', '<c:h val="0.76"', frame[0])
        chart = chart.replace(frame[0], re.sub(r'<c:w val="[^"]*"', '<c:w val="0.93"', fresh), 1)
    return chart


def single_labels(chart):
    """Кругова діаграма, де біля частки двічі стоїть те саме число («11874; 11874»): лишає одне.

    Число пишеться в один рядок: інакше Excel переносить його посередині.
    """
    if "<c:pieChart>" not in chart:
        return None
    fresh = re.sub(r'(<c:showVal val="1"\s*/>\s*<c:showCatName val=)"1"', r'\1"0"', chart)
    fresh = re.sub(r"<c:dLbls>.*?</c:dLbls>", lambda m: m[0].replace('wrap="square"', 'wrap="none"'), fresh, flags=re.S)
    return fresh if fresh != chart else None


# ---------------------------------------------------------------- складання

def sections(sheet, top, heights):
    """Рядки розділів від top: heights = [(заголовок, висота рядка заголовка, висоти рядків)]."""
    styles = []
    for number in (top, top + 1):
        row = re.search(rf'<row r="{number}"[^>]*>(.*?)</row>', sheet, re.S)
        styles.append({c: s for c, s in re.findall(r'<c r="([A-Z]+)\d+"[^>]*?\bs="(\d+)"', row[1])
                       if xlsx.column(c) < 12} if row else {})
    rows, merges, number = [], [], top
    for title, head, tall in heights:
        for at, style in enumerate(styles):
            cells = "".join(f'<c r="{c}{number + at}" s="{s}"' + (
                f' t="inlineStr"><is><t>{escape(title)}</t></is></c>' if at == 0 and c == "A" else "/>")
                for c, s in style.items())
            rows.append(f'<row r="{number + at}" ht="{head}" customHeight="1">{cells}</row>')
        merges.append(f'<mergeCell ref="A{number}:L{number + 1}"/>')
        rows += [f'<row r="{number + 2 + i}" ht="{h}" customHeight="1"/>' for i, h in enumerate(tall)]
        number += 2 + len(tall)
    return "".join(rows), merges, number - 1


def month_maps(book, path, shared, images):
    """Ставить на місячний звіт карти дня замість попередніх. Повертає ({частина: текст}, {нова частина: байти})."""
    sheet = book.read(path).decode("utf-8")
    texts, (usual, tall) = cell_texts(sheet, shared), row_heights(sheet)
    starts = [find(texts, title)[1] for title, _ in MONTH_MAPS]
    links = book.read(f"xl/worksheets/_rels/{PurePosixPath(path).name}.rels").decode("utf-8")
    draw_path = "xl/" + re.search(r'Target="[^"]*?(drawings/[^"]+)"', links)[1]
    link_path = f"xl/drawings/_rels/{PurePosixPath(draw_path).name}.rels"
    widths = column_widths(sheet, MONTH_COLUMNS)
    drawing = Drawing(book.read(draw_path).decode("utf-8"), book.read(link_path).decode("utf-8"), widths)
    drawing.drop(lambda row, picture: row >= starts[0])

    def height(row):
        return tall.get(row, usual)
    for (_, name), start, end in zip(MONTH_MAPS, starts, starts[1:] + [starts[-1] + MONTH_ROWS]):
        if image := images.get(name):
            room = sum(height(r) for r in range(start + 2, end)) / STEP - 8
            width = min(sum(widths), room * image.width / image.height)
            drawing.add(name, image, (sum(widths) - width) / 2, 4, width, width * image.height / image.width,
                        start + 2, height)
    return {draw_path: drawing.xml, link_path: drawing.links}, drawing.media


def dress(book, paths, names, main, data, day, folders, weather, keep_weather):
    """Складає оформлення. Повертає ({частина: текст}, {нова частина: байти}, {прибрані}, [рядки звіту]).

    paths: {вкладка: шлях}; names: (головна, для даних); main, data: (текст, рядки дат, числа);
    folders: (папка карт дня, папка або список фото дня); keep_weather: лишити старий рисунок, якщо погоди немає.
    """
    sheet_name, input_name = names
    _, rows, cells = data
    sheet, whole = main
    notes = []
    texts = cell_texts(sheet, book.read("xl/sharedStrings.xml").decode("utf-8"))
    top = find(texts, SURVEY)[1]
    second, (rain, wind), alerts = find(texts, PACE)[1], find(texts, RAIN), find(texts, ALERTS)[1]
    if not second < wind < alerts < top:
        raise mesa.MesaError("змінився порядок розділів дейліка")
    widths = column_widths(sheet, 12)
    usual, tall = row_heights(sheet)
    tall = page_heights(tall, usual, second, top)

    # карти й місце під них
    images = []
    chosen = [m for m in MAPS if m[0] != LOST or (folders[0] / f"{LOST}_{day.isoformat()}.jpg").is_file()]
    pages = pairs(len(chosen))
    for name, title in chosen:
        path = folders[0] / f"{name}_{day.isoformat()}.jpg"
        try:
            images.append(open_picture(path, DETAIL))
        except OSError:
            images.append(None)
            notes.append(f"УВАГА, немає карти {path.name}: місце під «{title.split(' /')[0]}» порожнє")
    ratios = [i.height / i.width if i else 0.8 for i in images]
    width = map_width(ratios, sum(widths), pages)
    # дві карти на сторінці ділять її порівну, щоб поля зверху й знизу були однакові
    share = {i: PAGE / 2 - 2 * HEAD for page in pages if len(page) == 2 for i in page}
    if any(sum(sum(map_rows(width, ratios[i], share[i])) + 2 * HEAD for i in page) > PAGE
           for page in pages if len(page) == 2):
        share = {}
    parts = [(title, HEAD, map_rows(width, ratio, share.get(i, 0)))
             for i, ((_, title), ratio) in enumerate(zip(chosen, ratios))]
    pictures, said = photos(folders[1])
    notes += said
    *frame, places = photo_places(max(len(pictures), 1), sum(widths))
    under_photos = photo_rows(frame[1], places)
    fresh, merges, last = sections(sheet, top, parts + [(PHOTOS, PHOTO_ROW, under_photos)])
    starts = [top + i * (2 + MAP_ROWS) for i in range(len(chosen) + 1)]

    sheet = fixed_heights(sheet, top, usual, tall)
    sheet = sheet.replace("</sheetData>", fresh + "</sheetData>")
    merged = [m for m in re.findall(r"<mergeCell [^>]*>", sheet)
              if int(re.search(r'ref="[A-Z]+(\d+)', m)[1]) < top] + merges
    sheet = re.sub(r"<mergeCells.*?</mergeCells>",
                   f'<mergeCells count="{len(merged)}">{"".join(merged)}</mergeCells>', sheet, flags=re.S)
    breaks = [second - 1] + [starts[page[0]] - 1 for page in pages]
    closing = sum(head * 2 + sum(under) for _, head, under in (*(parts[i] for i in pages[-1]),
                                                               (PHOTOS, PHOTO_ROW, under_photos)))
    if closing > PAGE:                          # інакше фото стають під останньою картою
        breaks.append(starts[-1] - 1)
    lines = "".join(f'<brk id="{b}" max="16383" man="1"/>' for b in breaks)
    lines = f'<rowBreaks count="{len(breaks)}" manualBreakCount="{len(breaks)}">{lines}</rowBreaks>'
    sheet = re.sub(r"<rowBreaks.*?</rowBreaks>", "", sheet, flags=re.S)
    sheet, set_up = re.subn(r"(<pageSetup\b[^>]*?/>(?:\s*<headerFooter.*?</headerFooter>|\s*<headerFooter[^>]*/>)?)",
                            lambda m: re.sub(r'\bscale="\d+"', f'scale="{SCALE}"', m[1]) + lines,
                            sheet, count=1, flags=re.S)
    if not set_up:
        raise mesa.MesaError("у дейліку немає параметрів сторінки")
    for side, inches in (("top", TOP), ("bottom", BOTTOM), ("left", LEFT), ("right", RIGHT),
                         ("header", 0.1), ("footer", 0.1)):
        sheet = re.sub(rf'(<pageMargins\b[^>]*?\b{side}=")[^"]*', rf"\g<1>{inches}", sheet)
    sheet = re.sub(r'(<printOptions\b[^>]*?) horizontalCentered="1"', r"\1", sheet)     # від лівого поля
    sheet = re.sub(r'(<dimension ref="A1:[A-Z]+)\d+', rf"\g<1>{last}", sheet)
    whole = re.sub(rf"(<definedName name=\"_xlnm\.Print_Area\"[^>]*>'?{sheet_name}'?!)[^<]*",
                   rf"\g<1>$A$1:$L${last}", whole)

    # малюнки
    path = paths[sheet_name]
    links = book.read(f"xl/worksheets/_rels/{PurePosixPath(path).name}.rels").decode("utf-8")
    target = re.search(r'Target="[^"]*?(drawings/[^"]+)"', links)
    if not target:
        raise mesa.MesaError("на вкладці дейліка немає малюнків")
    draw_path = "xl/" + target[1]
    link_path = f"xl/drawings/_rels/{PurePosixPath(draw_path).name}.rels"
    drawing = Drawing(book.read(draw_path).decode("utf-8"), book.read(link_path).decode("utf-8"), widths)
    replace_wind = weather is not None or not keep_weather
    drawing.drop(lambda row, picture: row >= top or picture and replace_wind and wind <= row < alerts)
    fresh_rows = {int(r): float(h) for r, h in re.findall(r'<row r="(\d+)" ht="([\d.]+)"', fresh)}

    def height(row):
        return fresh_rows.get(row) or tall.get(row, usual)
    for (name, _), image, start in zip(chosen, images, starts):
        if image:
            drawing.add(name, image, (sum(widths) - width) / 2, 3, width, width * image.height / image.width,
                        start + 2, height)
    for i, (image, (x, y)) in enumerate(zip(pictures, places), 1):
        drawing.add(f"photo_{i}", framed(image), x, y + 8, *frame, starts[-1] + 2, height)
    if weather:
        import weather as meteo
        size = sum(widths[:rain]) - 8, sum(height(r) for r in range(wind, alerts)) / STEP / SPARE - 8
        drawing.add("weather", meteo.picture(weather, day, size), 4, 4, *size, wind, height)

    # графік ф.с. за місяць
    changed, dated = {}, False
    for link in re.findall(r"<Relationship\b[^>]*>", drawing.links):
        if chart := re.search(r'Target="[^"]*?(charts/[^"]+)"', link):
            text = month_chart(book.read(f"xl/{chart[1]}").decode("utf-8"), input_name, rows, cells, day)
            if text:
                changed[f"xl/{chart[1]}"], dated = text, True
            elif fresh_chart := single_labels(book.read(f"xl/{chart[1]}").decode("utf-8")):
                changed[f"xl/{chart[1]}"] = fresh_chart
    if not dated:
        notes.append("УВАГА, графік відпрацювання не знайдено, його дати не оновлено")

    changed.update({path: sheet, "xl/workbook.xml": whole, draw_path: drawing.xml, link_path: drawing.links})
    parts, media = month_maps(book, paths[MONTH], book.read("xl/sharedStrings.xml").decode("utf-8"),
                              {name: image for (name, _), image in zip(chosen, images)})
    changed.update(parts)
    drawing.media.update(media)
    # зображення, на які більше ніхто не посилається
    used = "".join(changed.get(n) or book.read(n).decode("utf-8") for n in book.namelist() if n.endswith(".rels"))
    removed = {n for n in book.namelist() if n.startswith("xl/media/") and n not in drawing.media
               and f'/{PurePosixPath(n).name}"' not in used}
    kinds = book.read("[Content_Types].xml").decode("utf-8")
    for kind in ("jpeg", "png"):
        if f'Extension="{kind}"' not in kinds:
            kinds = re.sub(r"(<Types\b[^>]*>)", rf'\1<Default Extension="{kind}" ContentType="image/{kind}"/>', kinds)
            changed["[Content_Types].xml"] = kinds
    share = f"{width / sum(widths):.0%}"
    notes.append(f"карт у дейліку: {sum(1 for i in images if i)} з {len(chosen)}, ширина {share} ширини таблиць; "
                 f"фото: {len(pictures)}")
    return changed, drawing.media, removed, notes
