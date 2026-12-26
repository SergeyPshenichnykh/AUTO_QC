# -*- coding: utf-8 -*-
"""Оформлення дейліка: карти, фото, рисунок погоди, графік ф.с. за місяць і сторінки A4.

Усе нижче таблиці повітряних тривог щоразу складається наново: сім карт у сталому порядку,
однакової ширини і без розтягування, найбільші, що вміщаються по дві на сторінку, а в кінці фото.
Підписи й формули таблиць наводить tables.py; шаблон лишається яким був.
"""
import calendar
import io
import math
import re
from pathlib import PurePosixPath
from xml.sax.saxutils import escape

import mesa
import xlsx

SURVEY = "Прогрес топогеодезичної зйомки"
# (назва файлу карти, заголовок розділу); перша стоїть на сторінці з тривогами, далі по дві
MAPS = (("Topo_Progress_RP", SURVEY + ", ПП / Surveying Progress Map, Receivers"),
        ("Topo_Progress_SP", SURVEY + ", ПЗ / Surveying Progress Map, Sources"),
        ("Drilling_Progress", "Прогрес буріння / Drilling Progress Map"),
        ("Layout_Progress", "Прогрес встановлення обладнання / Lay-out Progress Map"),
        ("Node_Status", "Карта стану нод / Node Status Map"),
        ("Land_Access", "Карта сільгоспугідь / Agricultural access map"),
        ("Recording_Progress", "Прогрес відпрацювання / Recording Progress Map"))
PAGES = ((0,), (1, 2), (3, 4), (5, 6))
PHOTOS = "Фотозвіт / Daily Photo report"
WIND, RAIN = "Графіки швидкості вітру", "Періоди дощу"
SURVEYING, ALERTS, SCHEDULE = "Топогеодезичні роботи", "Повітряні тривоги", "Графік відпрацювання"

SCALE = 64                      # масштаб друку, %
MARGIN = 0.25                   # поля вгорі та внизу, дюймів
PAGE = 1245                     # висота A4 за цього масштабу і полів, пт, із запасом 1%
HEAD = 10                       # рядок заголовка карти, пт; заголовок займає два рядки
STEP = 0.75                     # висота рядка Excel кратна пікселю, пт
MAP_ROWS, PHOTO_ROWS, PHOTO_ROW = 38, 31, 14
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
    return "".join(re.findall(r"<t(?: [^>]*)?>(.*?)</t>", xml, re.S)).strip()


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


def map_rows(width, ratio):
    """Висоти рядків під картою, пт: у сумі рівно на карту, остача по пікселю на рядок."""
    pixels, more = divmod(math.ceil(width * ratio + 6), MAP_ROWS)
    return [(pixels + (i < more)) * STEP for i in range(MAP_ROWS)]


def map_width(ratios, above, table):
    """Найбільша спільна ширина карт, за якої кожна сторінка вміщається на A4."""
    for width in range(table - 6, 300, -1):
        if all(sum(2 * HEAD + sum(map_rows(width, ratios[i])) for i in page)
               + (above if 0 in page else 0) <= PAGE for page in PAGES):
            return width
    raise mesa.MesaError("карти не вміщаються на сторінки A4")


def photo_places(sizes, width, height, gap=6):
    """[(x, y, ширина, висота)]: один або два ряди однакової висоти, фото не розтягнуті."""
    def grid(rows):
        shares = [sum(w / h for w, h in row) for row in rows]
        tall = min([(height - gap * (len(rows) - 1)) / len(rows)]
                   + [(width - gap * (len(row) - 1)) / share for row, share in zip(rows, shares)])
        places, y = [], 0
        for row, share in zip(rows, shares):
            x = (width - tall * share - gap * (len(row) - 1)) / 2
            for w, h in row:
                places.append((x, y, tall * w / h, tall))
                x += tall * w / h + gap
            y += tall + gap
        return places
    half = len(sizes) // 2                  # чотири фото стають 4 або 2 і 2, три: 3, 1 і 2 або 2 і 1
    ways = [[sizes]] + [[sizes[:i], sizes[i:]] for i in {half, len(sizes) - half} if i and len(sizes) > 1]
    return max(map(grid, ways), key=lambda places: sum(w * h for *_, w, h in places))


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
            if f'"{re.search(r"""\bId="([^"]+)""", link)[1]}"' not in self.xml:
                self.links = self.links.replace(link, "")

    def add(self, name, image, x, y, width, height, row, heights):
        """Ставить малюнок на x, y пікселів від лівого краю і верху рядка row."""
        kind = "png" if name == "weather" else "jpeg"
        body = io.BytesIO()
        image.save(body, "PNG") if kind == "png" else image.save(body, "JPEG", quality=92, dpi=(300, 300))
        file = f"auto_{name}.{kind}"
        self.media[f"xl/media/{file}"] = body.getvalue()
        while y > heights(row) / STEP:
            y -= heights(row) / STEP
            row += 1
        column = 0
        while x > self.widths[column]:
            x -= self.widths[column]
            column += 1
        number = max(map(int, re.findall(r'<xdr:cNvPr id="(\d+)"', self.xml)), default=1) + 1
        size = f'cx="{int(width * EMU)}" cy="{int(height * EMU)}"'
        self.links = self.links.replace("</Relationships>", (
            f'<Relationship Id="rIdAuto{number}" Type="{LINK}/image" Target="../media/{file}"/></Relationships>'))
        self.xml = self.xml.replace("</xdr:wsDr>", (
            f"<xdr:oneCellAnchor><xdr:from><xdr:col>{column}</xdr:col><xdr:colOff>{int(x * EMU)}</xdr:colOff>"
            f"<xdr:row>{row - 1}</xdr:row><xdr:rowOff>{int(y * EMU)}</xdr:rowOff></xdr:from><xdr:ext {size}/>"
            f'<xdr:pic><xdr:nvPicPr><xdr:cNvPr id="{number}" name="{name}"/><xdr:cNvPicPr>'
            f'<a:picLocks noChangeAspect="1"/></xdr:cNvPicPr></xdr:nvPicPr><xdr:blipFill>'
            f'<a:blip xmlns:r="{LINK}" r:embed="rIdAuto{number}"/><a:stretch><a:fillRect/></a:stretch>'
            f'</xdr:blipFill><xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext {size}/></a:xfrm>'
            f'<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic><xdr:clientData/>'
            f"</xdr:oneCellAnchor></xdr:wsDr>"))


def open_picture(path, limit):
    """Зображення не ширше і не вище limit, повернуте так, як його знято."""
    from PIL import Image, ImageOps
    with Image.open(path) as image:
        image = ImageOps.exif_transpose(image).convert("RGB")
    if max(image.size) > limit:
        image.thumbnail((limit, limit), Image.LANCZOS)
    return image


def photos(folder):
    """(зображення, [зауваження]): від двох до чотирьох фото з папки дня."""
    files = sorted((p for p in folder.glob("*") if p.suffix.lower() in (".jpg", ".jpeg", ".png")),
                   key=lambda p: (len(p.stem), p.stem.lower())) if folder.is_dir() else []
    notes, images = [], []
    for path in files:
        try:
            images.append(open_picture(path, 1800))
        except OSError as exc:
            notes.append(f"УВАГА, фото не прочитано: {path.name} ({exc})")
    if len(images) > 4:
        notes.append(f"УВАГА, фото {len(images)}, у дейлік стали перші чотири")
    elif len(images) < 2:
        notes.append(f"УВАГА, фото у папці {folder}: {len(images)}, а потрібно від 2 до 4")
    return images[:4], notes


# ---------------------------------------------------------------- графік ф.с.

def cache(values, code):
    points = "".join(f'<c:pt idx="{i}"><c:v>{v:g}</c:v></c:pt>' for i, v in enumerate(values) if v is not None)
    return (f'<c:numCache><c:formatCode>{code}</c:formatCode><c:ptCount val="{len(values)}"/>'
            f"{points}</c:numCache>")


def month_chart(chart, sheet, rows, cells, day):
    """Графік прийнятих ф.с. за весь місяць звіту, або None, якщо це інший графік."""
    ranges = re.findall(rf"<c:f>'?{sheet}'?!\$([A-Z]+)\$\d+:\$\1\$\d+</c:f>", chart)
    if "<c:barChart>" not in chart or len(ranges) != 2 or ranges[0] != "C":
        return None
    if ranges[1] == "K":                    # у шаблоні всі записані, у дейліку потрібні прийняті
        chart = re.sub(rf"(<c:f>'?{sheet}'?!\$)K(\$\d+:\$)K(\$)", r"\1P\2P\3", chart)
        ranges[1] = "P"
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


def dress(book, paths, names, main, data, day, folders, weather, keep_weather):
    """Складає оформлення. Повертає ({частина: текст}, {нова частина: байти}, {прибрані}, [рядки звіту]).

    paths: {вкладка: шлях}; names: (головна, для даних); main, data: (текст, рядки дат, числа);
    folders: (карти дня, фото дня); keep_weather: лишити старий рисунок, якщо погоди немає.
    """
    sheet_name, input_name = names
    _, rows, cells = data
    sheet, whole = main
    notes = []
    texts = cell_texts(sheet, book.read("xl/sharedStrings.xml").decode("utf-8"))
    top = find(texts, SURVEY)[1]
    wind, rain, after = find(texts, WIND)[1], find(texts, RAIN)[0], find(texts, SURVEYING)[1]
    alerts, schedule = find(texts, ALERTS)[1], find(texts, SCHEDULE)[1]
    if not wind < after < alerts < top:
        raise mesa.MesaError("змінився порядок розділів дейліка")
    widths = column_widths(sheet, 12)
    usual, tall = row_heights(sheet)

    # карти й місце під них
    images = []
    for name, title in MAPS:
        path = folders[0] / f"{name}_{day.isoformat()}.jpg"
        try:
            images.append(open_picture(path, DETAIL))
        except OSError:
            images.append(None)
            notes.append(f"УВАГА, немає карти {path.name}: місце під «{title.split(' /')[0]}» порожнє")
    ratios = [i.height / i.width if i else 0.8 for i in images]
    above = sum(tall.get(r, usual) for r in range(alerts, top))
    width = map_width(ratios, above, sum(widths))
    parts = [(title, HEAD, map_rows(width, ratio)) for (_, title), ratio in zip(MAPS, ratios)]
    fresh, merges, last = sections(sheet, top, parts + [(PHOTOS, PHOTO_ROW, [PHOTO_ROW] * PHOTO_ROWS)])
    starts = [top + i * (2 + MAP_ROWS) for i in range(len(MAPS) + 1)]

    sheet = fixed_heights(sheet, top, usual, tall)
    sheet = sheet.replace("</sheetData>", fresh + "</sheetData>")
    merged = [m for m in re.findall(r"<mergeCell [^>]*>", sheet)
              if int(re.search(r'ref="[A-Z]+(\d+)', m)[1]) < top] + merges
    sheet = re.sub(r"<mergeCells.*?</mergeCells>",
                   f'<mergeCells count="{len(merged)}">{"".join(merged)}</mergeCells>', sheet, flags=re.S)
    breaks = [wind - 1, alerts - 1] + [starts[page[0]] - 1 for page in PAGES[1:]] + [starts[-1] - 1]
    lines = "".join(f'<brk id="{b}" max="16383" man="1"/>' for b in breaks)
    lines = f'<rowBreaks count="{len(breaks)}" manualBreakCount="{len(breaks)}">{lines}</rowBreaks>'
    sheet = re.sub(r"<rowBreaks.*?</rowBreaks>", "", sheet, flags=re.S)
    sheet, set_up = re.subn(r"(<pageSetup\b[^>]*?/>(?:\s*<headerFooter.*?</headerFooter>|\s*<headerFooter[^>]*/>)?)",
                            lambda m: re.sub(r'\bscale="\d+"', f'scale="{SCALE}"', m[1]) + lines,
                            sheet, count=1, flags=re.S)
    if not set_up:
        raise mesa.MesaError("у дейліку немає параметрів сторінки")
    for side, inches in (("top", MARGIN), ("bottom", MARGIN), ("header", 0.1), ("footer", 0.1)):
        sheet = re.sub(rf'(<pageMargins\b[^>]*?\b{side}=")[^"]*', rf"\g<1>{inches}", sheet)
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
    drawing.drop(lambda row, picture: row >= top or picture and replace_wind and wind <= row < after)
    fresh_rows = {int(r): float(h) for r, h in re.findall(r'<row r="(\d+)" ht="([\d.]+)"', fresh)}

    def height(row):
        return fresh_rows.get(row) or tall.get(row, usual)
    for (name, _), image, start in zip(MAPS, images, starts):
        if image:
            drawing.add(name, image, (sum(widths) - width) / 2, 3, width, width * image.height / image.width,
                        start + 2, height)
    pictures, said = photos(folders[1])
    notes += said
    if pictures:
        room = PHOTO_ROWS * PHOTO_ROW / STEP - 12
        for i, (image, (x, y, w, h)) in enumerate(zip(pictures, photo_places(
                [p.size for p in pictures], sum(widths) - 8, room)), 1):
            drawing.add(f"photo_{i}", image, x + 4, y + 8, w, h, starts[-1] + 2, height)
    if weather:
        import weather as meteo
        size = sum(widths[:rain]) - 8, sum(height(r) for r in range(wind + 1, after)) / STEP - 8
        drawing.add("weather", meteo.picture(weather, day, size), 4, 4, *size, wind + 1, height)

    # графік ф.с. за місяць, не ширший за свій заголовок
    changed, chart_link = {}, None
    for link in re.findall(r"<Relationship\b[^>]*>", drawing.links):
        if chart := re.search(r'Target="[^"]*?(charts/[^"]+)"', link):
            text = month_chart(book.read(f"xl/{chart[1]}").decode("utf-8"), input_name, rows, cells, day)
            if text:
                changed[f"xl/{chart[1]}"], chart_link = text, re.search(r'\bId="([^"]+)"', link)[1]
    if chart_link:
        title = next(m for m in merged if f'"A{schedule}:' in m)
        end = split(re.search(r':([A-Z]+\d+)"', title)[1])[0] + 1

        def narrow(match):
            if f'"{chart_link}"' not in match[0]:
                return match[0]
            return re.sub(r"(<xdr:to>\s*<xdr:col>)\d+(</xdr:col>\s*<xdr:colOff>)-?\d+", rf"\g<1>{end}\g<2>0", match[0])
        drawing.xml = ANCHOR.sub(narrow, drawing.xml)
    else:
        notes.append("УВАГА, графік відпрацювання не знайдено, його дати не оновлено")

    changed.update({path: sheet, "xl/workbook.xml": whole, draw_path: drawing.xml, link_path: drawing.links})
    # зображення, на які більше ніхто не посилається
    used = drawing.links + "".join(book.read(n).decode("utf-8") for n in book.namelist()
                                   if n.endswith(".rels") and n != link_path)
    removed = {n for n in book.namelist() if n.startswith("xl/media/") and n not in drawing.media
               and f'/{PurePosixPath(n).name}"' not in used}
    kinds = book.read("[Content_Types].xml").decode("utf-8")
    for kind in ("jpeg", "png"):
        if f'Extension="{kind}"' not in kinds:
            kinds = re.sub(r"(<Types\b[^>]*>)", rf'\1<Default Extension="{kind}" ContentType="image/{kind}"/>', kinds)
            changed["[Content_Types].xml"] = kinds
    share = f"{width / sum(widths):.0%}"
    notes.append(f"карт у дейліку: {sum(1 for i in images if i)} з {len(MAPS)}, ширина {share} ширини таблиць; "
                 f"фото: {len(pictures)}")
    return changed, drawing.media, removed, notes
