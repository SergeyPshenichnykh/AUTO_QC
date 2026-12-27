# -*- coding: utf-8 -*-
"""Карта потрав: де дозволено працювати, а де ні, на проєктних ПП і ПЗ, з розмотаними ПП
і відпрацьованими ПЗ.

Статуси ділянок беруться з файлу .kmz або .kml у папці 04_Maps\\00_Potravy, дата статусів
має бути в назві: Potravy_2026-12-18.kmz. Нові статуси = новий файл поруч, код не міняється.
За день будується карта за найновішим файлом, не пізнішим за цей день; дата статусів
стоїть у заголовку карти. Папки у файлі називаються так само, як категорії в CATEGORIES.
Уточнення від замовника лежать там само в таблицях ALLOWED і CHANGED і діють для всіх файлів.
"""
import csv
import datetime as dt
import re
import zipfile
from collections import Counter, defaultdict, namedtuple
from xml.etree import ElementTree

import maps
from maps import BLACK, REPORT as SIZE, WHITE, Style

FOLDER = "00_Potravy"            # в 04_Maps
# ПЗ, які дозволено попри статус ділянки: таблиця в тій самій папці, окремо від файлу статусів,
# тому новий файл потрав її не змінює. Стовпці: лінія;пікет;дата;джерело;статус
ALLOWED = "Allowed_Sources.csv"
# ділянки зі зміненим статусом, так само окремо від файлу статусів. Ділянку впізнаємо за місцем
# центру й площею, бо назви на зразок «з картинки 1» у новому файлі можуть дістатися іншим.
# Стовпці: назва;було;стало;схід;північ;площа;дата;джерело (метри UTM 36N, гектари)
CHANGED = "Changed_Areas.csv"
SAME_PLACE, SAME_AREA = 50, 0.1  # м між центрами і частка площі, у межах яких ділянка та сама
Category = namedtuple("Category", "english color")
# порядок = порядок рядків легенди; якщо ділянки накладаються, пункт рахується за першою
CATEGORIES = {
    "Дозволені роботи": Category("Access granted", (45, 190, 45)),
    "Усна домовленість": Category("Verbal agreement", (255, 180, 0)),
    "Дозволено піші проходи": Category("On foot only", (245, 120, 190)),
    "В процесі перемовин": Category("Under negotiation", (90, 135, 245)),
}
# де працювати не дозволено; пункти без статусу недозволеними не вважаються
CLOSED_SOURCES = ("Усна домовленість", "Дозволено піші проходи", "В процесі перемовин")
CLOSED_RECEIVERS = ("В процесі перемовин",)

FILL, SIGN_FILL = 1, 100      # непрозорість ділянок на карті (частка) і в легенді (%)
RECEIVER = Style((0, 0, 255), 3, "circle")    # решта ПП: дрібні сині
SOURCES = {"E": Style((120, 0, 170), 11, "triangle"), "S": Style((0, 40, 130), 8, "square")}
# де не дозволено: той самий значок, трохи більший; ПЗ червоні, ПП жовті
CLOSED_COLOR = {"E": (255, 0, 0), "S": (255, 0, 0), "R": (255, 240, 0)}
LAID = Style((0, 0, 255), 8, "circle")        # ПП з нодами: великі сині
# відпрацьовані ПЗ: яскраві значки карти відпрацювання, більші, поверх усього
SHOT = {"E": maps.STYLES["recorded", "E"]._replace(diameter=26, width=1.5),
        "S": maps.STYLES["recorded", "S"]._replace(diameter=19, width=1.5)}
# контур площі чорний: зелений, як на інших картах, зливався б з дозволеними ділянками
CONTOUR = maps.ZONES["01_Contour"]._replace(line=BLACK)
CELL = 200                       # м, крок сітки, за якою шукаємо ділянку під пунктом

TOO_EARLY = "статуси потрав відомі лише з"

Statuses = namedtuple("Statuses", "date path areas notes")


# ---------------------------------------------------------------- файл статусів

def date_of(path):
    found = re.search(r"(20\d\d)-(\d\d)-(\d\d)", path.stem)
    try:
        return dt.date(*map(int, found.groups())) if found else None
    except ValueError:
        return None


def find_file(folder, day):
    """(файл статусів для дня або None, причина, зауваження)."""
    paths = [p for p in sorted(folder.glob("*")) if p.suffix.lower() in (".kmz", ".kml")]
    dated = [(date_of(p), p) for p in paths]
    notes = [f"файл {p.name} не використано: у назві немає дати РРРР-ММ-ДД"
             for date, p in dated if not date]
    known = [(date, p) for date, p in dated if date]
    fit = [(date, p) for date, p in known if date <= day]
    if not fit:
        return None, (f"{TOO_EARLY} {min(known)[0]:%d.%m.%Y}" if known else
                      f"немає файлу потрав: покладіть його в {folder} з назвою "
                      f"Potravy_РРРР-ММ-ДД.kmz"), notes
    newest = max(date for date, _ in fit)
    same = [p for date, p in fit if date == newest]
    if len(same) > 1:
        return None, (f"кілька файлів потрав за {newest:%d.%m.%Y}, лишіть один: "
                      + ", ".join(p.name for p in same)), notes
    return same[0], "", notes


def read_statuses(path):
    """Ділянки за категоріями; кільця в UTM 36N. MapError, якщо файл непридатний."""
    try:
        if path.suffix.lower() == ".kmz":
            with zipfile.ZipFile(path) as z:
                texts = [z.read(n) for n in z.namelist() if n.lower().endswith(".kml")]
        else:
            texts = [path.read_bytes()]
        areas, other = {name: [] for name in CATEGORIES}, Counter()
        names = {name.casefold(): name for name in CATEGORIES}
        for text in texts:
            for folder in ElementTree.fromstring(text).iterfind(".//{*}Folder"):
                title = " ".join((folder.findtext("{*}name") or "без назви").split())
                name = names.get(title.casefold())
                for polygon in folder.iterfind("{*}Placemark//{*}Polygon"):
                    if name:
                        areas[name].append(rings_of(polygon))
                    else:
                        other[title] += 1
    except (OSError, ValueError, TypeError, AttributeError, zipfile.BadZipFile,
            ElementTree.ParseError) as exc:
        raise maps.MapError(f"файл {path.name} не прочитано ({exc})") from exc
    if not any(areas.values()):
        raise maps.MapError(f"у файлі {path.name} немає жодної з категорій: {', '.join(CATEGORIES)}")
    notes = [f"у файлі потрав немає ділянок «{name}»" for name, found in areas.items() if not found]
    notes += [f"ділянки «{title}» ({n}) не на карті: такої категорії немає в легенді, "
              "пункти на них пораховано як без статусу" for title, n in other.items()]
    return Statuses(date_of(path), path, areas, notes)


def read_allowed(folder):
    """{номер ПЗ: (дата, джерело)} дозволених окремо; без файлу винятків немає."""
    path, result = folder / ALLOWED, {}
    if not path.exists():
        return result
    try:
        with path.open(encoding="utf-8-sig", newline="") as file:
            for row in csv.DictReader(file, delimiter=";"):
                result[int(row["лінія"]) * 10000 + int(row["пікет"])] = (row["дата"], row["джерело"])
    except (OSError, ValueError, TypeError, KeyError, csv.Error) as exc:
        raise maps.MapError(f"файл {path.name} не прочитано ({exc})") from exc
    return result


def center(ring):
    """(схід, північ, площа в га) кільця."""
    x0, y0 = ring[0]
    parts = [((x1 - x0) * (y2 - y0) - (x2 - x0) * (y1 - y0), x1 + x2 - 2 * x0, y1 + y2 - 2 * y0)
             for (x1, y1), (x2, y2) in zip(ring, ring[1:])]
    double = sum(cross for cross, _, _ in parts) or 1e-9
    return (x0 + sum(c * x for c, x, _ in parts) / (3 * double),
            y0 + sum(c * y for c, _, y in parts) / (3 * double), abs(double) / 2e4)


def with_changes(statuses, folder):
    """Статуси, де ділянки зі списку CHANGED перенесено в іншу категорію."""
    path = folder / CHANGED
    if not path.exists():
        return statuses
    areas, lost, moved = {name: list(found) for name, found in statuses.areas.items()}, [], 0
    try:
        with path.open(encoding="utf-8-sig", newline="") as file:
            for row in csv.DictReader(file, delimiter=";"):
                east, north, size = (float(row[k]) for k in ("схід", "північ", "площа"))
                old, new = areas[row["було"]], areas[row["стало"]]
                same = []
                for rings in old:
                    x, y, area = center(rings[0])
                    if (abs(x - east) < SAME_PLACE and abs(y - north) < SAME_PLACE
                            and abs(area - size) <= SAME_AREA * size):
                        same.append(rings)
                if len(same) != 1:
                    lost.append(row["назва"])
                    continue
                old.remove(same[0])
                new.append(same[0])
                moved += 1
    except (OSError, ValueError, TypeError, KeyError, csv.Error) as exc:
        raise maps.MapError(f"файл {path.name} не прочитано ({exc})") from exc
    notes = [f"статус змінено за списком {CHANGED}: ділянок {moved}"]
    if lost:
        notes.append(f"ділянки зі списку {CHANGED} не знайдено у файлі потрав з колишнім статусом, "
                     f"їх статус не змінено: {', '.join(lost)}")
    return statuses._replace(areas=areas, notes=statuses.notes + notes)


def rings_of(polygon):
    """[зовнішнє кільце, отвір, ...]"""
    rings = [[maps.utm36(*map(float, c.split(",")[:2])) for c in ring.text.split()]
             for side in ("outerBoundaryIs", "innerBoundaryIs")
             for ring in polygon.iterfind(f"{{*}}{side}//{{*}}coordinates")]
    if not rings or any(len(ring) < 3 for ring in rings):
        raise ValueError("ділянка без меж")
    return [ring if ring[0] == ring[-1] else [*ring, ring[0]] for ring in rings]


def inside(x, y, rings):
    result = False
    for ring in rings:
        for (x1, y1), (x2, y2) in zip(ring, ring[1:]):
            if (y1 > y) != (y2 > y) and x < (x2 - x1) * (y - y1) / (y2 - y1) + x1:
                result = not result
    return result


def finder(areas):
    """Функція (x, y) -> категорія або None."""
    cells = defaultdict(list)
    for name in CATEGORIES:
        for rings in areas[name]:
            xs, ys = zip(*rings[0])
            for i in range(int(min(xs) // CELL), int(max(xs) // CELL) + 1):
                for j in range(int(min(ys) // CELL), int(max(ys) // CELL) + 1):
                    cells[i, j].append((name, rings))
    return lambda x, y: next((name for name, rings in cells.get((int(x // CELL), int(y // CELL)), ())
                              if inside(x, y, rings)), None)


# ---------------------------------------------------------------- малювання

def area_mask(size, polygons, place):
    """Маска полігонів з отворами: 255 усередині."""
    from PIL import Image, ImageChops, ImageDraw
    mask = Image.new("L", size)
    for rings in polygons:
        rings = [[place(p) for p in ring] for ring in rings]
        xs, ys = zip(*rings[0])
        left, top = max(int(min(xs)) - 1, 0), max(int(min(ys)) - 1, 0)
        right, low = min(int(max(xs)) + 2, size[0]), min(int(max(ys)) + 2, size[1])
        if left >= right or top >= low:
            continue
        one = Image.new("L", (right - left, low - top))
        draw = ImageDraw.Draw(one)
        for i, ring in enumerate(rings):
            draw.polygon([(x - left, y - top) for x, y in ring], fill=0 if i else 255)
        mask.paste(ImageChops.lighter(mask.crop((left, top, right, low)), one), (left, top))
    return mask


def put(image, style, points, place):
    stamp = maps.dot(style)
    for point in points:
        x, y = place(point)
        image.paste(stamp, (round(x - stamp.width / 2), round(y - stamp.height / 2)), stamp)


def not_allowed(style, group):
    """Значок пункту, де працювати не дозволено."""
    return Style(CLOSED_COLOR[group], style.diameter + 2 + (group == "E"), style.shape)


def spread_text(counts):
    """«разом (категорія кількість, ...)» для журналу."""
    parts = [f"{name or 'немає статусу'} {counts[name]}" for name in (*CATEGORIES, None) if counts[name]]
    return f"{sum(counts.values())}" + (f" ({', '.join(parts)})" if parts else "")


def permit_map(statuses, planned, live, dropped, laid, shots, allowed, maps_folder, day, target):
    """Карта потрав у файл target. planned: активні ПЗ проєкту {номер: пункт};
    laid: номери ПП з нодами цього дня; shots: номери відпрацьованих ПЗ за проєкт;
    allowed: ПЗ, дозволені окремо, з read_allowed.

    Повертає рядки для журналу.
    """
    if not maps.has_pillow():
        raise maps.MapError("не встановлено бібліотеку Pillow, програма пропонує її під час запуску")
    from PIL import ImageChops, ImageDraw
    points = {"R": [p[:2] for p in live.values()], "E": [], "S": []}
    done = {"R": {p[:2] for n, p in live.items() if n in laid}, "E": set(), "S": set()}
    for n, p in planned.items():
        group = maps.group_of("SPs", p.code)
        points[group].append((p.x, p.y))
        if n in shots:
            done[group].add((p.x, p.y))
    category = finder(statuses.areas)
    counts, closed, ready = {}, {}, {}
    for group, found in points.items():
        names = [category(*p) for p in found]
        counts[group] = Counter(names)
        ready[group] = Counter(name for p, name in zip(found, names) if p in done[group])
        stop = CLOSED_RECEIVERS if group == "R" else CLOSED_SOURCES
        closed[group] = [p for p, name in zip(found, names) if name in stop]
    by_status = {p for g in ("E", "S") for p in closed[g]}
    opened = {n: (p.x, p.y) for n, p in planned.items() if n in allowed}
    fine = set(opened.values())
    for group in ("E", "S"):
        closed[group] = [p for p in closed[group] if p not in fine]

    zones, notes = maps.read_zones(maps_folder / "00_Zones")
    contour = {"01_Contour": zones.get("01_Contour", [])}
    west, north, step = frame = maps.view(
        [p[:2] for p in (*live.values(), *dropped.values())]
        + [p for rings in contour["01_Contour"] for p in rings[0]], SIZE)

    def place(p):
        return (p[0] - west) / step, (north - p[1]) / step

    image = maps.background(maps.basemap(maps_folder), *frame, SIZE)
    # у межах зон ділянки не зафарбовано, щоб зона мала той самий колір, що на інших картах
    outside = ImageChops.invert(area_mask(
        image.size, [p for name in ("03_Buffer", "02_Protected") for p in zones.get(name, ())], place))
    for name in reversed(CATEGORIES):
        mask = ImageChops.multiply(area_mask(image.size, statuses.areas[name], place), outside)
        image.paste(CATEGORIES[name].color, mask=mask.point(lambda v: round(v * FILL)))
    image = maps.zone_fill(image, zones, place)      # зони як на інших картах
    for style, chosen in ((RECEIVER, lambda p: p not in done["R"]), (LAID, lambda p: p in done["R"])):
        put(image, style, filter(chosen, points["R"]), place)
        put(image, not_allowed(style, "R"), filter(chosen, closed["R"]), place)
    draw = ImageDraw.Draw(image)             # контур поверх ПП, але під ПЗ; номери ліній поверх усього
    for color, width in ((WHITE, CONTOUR.width + 6), (CONTOUR.line, CONTOUR.width)):
        for ring in (ring for rings in contour["01_Contour"] for ring in rings):
            draw.line([place(p) for p in ring], fill=color, width=width, joint="curve")
    for group, style in SOURCES.items():
        put(image, style, points[group], place)
    for group, style in SOURCES.items():
        put(image, not_allowed(style, group), [p for p in closed[group] if p not in done[group]], place)
    for group, style in SHOT.items():        # відпрацьовані зверху, щоб не губилися
        put(image, style, done[group], place)
    look = maps.KINDS["SPs"]
    maps.line_labels(draw, {n: (p.x, p.y) for n, p in planned.items()}, look.every, look.color, place)

    big, small = maps.font(44, bold=True), maps.font(32)
    text = "Карта потрав / Land Access Status"
    second = f"{maps.PLACE}, статуси на {statuses.date:%d.%m.%Y}, роботи на {day:%d.%m.%Y}"
    maps.panel(draw, (0, 0, max(big.getlength(text), small.getlength(second)) + 60, 124))
    draw.text((30, 42), text, font=big, fill=BLACK, anchor="lm")
    draw.text((30, 92), second, font=small, fill=BLACK, anchor="lm")
    maps.north_arrow(draw)
    maps.scale_bar(draw, step)
    draw.rectangle((0, 0, SIZE[0] - 1, SIZE[1] - 1), outline=BLACK, width=3)
    recorded = sum(p in done[g] for g in ("E", "S") for p in closed[g])
    image = with_legend(image, points, counts, ready, closed, recorded, zones)
    target.parent.mkdir(parents=True, exist_ok=True)
    image.save(target, "JPEG", quality=maps.QUALITY, subsampling=0, dpi=(300, 300))
    if allowed:
        useful = sum(p in by_status for p in opened.values())
        notes.append(f"ПЗ, дозволені окремо ({ALLOWED}): {len(allowed)}, з них {useful} на ділянках, "
                     f"де працювати не дозволено, {len(allowed) - len(opened)} немає серед активних у проєкті")
    return notes + statuses.notes + [
        f"статуси на {statuses.date:%d.%m.%Y}, файл {statuses.path.name}",
        f"ПЗ, де працювати не дозволено: вибухових {len(closed['E'])}, вібраційних {len(closed['S'])}; "
        f"ПП, де не дозволено: {len(closed['R'])}",
        "розмотано ПП: " + spread_text(ready["R"]),
        "відпрацьовано ПЗ: " + spread_text(ready["E"] + ready["S"])]


def with_legend(image, points, counts, ready, closed, recorded, zones):
    """Додає під карту таблицю статусів ліворуч і умовні знаки праворуч."""
    from PIL import Image, ImageDraw
    face, bold, small = maps.font(38), maps.font(38, bold=True), maps.font(32)
    side, height = 2250, maps.LEGEND
    rows = [("Усього", "Total", None),
            *((name, c.english, c.color) for name, c in CATEGORIES.items()),
            ("Немає статусу", "No status", None)]
    row = min(56, (height - 88) // (len(rows) + 1))
    gap = (height - 40 - row * (len(rows) + 1)) // 2
    whole = Image.new("RGB", (SIZE[0], SIZE[1] + height), WHITE)
    whole.paste(image, (0, 0))
    draw = ImageDraw.Draw(whole)
    draw.rectangle((0, SIZE[1], SIZE[0] - 1, SIZE[1] + height - 1), outline=BLACK, width=3)
    draw.line((side, SIZE[1], side, SIZE[1] + height), fill=BLACK, width=3)

    def sign(style, scale, x, y):
        stamp = maps.dot(style, scale)
        whole.paste(stamp, (x - stamp.width // 2, y - stamp.height // 2), stamp)

    def write(x, y, text, font, color=BLACK):
        draw.text((x, y), text, font=font, fill=color, anchor="lm")

    top, gray = SIZE[1] + gap + row // 2 + 40, (90, 90, 90)
    columns = ((("R",), points, counts, "ПП", "Receivers", 850),
               (("R",), None, ready, "Розмотано ПП", "Laid out", 1145),
               (("E",), points, counts, "ПЗ вибухові", "Explosive", 1412),
               (("S",), points, counts, "ПЗ вібраційні", "Vibro", 1675),
               (("E", "S"), None, ready, "Відпрац. ПЗ", "Recorded", 1990))
    for groups, whole_set, _, text, second, x in columns:
        for j, group in enumerate(groups):
            style = {"R": RECEIVER, **SOURCES}[group] if whole_set else {"R": LAID, **SHOT}[group]
            sign(style, 2.6 if whole_set else 30 / style.diameter, x - 28 - 36 * j, top - 42 + 18)
        write(x, top - 42, text, small)
        write(x, top - 4, second, small, gray)
    for i, (name, english, color) in enumerate(rows):
        y = top + (i + 1) * row
        if i % 2 == 0:
            draw.rectangle((4, y - row // 2, side - 3, y + row // 2), fill=(240, 243, 248))
        if color:
            draw.rectangle((36, y - 16, 112, y + 16),
                           fill=tuple(255 - (255 - c) * SIGN_FILL // 100 for c in color))
        x = 136 if i else 36
        write(x, y, name, bold)
        write(x + bold.getlength(name + " "), y, "/ " + english, small, gray)
    for groups, whole_set, source, _, _, x in columns:
        parts = [sum(source[g][name] for g in groups) for name in (*CATEGORIES, None)]
        total = sum(parts)
        shares = maps.percents(parts, total)[1] if total else ["0%"] * len(parts)
        cells = [maps.grouped(total)] + [maps.grouped(n) + (f" ({share})" if whole_set else "")
                                         for n, share in zip(parts, shares)]
        for i, text in enumerate(cells, 1):
            write(x, top + i * row, text, bold)

    middle, left, y = side + 80, side + 148, SIZE[1] + 24 + 31
    if zones.get("01_Contour"):
        maps.contour_sign(draw, CONTOUR, zones["01_Contour"], middle, y)
        write(left, y, maps.ZONES["01_Contour"].text, face)
    for name in ("02_Protected", "03_Buffer"):
        y += 62
        if zones.get(name):
            zone = maps.ZONES[name]
            half = maps.ZONE_SIGN[0] // 2, maps.ZONE_SIGN[1] // 2
            draw.rectangle((middle - half[0], y - half[1], middle + half[0], y + half[1]),
                           fill=tuple(255 - (255 - c) * zone.sign // 100 for c in zone.line))
            write(left, y, zone.text, face)
    y += 70
    for group, x in (("E", middle - 24), ("S", middle + 24)):
        sign(not_allowed(SOURCES[group], group), 2.6, x, y)
    explosive, vibro = len(closed["E"]), len(closed["S"])
    write(left, y, f"ПЗ, де працювати не дозволено: {maps.grouped(explosive + vibro)}", face)
    write(left, y + 46, f"Not permitted: вибухові {maps.grouped(explosive)}, "
                        f"вібраційні {maps.grouped(vibro)}", small, gray)
    write(left, y + 86, f"з них відпрацьовано / Recorded: {maps.grouped(recorded)}", small, gray)
    y += 138
    with_node = sum(ready["R"][name] for name in CLOSED_RECEIVERS)
    for style, text, number in (
            (LAID, "нод встановлено / Node laid", with_node),
            (RECEIVER, "нод не встановлено / No node", len(closed["R"]) - with_node)):
        sign(not_allowed(style, "R"), 2.6, middle, y)
        write(left, y, f"ПП не дозволено, {text}: {maps.grouped(number)}", small)
        y += 46
    return whole
