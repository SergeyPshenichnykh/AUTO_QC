# -*- coding: utf-8 -*-
"""Погода за добу з метеостанцій: значення, періоди дощу й рисунок для щоденного звіту.

Правила (звірено з дейліками за 23 і 24.12.2026):
  0. Усе рахуємо лише за станціями, які стоять в межах площі робіт
     і активної розстановки дня (координати з ecowitt.net) і мають дані.
  1. Температура: найменша і найбільша серед станцій.
  2. Вітер і пориви окремо: швидкість вітру середня по станціях (найменша, середня й найбільша за добу),
     пориви за крайніми значеннями окремих станцій. Для місячного звіту: від найменшої швидкості до
     найсильнішого пориву серед станцій.
  3. Опади: найбільша сума за добу серед станцій; періоди дощу з тієї самої станції.
  4. На рисунку швидкість вітру середня по станціях, а пориви окремою лінією кожної станції, бо допуск
     за ТЗ стосується поривів і досить однієї станції, щоб зупинитися. Дощ зі станції з правила 3.
Записи беремо з ecowitt.net (ecowitt.py). Файли all_*.xlsx від сейсмостанції запасні: станцію беремо
з файлу, якщо сайт її не віддав або у файлі записів більше.
"""
import datetime as dt
import math
import re
from collections import namedtuple

import ecowitt
import maps
import permits
import xlsx

FILE = re.compile(r"all_(.+?)\(\d+-\d+\)\.xlsx$", re.I)         # all_Station(202612240000-202612242359).xlsx
NAMES = {"temperature": "Temperature(", "speed": "Wind Speed(", "gust": "Wind Gust(",
         "rate": "Rain Rate(", "rain": "Daily("}
STEP = 5                                    # хвилин між записами станції
# станція в активній розстановці, якщо її ПП не далі, м: «плюс мінус», бо координати на сайті приблизні
NEAR = 1000
SCALE = 3                                   # рисунок утричі докладніший за місце в дейліку
# minutes: час записів; решта: {графа: [число або None]}
Station = namedtuple("Station", "name minutes values")
# rain: сума за добу, мм; periods: [(початок, кінець)] у хвилинах, зі станції wet; ends: останній запис,
# хвилин; mean: середнє для рисунка (Station); stations: враховані станції; inside: чи лише за станціями
# активної розстановки
Weather = namedtuple("Weather", "low high calm gust rain periods wet ends mean stations inside")
# кольори поривів, по одному на станцію
GUSTS = ("#e00000", "#0a8a2a", "#7a1fc0", "#ff8c00", "#1a1a1a", "#c2187a", "#8a5a00", "#1f3fbf")
WIND_PART = 0.68                            # частка висоти рисунка під вітер, решта під дощ


def read(path, day):
    """Station за один день."""
    rows = next(iter(xlsx.read(path).values()))
    head = next((r for r in rows if any(str(v).startswith("Wind Gust(") for v in r.values())), None)
    if head is None:
        raise ValueError(f"{path.name}: немає графи Wind Gust")
    at = {}
    for key, title in NAMES.items():        # перша така графа: зовнішня температура стоїть перед кімнатною
        at[key] = min((c for c, v in head.items() if str(v).startswith(title)), default=None)
        if at[key] is None:
            raise ValueError(f"{path.name}: немає графи {title[:-1]}")
    minutes, values = [], {key: [] for key in NAMES}
    for row in rows:
        when = re.match(rf"{day.isoformat()} (\d\d):(\d\d)", str(row.get(0, "")))
        if when:
            minutes.append(int(when[1]) * 60 + int(when[2]))
            for key, column in at.items():
                value = row.get(column)
                values[key].append(value if isinstance(value, float) else None)
    return Station(FILE.search(path.name)[1], minutes, values)


def rain_periods(station):
    """Від останнього сухого запису перед дощем до першого сухого після; сухі до 5 хв не рахуємо."""
    found = []
    for minute, rate in zip(station.minutes, station.values["rate"]):
        if rate:
            start, end = max(0, minute - STEP), min(24 * 60, minute + STEP)
            if found and start - found[-1][1] <= STEP:
                found[-1][1] = end
            else:
                found.append([start, end])
    return [tuple(p) for p in found]


def clock(minute):
    return f"{minute // 60:02d}:{minute % 60:02d}"


def extreme(station, key, pick):
    return pick(v for v in station.values[key] if v is not None)


def about(station, origin):
    """Рядок звіту: звідки станція, за який проміжок і що показала."""
    line = (f"  {station.name}: {origin}, {clock(station.minutes[0])}-{clock(station.minutes[-1])}, "
            f"записів {len(station.minutes)}, температура {extreme(station, 'temperature', min):.1f} до "
            f"{extreme(station, 'temperature', max):.1f} °C, вітер {extreme(station, 'speed', min):.1f}-"
            f"{extreme(station, 'gust', max):.1f} м/с, опади {extreme(station, 'rain', max):.1f} мм")
    return line.replace(".", ",").replace("ecowitt,net", "ecowitt.net")


def differs(site, file):
    """Скільки спільних за часом записів сайту й файлу не збігаються (допуск 0,15 на округлення)."""
    rows = {m: i for i, m in enumerate(file.minutes)}
    pairs = [(i, rows[m]) for i, m in enumerate(site.minutes) if m in rows]
    return len(pairs), sum(any(None not in (a := site.values[k][i], b := file.values[k][j]) and abs(a - b) > 0.15
                               for k in NAMES) for i, j in pairs)


def average(stations):
    """Station із середніми за кожний запис. Опади накопичуються, тож без запису беремо попередній."""
    minutes = sorted(set().union(*(s.minutes for s in stations)))
    values = {}
    for key in NAMES:
        known, last = [dict(zip(s.minutes, s.values[key])) for s in stations], [None] * len(stations)
        values[key] = []
        for minute in minutes:
            now = [k.get(minute) for k in known]
            if key == "rain":
                now = last = [old if new is None else new for old, new in zip(last, now)]
            now = [v for v in now if v is not None]
            values[key].append(sum(now) / len(now) if now else None)
    return Station("", minutes, values)


def chosen(stations, spots, active, contour):
    """(станції в межах площі й біля активної розстановки, [рядки для звіту]).

    spots: {назва: (широта, довгота)}; active: [(x, y)] ПП активної розстановки або None;
    contour: полігони площі робіт або порожньо. Чого немає, за тим не відбираємо.
    """
    if not spots:
        return stations, ["УВАГА, погоду взято по всіх станціях з даними: де вони стоять, невідомо"]
    found, away = [], []
    for station in stations:
        at = spots.get(ecowitt.plain(station.name))
        if not at:
            away.append(f"{station.name} (немає координат)")
            continue
        spot = maps.utm36(at[1], at[0])
        gap = min(math.dist(spot, point) for point in active) if active else 0
        if contour and not any(permits.inside(*spot, rings) for rings in contour):
            away.append(f"{station.name} (поза площею)")
        elif gap > NEAR:
            away.append(f"{station.name} ({gap / 1000:.1f} км від активної розстановки)".replace(".", ","))
        else:
            found.append(station)
    notes = [f"враховано станцій {len(found)}: {', '.join(s.name for s in found)}" if found else ""]
    notes.append(f"не враховано: {', '.join(away)}" if away else "")
    if not contour:
        notes.append("УВАГА, немає контуру площі: станції відібрано лише за активною розстановкою")
    if not active:
        notes.append("УВАГА, активну розстановку не визначено: станції відібрано лише за контуром площі")
    return found, [n for n in notes if n]


def day_weather(folder, day, config=None, active=None, contour=None):
    """(Weather або None, [рядки для звіту]) за добу. folder: папка станції за день або None;
    config: налаштування з ключами ecowitt.net або None, якщо сайт не потрібен;
    active: [(x, y)] ПП активної розстановки або None, якщо її не визначено; contour: полігони площі."""
    files, site, spots, notes = {}, {}, {}, []
    if config is not None:
        try:
            found, spots, notes = ecowitt.fetch(day, config)
            site = {ecowitt.plain(name): Station(name, minutes, values) for name, minutes, values in found}
        except Exception as exc:            # погода з файлів має лишитися
            notes = [f"УВАГА, ecowitt.net: {type(exc).__name__}"]
    for path in sorted(p for p in folder.rglob("all_*.xlsx") if FILE.search(p.name)) if folder else ():
        try:
            station = read(path, day)
        except Exception as exc:            # один пошкоджений файл не зупиняє решту
            notes.append(f"УВАГА, метеостанцію не прочитано: {path.name} ({exc})")
            continue
        files[ecowitt.plain(station.name)] = station
    stations, lines = [], []
    for name in sorted(site.keys() | files.keys()):
        choice = [(s, origin) for s, origin in ((site.get(name), "ecowitt.net"), (files.get(name), "файл"))
                  if s and all(any(v is not None for v in s.values[k]) for k in NAMES)]
        if not choice:
            notes.append(f"УВАГА, метеостанцію {(site.get(name) or files[name]).name} не враховано: "
                         "немає температури, вітру або опадів")
            continue
        station, origin = max(choice, key=lambda c: len(c[0].minutes))     # порівну: перший, тобто сайт
        stations.append(station)
        lines.append(about(station, origin))
        if len(choice) == 2:
            common, wrong = differs(choice[0][0], choice[1][0])
            if wrong or not common:
                notes.append(f"УВАГА, {station.name}: записи ecowitt.net і файлу не збігаються, "
                             f"{wrong} з {common} спільних за часом")
    if not stations:
        return None, notes + [f"УВАГА, погоду не внесено: немає даних метеостанцій за {day:%d.%m.%Y}"]
    notes.append(f"метеостанцій: {len(stations)}")
    notes += lines
    stations, said = chosen(stations, spots, active, contour)
    notes += said
    if not stations:
        return None, notes + ["УВАГА, погоду не внесено: жодної станції з даними в межах площі й активної розстановки"]

    def among(key, pick):
        return pick(v for s in stations for v in s.values[key] if v is not None)

    def most(key):
        return max(stations, key=lambda s: max(v for v in s.values[key] if v is not None))
    wet = most("rain")
    coldest, warmest = (pick(stations, key=lambda s: extreme(s, "temperature", pick)) for pick in (min, max))
    notes.append(f"взято: найнижча температура {coldest.name}, найвища {warmest.name}, "
                 f"порив {most('gust').name}, опади {wet.name if among('rain', max) else 'не було'}")
    return Weather(among("temperature", min), among("temperature", max), among("speed", min),
                   among("gust", max), among("rain", max), rain_periods(wet), wet,
                   min(s.minutes[-1] for s in stations), average(stations), stations, bool(active and spots)), notes


def whole(value):
    """Звичайне округлення до цілого: 2,5 -> 3."""
    return math.floor(value + 0.5)


# ---------------------------------------------------------------- рисунок

def axis(top):
    """(крок сітки, верх осі) для значень до top."""
    step = next(s for s in (0.2, 0.5, 1, 2, 5, 10, 20, 50, 100) if top / s <= 6)
    return step, max(top, step)


def panel(draw, box, title, unit, top):
    """Рамка графіка зі своєю шкалою 00:00-24:00. Повертає функцію (хвилина, значення) -> точка."""
    left, upper, right, lower = box
    small, bold = maps.font(9 * SCALE), maps.font(10 * SCALE, True)

    def place(minute, value):
        return (left + (right - left) * minute / 1440, lower - (lower - upper) * value / limit)
    step, limit = axis(top)
    draw.text(((left + right) / 2, upper - 4 * SCALE), title, "black", bold, "ms")
    for i in range(int(limit / step + 1e-9) + 1):
        y = place(0, i * step)[1]
        draw.line((left, y, right, y), "#dddddd", SCALE // 2)
        draw.text((left - 5 * SCALE, y), f"{i * step:g}".replace(".", ","), "black", small, "rm")
    for hour in range(25):
        x = place(hour * 60, 0)[0]
        if hour % 3 == 0:
            draw.line((x, upper, x, lower), "#dddddd", SCALE // 2)
            draw.text((x, lower + 6 * SCALE), f"{hour:02d}:00", "black", small, "mt")
        draw.line((x, lower, x, lower + (4 if hour % 3 == 0 else 2) * SCALE), "black", SCALE // 2)
    draw.text((left - 5 * SCALE, upper - 4 * SCALE), unit, "black", small, "rs")
    return place


def curve(station, key, place):
    return [place(m, v) for m, v in zip(station.minutes, station.values[key]) if v is not None]


def speeds(weather):
    """(вітер найменший, середній, найбільший; порив найменший, найбільший), м/с: ті самі числа, що на рисунку.

    Вітер за середнім по станціях, пориви за крайніми значеннями окремих станцій.
    """
    wind = [v for v in weather.mean.values["speed"] if v is not None]
    return (min(wind), sum(wind) / len(wind), max(wind), min(extreme(s, "gust", min) for s in weather.stations),
            weather.gust)


def picture(weather, day, size):
    """Рисунок size пікселів дейліка: угорі вітер і пориви кожної станції, внизу нижчий графік дощу."""
    from PIL import Image, ImageDraw
    wide, high = (round(n * SCALE) for n in size)
    image = Image.new("RGB", (wide, high), "white")
    draw = ImageDraw.Draw(image)
    left, right, middle = 44 * SCALE, wide - 26 * SCALE, round(high * WIND_PART)
    where = f"метеостанції {'активної розстановки' if weather.inside else 'площі'}"
    top = (left, 56 * SCALE, right, middle - 20 * SCALE)
    low = (left, middle + 22 * SCALE, right, high - 20 * SCALE)
    small, bold = maps.font(9 * SCALE), maps.font(10 * SCALE, True)

    def number(value):
        return f"{value:.1f}".replace(".", ",")

    def key(x, y, text, color, thick):
        """Рядок легенди від x. Повертає, де він скінчився."""
        draw.line((x, y, x + 18 * SCALE, y), color, round(thick * SCALE))
        draw.text((x + 22 * SCALE, y), text, "black", small, "lm")
        return x + 22 * SCALE + draw.textlength(text, small) + 12 * SCALE

    place = panel(draw, top, "", "м/с", weather.gust * 1.1 or 1)
    draw.text(((left + right) / 2, 13 * SCALE), f"Швидкість вітру та поривів / Wind and gust speed, {day:%d.%m.%Y}, {where}",
              "black", bold, "ms")
    line = curve(weather.mean, "speed", place)
    draw.polygon([(line[0][0], top[3]), *line, (line[-1][0], top[3])], "#a9dcf0")
    draw.line(line, "#3a9fc4", round(1.2 * SCALE), "curve")
    speed = number(extreme(weather.mean, "speed", max))
    x = key(left, 24 * SCALE, f"Швидкість вітру, середня по станціях / Mean wind speed, max {speed}", "#7cc6e2", 7)
    x = left
    draw.text((x, 38 * SCALE), "Пориви / Gusts, max:", "black", small, "lm")
    x += draw.textlength("Пориви / Gusts, max:", small) + 8 * SCALE
    strongest = sorted(weather.stations, key=lambda s: extreme(s, "gust", max))
    colors = dict(zip((s.name for s in reversed(strongest)), GUSTS * len(strongest)))
    for station in strongest:               # найсильніші пориви зверху
        draw.line(curve(station, "gust", place), colors[station.name], round(1.2 * SCALE), "curve")
    start = x
    for points in (9, 8, 7):                # багато станцій: дрібніший підпис, щоб рядок умістився
        small = maps.font(points * SCALE)
        if start + sum(34 * SCALE + draw.textlength(f"{s.name} 00,0", small) for s in strongest) < right:
            break
    for station in reversed(strongest):
        x = key(x, 38 * SCALE, f"{station.name} {number(extreme(station, 'gust', max))}", colors[station.name], 2)

    small = maps.font(9 * SCALE)
    source = f", метеостанція {weather.wet.name}" if weather.rain else ""
    place = panel(draw, low, f"Дощ від початку доби / Rainfall, {number(weather.rain)} мм{source}", "мм",
                  weather.rain * 1.1 or 1)
    line = curve(weather.wet, "rain", place)
    draw.polygon([(line[0][0], low[3]), *line, (line[-1][0], low[3])], "#dde7ee")
    draw.line(line, "#1f5f8b", round(1.6 * SCALE), "curve")
    for box in (top, low):
        draw.rectangle(box, outline="black", width=SCALE // 2)
    return image
