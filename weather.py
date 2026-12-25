# -*- coding: utf-8 -*-
"""Погода за добу з метеостанцій: значення, періоди дощу й рисунок для щоденного звіту.

Правила (звірено з дейліками за 23 і 24.12.2026):
  1. Температура: найменша і найбільша серед усіх станцій.
  2. Вітер: від найменшої швидкості до найсильнішого пориву серед усіх станцій.
  3. Опади: найбільша сума за добу серед станцій; періоди дощу з тієї самої станції.
  4. На рисунку вітер зі станції з найсильнішим поривом, дощ зі станції з найбільшими опадами.
"""
import datetime as dt
import math
import re
from collections import namedtuple

import maps
import xlsx

FILE = re.compile(r"all_(.+?)\(\d+-\d+\)\.xlsx$", re.I)         # all_Station(202612240000-202612242359).xlsx
NAMES = {"temperature": "Temperature(", "speed": "Wind Speed(", "gust": "Wind Gust(",
         "rate": "Rain Rate(", "rain": "Daily("}
STEP = 5                                    # хвилин між записами станції
SCALE = 3                                   # рисунок утричі докладніший за місце в дейліку
# minutes: час записів; решта: {графа: [число або None]}
Station = namedtuple("Station", "name minutes values")
# rain: сума за добу, мм; periods: [(початок, кінець)] у хвилинах; ends: останній запис, хвилин
Weather = namedtuple("Weather", "low high calm gust rain periods windy wet ends")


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


def day_weather(folder, day):
    """(Weather або None, [зауваження]) за файлами метеостанцій у папці дня."""
    stations, notes = [], []
    for path in sorted(p for p in folder.rglob("all_*.xlsx") if FILE.search(p.name)):
        try:
            station = read(path, day)
        except Exception as exc:            # один пошкоджений файл не зупиняє решту
            notes.append(f"УВАГА, метеостанцію не прочитано: {path.name} ({exc})")
            continue
        if all(any(v is not None for v in station.values[k]) for k in NAMES):
            stations.append(station)
    if not stations:
        return None, notes + [f"УВАГА, погоду не внесено: немає файлів метеостанцій за {day:%d.%m.%Y}"]

    def among(key, pick):
        return pick(v for s in stations for v in s.values[key] if v is not None)

    def most(key):
        return max(stations, key=lambda s: max(v for v in s.values[key] if v is not None))
    wet = most("rain")
    return Weather(among("temperature", min), among("temperature", max), among("speed", min),
                   among("gust", max), among("rain", max), rain_periods(wet), most("gust"), wet,
                   min(s.minutes[-1] for s in stations)), notes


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


def picture(weather, day, size):
    """Рисунок size пікселів дейліка: вітер угорі, дощ унизу."""
    from PIL import Image, ImageDraw
    wide, high = (round(n * SCALE) for n in size)
    image = Image.new("RGB", (wide, high), "white")
    draw = ImageDraw.Draw(image)
    left, right, half = 44 * SCALE, wide - 26 * SCALE, high // 2
    windy, wet = weather.windy, weather.wet
    boxes = [(left, up + 22 * SCALE, right, up + half - 20 * SCALE) for up in (0, half)]

    place = panel(draw, boxes[0], f"Вітер / Wind, {day:%d.%m.%Y}, метеостанція {windy.name}", "м/с",
                  weather.gust * 1.35 or 1)
    line = curve(windy, "speed", place)
    draw.polygon([(line[0][0], boxes[0][3]), *line, (line[-1][0], boxes[0][3])], "#5bc0de")
    draw.line(curve(windy, "gust", place), "#e00000", round(1.4 * SCALE), "curve")
    small = maps.font(9 * SCALE)
    x, y = right - 8 * SCALE, boxes[0][1] + 10 * SCALE
    for text, color, thick in ((f"Пориви / Gust, max {weather.gust:.1f}".replace(".", ","), "#e00000", 2),
                               ("Швидкість / Wind speed", "#5bc0de", 7)):
        draw.text((x, y), text, "black", small, "rm")
        x -= draw.textlength(text, small) + 6 * SCALE
        draw.line((x - 22 * SCALE, y, x, y), color, thick * SCALE)
        x -= 38 * SCALE

    amount = f"{weather.rain:.1f}".replace(".", ",")
    place = panel(draw, boxes[1], f"Дощ від початку доби / Rainfall, метеостанція {wet.name}, {amount} мм",
                  "мм", weather.rain * 1.1 or 1)
    line = curve(wet, "rain", place)
    draw.polygon([(line[0][0], boxes[1][3]), *line, (line[-1][0], boxes[1][3])], "#dde7ee")
    draw.line(line, "#1f5f8b", round(1.6 * SCALE), "curve")
    for box in boxes:
        draw.rectangle(box, outline="black", width=SCALE // 2)
    return image
