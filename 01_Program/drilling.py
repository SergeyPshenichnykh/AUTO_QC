# -*- coding: utf-8 -*-
"""Файл бурового загону Drill*.xlsx: які вибухові ПЗ і коли пробурено.

Правила:
  1. Таблиця на аркуші Drill, рядок на свердловини одного ПЗ, дні йдуть поспіль.
  2. Дата стоїть лише в першому й останньому рядку дня; рядки між ними того самого дня.
  3. Є примітка - ПЗ недобурений: через обводнення його добурюють під час відпрацювання й
     заряджають з-під шнека. Немає примітки - пробурено повністю. Примітка на зразок «6х1.5»
     каже, скільки свердловин і на яку глибину пробурено насправді.
  4. Файл накопичувальний: у ньому все буріння від початку проєкту.
  5. Координат свердловин буровики не міряють: у файлі стоять координати топозагону з аркуша
     Coordinates. Тому перевіряємо, чи вони не застаріли і чи не перекоординовано ПЗ після буріння.
"""
import datetime as dt
import math
import re
from collections import namedtuple

import mesa
import topo
import xlsx

SHEET = "Drill"
NEEDED = ("L&P", "X", "Y", "Date", "Comment")
TYPES = ("E1", "E2")                 # E1 4х4 м, E2 6х3 м
SAME = 0.05                          # м: ближче вважаємо тими самими координатами
SIZE = re.compile(r"(\d+)\s*[хx×*]\s*(\d+(?:[.,]\d+)?)\s*(?:м|m)?\.?", re.I)

# group: E1 або E2; comment: примітка бурового загону; full: чи пробурено повністю;
# size: фактичний розмір для легенди, (українською, англійською)
Hole = namedtuple("Hole", "number x y group comment full size")


# old: дата координат топозагону, які стоять у файлі буріння, або None; new: дата теперішніх;
# away: відстань між координатами, м; before, now: (x, y)
Shift = namedtuple("Shift", "number day old new away before now")


# прочитаний файл: назва, його дата, дні з read, незвичні примітки
Known = namedtuple("Known", "name dated days notes")


def is_report(name):
    """Чи це файл бурового загону; назву пишуть і Drilling, і Drillind."""
    name = name.rsplit("/", 1)[-1].lower()
    return name.endswith(".xlsx") and not name.startswith("~$") and ("drill" in name or "бур" in name)


def actual_size(comment):
    """Свердловини й глибина з примітки; незрозуміла примітка лишається як є."""
    size = SIZE.fullmatch(comment)
    if not size:
        return comment, comment
    holes, depth = int(size[1]), f"{float(size[2].replace(',', '.')):g}"
    return f"{holes} св. по {depth.replace('.', ',')} м", f"{holes} holes × {depth} m"


def read(path):
    """({день: {номер ПЗ: Hole}}, критичні помилки, записи до відома)."""
    rows = xlsx.read(path).get(SHEET)
    if rows is None:
        return {}, [f"{path.name}: немає аркуша {SHEET}"], []
    names = None
    days, errors, seen, odd = {}, [], set(), {}
    day, first, last = None, 0, 0            # відкритий день, його перший ПЗ, рядок останньої дати
    latest = None
    for at, row in enumerate(rows, 1):
        if names is None:
            found = {str(v).strip(): k for k, v in row.items()}
            if "L&P" in found:
                if lost := [n for n in NEEDED if n not in found]:
                    return {}, [f"{path.name}: немає граф {', '.join(lost)}"], []
                names = found
            continue
        number = topo.whole_number(row.get(names["L&P"]))
        if not number:
            if any(v not in (None, "") for v in row.values()):
                errors.append(f"{path.name}: не прочитано рядок «{' | '.join(str(v) for v in row.values())}»")
            continue
        when = xlsx.as_date(row.get(names["Date"]))
        closes = False
        if when:
            if day and when == day:
                closes = True
            else:
                if day and last != at - 1:   # день відкрито, а кінця немає
                    errors.append(f"{path.name}: у дня {day:%d.%m.%Y} (з ПЗ {mesa.label(first)}) немає дати "
                                  "в останньому рядку, межа дня непевна")
                day, first = when, number
                if latest and when <= latest:
                    errors.append(f"{path.name}: дата {when:%d.%m.%Y} біля ПЗ {mesa.label(number)} не за порядком")
            last, latest = at, when
        belongs = day or latest
        if not day:
            errors.append(f"{path.name}: ПЗ {mesa.label(number)} без дати"
                          + (f", враховано за {latest:%d.%m.%Y}" if latest else ", не враховано"))
        # тип стоїть у графі праворуч від дати, примітка в графі Comment
        group = str(row.get(names["Date"] + 1) or "").strip().upper().replace("Е", "E")[:2]
        x, y = row.get(names["X"]), row.get(names["Y"])
        if group not in TYPES or not isinstance(x, float) or not isinstance(y, float):
            errors.append(f"{path.name}: ПЗ {mesa.label(number)} без типу E1/E2 або координат")
        elif number in seen:
            errors.append(f"{path.name}: ПЗ {mesa.label(number)} записано двічі, враховано перший запис")
        elif belongs:
            comment = str(row.get(names["Comment"]) or "").strip()
            if comment and not SIZE.fullmatch(comment):
                odd.setdefault(comment, []).append(number)
            days.setdefault(belongs, {})[number] = Hole(number, x, y, group, comment, not comment,
                                                 actual_size(comment))
            seen.add(number)
        if closes:
            day = None
    if names is None:
        errors.append(f"{path.name}: немає таблиці з графою L&P")
    return days, errors, [f"незвична примітка «{text}», ПЗ враховано як недобурені: {len(numbers)}: "
                          + ", ".join(map(mesa.label, numbers[:10])) for text, numbers in odd.items()]


def positions(root, day):
    """{номер ПЗ: [(дата, (x, y))]}: коли топозагін давав ПЗ нові координати, до дня day включно."""
    found = {}
    for folder in sorted(root.glob("20??-??-??")):
        try:
            date = dt.date.fromisoformat(folder.name)
        except ValueError:
            continue
        if date > day:
            break
        files, points = topo.find_files(folder)[0], {}
        for kind in ("all", "day"):
            if path := files.get(("SPs", kind)):
                points.update(topo.read_staked(path)[0])
        for number, point in points.items():
            known, spot = found.setdefault(number, []), tuple(point[:2])
            if not known or math.dist(known[-1][1], spot) > SAME:
                known.append((date, spot))
    return found


def check(days, day, staked, limit):
    """(застарілі координати, перекоординовані після буріння, не розбиті, зсунуті менше за limit).

    staked: з positions, до дати файла: старий день перевіряємо за пізнішим файлом, у якому вже
    можуть стояти координати, новіші за цей день; застарілими вони не є. Перші два списки - Shift, відстань понад limit м; третій - номери ПЗ;
    четвертий - кількість ПЗ, зсунутих понад topo.NOTICE, але не далі за limit.
    """
    stale, moved, absent, slight = [], [], [], 0
    for date in sorted(d for d in days if d <= day):
        for number, hole in (days[date] or {}).items():
            every = staked.get(number, ())
            if not (known := [k for k in every if k[0] <= day]):
                absent.append(number)
                continue
            new, now = known[-1]
            here = hole.x, hole.y
            away = math.dist(here, now)
            old = next((d for d, spot in reversed(known) if math.dist(here, spot) <= topo.NOTICE), None)
            to = stale
            newer = any(d > day and math.dist(here, spot) <= topo.NOTICE for d, spot in every)
            if away <= topo.NOTICE or newer:         # у файлі теперішні координати; а якими були в день буріння?
                old, here = next(((d, spot) for d, spot in reversed(known) if d <= date), known[0])
                away, to = math.dist(here, now), moved
            if away > limit:
                to.append(Shift(number, date, old, new, away, here, now))
            elif away > topo.NOTICE:
                slight += 1
    return stale, moved, absent, slight
