# -*- coding: utf-8 -*-
"""Проєкт MESA без самої програми MESA: експорт S/R/X і звірка з ідеальними.

Формат файлів проєкту у відкритих джерелах не описано. Його визначено за
проєктом від 18.12.2026 і звірено з експортом із MESA. Якщо будова файлу інша,
модуль відмовляється працювати, а не вгадує.
"""
import bisect
import math
import re
import struct
from collections import namedtuple

EMPTY = -2147483648                       # так MESA позначає порожнє поле
Point = namedtuple("Point", "number x y z active code depth day time blank ffid shot")
Sps = namedtuple("Sps", "x y code")


class MesaError(Exception):
    """Файл має не ту будову, на яку розраховано."""


def split(number):
    """51181334 -> лінія 5118, пікет 1334."""
    return divmod(number, 10000)


def label(number):
    return "{}/{}".format(*split(number))


# ---------------------------------------------------------------- читання проєкту

def records(project, suffix, counter, length):
    head = project.read_text(encoding="latin-1")
    found = re.search(rf"^\s*{counter}\s+\d+\s+(\d+)\s*$", head, re.M)
    raw = project.with_suffix(suffix).read_bytes()
    if not found or not raw or len(raw) != int(found[1]) * length:
        raise MesaError(f"невідома будова файлу {project.stem}{suffix}")
    return struct.iter_unpack(f"<{length // 4}i", raw)


def checked(points, name):
    """Пункти за зростанням номера. Повтори номерів лишаються: це збій проєкту,
    а не файлу, і його має показати звірка."""
    result = []
    for p in points:
        if (not 10000 < p.number < 10 ** 9 or not 10 ** 5 <= p.x < 10 ** 6
                or not 10 ** 6 <= p.y < 10 ** 7 or not -500 < p.z < 5000):
            raise MesaError(f"неочікувані значення у файлі {name}, пункт {label(p.number)}")
        result.append(p)
    return sorted(result, key=lambda p: p.number)


def instrument_codes(project):
    """Коди джерел із проєкту: {0: 'V1', 1: 'E1'}."""
    lines = project.with_suffix(".ins").read_text(encoding="latin-1").splitlines()
    try:
        at = next(i for i, text in enumerate(lines) if "current instrument types" in text)
        count = int(lines[at + 1])
        return {int(lines[at + 2 + 3 * i]): lines[at + 4 + 3 * i].strip() for i in range(count)}
    except (StopIteration, ValueError, IndexError):
        raise MesaError(f"не вдалося прочитати коди джерел у {project.stem}.ins")


def read_sources(project):
    codes = instrument_codes(project)

    def points():
        for r in records(project, ".sor", "NUMSOR", 216):
            if r[48] not in codes:
                raise MesaError(f"невідомий код джерела {r[48]} у ПЗ {label(r[0])}")
            yield Point(r[0], r[10] / 100, r[11] / 100, r[12] / 100, bool(r[45] & 1), codes[r[48]],
                        r[8] / 100, r[52], r[53], False, r[1], (r[3], r[4], r[5]))
    return checked(points(), project.stem + ".sor")


def read_receivers(project):
    return checked((Point(r[0], r[1] / 100, r[2] / 100, r[3] / 100, bool(r[33] & 1), "G1",
                         0, r[28], r[38], r[5] == EMPTY, EMPTY, None)
                   for r in records(project, ".sta", "NUMSTA", 168)), project.stem + ".sta")


def read_templates(project):
    """{номер розстановки: [(лінія, від, до)]}, усе відносно точки прив'язки."""
    raw = project.with_suffix(".templates").read_bytes()
    result = {}
    try:
        _, count = struct.unpack_from(">2i", raw, 0)
        at = 8
        for _ in range(count):
            number, size = struct.unpack_from(">2i", raw, at)
            at += 8 + size
            rows, = struct.unpack_from(">i", raw, at)
            values = struct.unpack_from(f">{3 * rows}i", raw, at + 4)
            at += 4 + 12 * rows
            result[number] = list(zip(values[::3], values[1::3], values[2::3]))
    except struct.error:
        at = -1
    if at != len(raw):
        raise MesaError(f"невідома будова файлу {project.stem}.templates")
    return result


# ---------------------------------------------------------------- експорт

def header(project, title):
    """Заголовок SPS, який MESA зберігає у файлі .hdr."""
    try:
        text = project.with_suffix(".hdr").read_text(encoding="latin-1")
        part = text.split(f"# SPS - {title} FILE HEADER", 1)[1]
        lines = part.splitlines()[2:]
        end = next((i for i, t in enumerate(lines) if not t.startswith("H")), len(lines))
        area = "H01 Description of survey area  "
        lines = [f"{area}{project.stem},,N/A,N/A;" if t.startswith(area) else t
                 for t in lines[:end]]
        return [f"{t:<80.80}" for t in lines]
    except (OSError, IndexError):
        return [f"{'H00 SPS format version num.     SPS 2.1;':<80}"]


def day_time(p):
    day = "   " if p.day == EMPTY else f"{max(p.day, 1):3d}"
    time = "      " if p.time == EMPTY else f"{max(p.time, 0):06d}"
    return day + time


def half_up(value):
    """X і Y MESA округлює до 0,1 так, що 0,05 завжди йде вгору (для Z звичайне)."""
    return (round(value * 100) + 5) // 10 / 10


def point_line(kind, p):
    line, point = split(p.number)
    if p.blank:
        middle = " " * 20
    elif kind == "S":
        middle = f"   0{p.depth:4.1f}   0 0{0:6.1f}"
    else:
        middle = f"   0{0:4.1f}   0  {0:6.1f}"
    return (f"{kind}{line:10.1f}{point:10.1f}  1{p.code}{middle}"
            f"{half_up(p.x):9.1f}{half_up(p.y):10.1f}{p.z:6.1f}{day_time(p)}")


def relation_lines(sources, receivers, templates):
    """Рядки X для активних ПЗ; у розстановці лишаються тільки активні ПП.

    Номер, якого в проєкті немає, вважається неактивним ПП.
    """
    numbers = {p.number for p in receivers}
    lines = sorted({n // 10000 for n in numbers})
    stations = sorted({n % 10000 for n in numbers})
    if (len(lines) < 2 or len(stations) < 2
            or any(b - a != lines[1] - lines[0] for a, b in zip(lines, lines[1:]))
            or any(b - a != stations[1] - stations[0] for a, b in zip(stations, stations[1:]))):
        raise MesaError("номери ПП у проєкті не утворюють рівної сітки, "
                        "файл X без MESA створити не можна")
    active = {p.number for p in receivers if p.active}
    live = [[ln * 10000 + st in active for st in stations] for ln in lines]
    cache = {}

    def runs(row, first, last):
        key = (row, first, last)
        if key not in cache:
            found, start = [], None
            for i in range(max(first, 0), min(last, len(stations) - 1) + 2):
                on = i <= min(last, len(stations) - 1) and live[row][i]
                if on and start is None:
                    start = i
                elif not on and start is not None:
                    found.append((i - start, f"1{lines[row]:10d}{stations[start]:10d}"
                                             f"{stations[i - 1]:10d}1"))
                    start = None
            cache[key] = found
        return cache[key]

    for p in sources:
        if not p.active:
            continue
        template, row0, station0 = p.shot
        if template not in templates:
            raise MesaError(f"для ПЗ {label(p.number)} немає розстановки в проєкті")
        ffid = "" if p.ffid == EMPTY else p.ffid
        line, point = split(p.number)
        start = f"X     0{ffid:>8}11{line:10d}{point:10d}1"
        channel = 1
        for row, first, last in templates[template]:
            if not 0 <= row + row0 < len(lines):
                continue
            for count, tail in runs(row + row0, first + station0, last + station0):
                yield f"{start}{channel:5d}{channel + count - 1:5d}{tail}"
                channel += count


def export(project, folder):
    """Створює S, R і X; повертає ({тип: шлях}, {тип: усі пункти проєкту},
    підсумковий текст, помилка X)."""
    sources, receivers = read_sources(project), read_receivers(project)
    folder.mkdir(parents=True, exist_ok=True)
    paths, problem = {}, ""

    def write(kind, title, suffix, rows):
        path = folder / (project.stem + suffix)
        with open(path, "w", encoding="latin-1", newline="\r\n") as out:
            out.writelines(text + "\n" for text in header(project, title))
            out.writelines(text + "\n" for text in rows)
        paths[kind] = path

    write("S", "SOURCE", ".sps", (point_line("S", p) for p in sources if p.active))
    write("R", "RECEIVER", ".rps", (point_line("R", p) for p in receivers if p.active))
    try:
        write("X", "RELATION", ".xps",
              relation_lines(sources, receivers, read_templates(project)))
    except (MesaError, OSError) as exc:
        problem = str(exc)
        (folder / (project.stem + ".xps")).unlink(missing_ok=True)
    info = (f"активних ПЗ {sum(p.active for p in sources)} з {len(sources)}, "
            f"ПП {sum(p.active for p in receivers)} з {len(receivers)}")
    return paths, {"S": sources, "R": receivers}, info, problem


# ---------------------------------------------------------------- звірка з ідеальними

def read_points(path, kind):
    """Файл S або R -> ({номер: Sps}, [номери, що повторюються])."""
    points, twice = {}, []
    with open(path, encoding="latin-1") as rows:
        for row in rows:
            if row[:1] != kind:
                continue
            try:
                number = round(float(row[1:11])) * 10000 + round(float(row[11:21]))
                point = Sps(float(row[46:55]), float(row[55:65]), row[24:26].strip())
            except ValueError:
                raise MesaError(f"незрозумілий рядок у {path.name}: {row.rstrip()}")
            if number in points:
                twice.append(number)
            points[number] = point
    if not points:
        raise MesaError(f"у файлі {path.name} немає записів {kind}")
    return points, twice


class Relations:
    """Файл X: для кожного ПЗ його рядки (лінія ПП, від, до)."""

    def __init__(self, path):
        self.raw = path.read_bytes()
        begin = 0 if self.raw[:1] == b"X" else self.raw.find(b"\nX") + 1
        end = self.raw.find(b"\n", begin) + 1
        self.size = size = end - begin
        if self.raw[begin:begin + 1] != b"X":
            raise MesaError(f"у файлі {path.name} немає записів X")
        if size < 81 or (len(self.raw) - begin) % size:
            raise MesaError(f"рядки у {path.name} мають різну довжину")
        self.shots, self.twice, self.cache = {}, [], {}
        last, start = None, begin
        for at in range(begin, len(self.raw), size):
            shot = self.raw[at + 17:at + 37]
            if shot != last:
                if last is not None:
                    self._add(last, start, at)
                last, start = shot, at
        self._add(last, start, len(self.raw))

    def _add(self, shot, start, end):
        number = round(float(shot[:10])) * 10000 + round(float(shot[10:]))
        if number in self.shots:
            self.twice.append(number)
        self.shots[number] = start, end

    def spread(self, number):
        """{лінія: [(від, до)]}; однакові розстановки мають той самий об'єкт."""
        start, end = self.shots[number]
        key = b"".join(self.raw[at + 49:at + 79] for at in range(start, end, self.size))
        found = self.cache.get(key)
        if found is None:
            found = self.cache[key] = {}
            for i in range(0, len(key), 30):
                line, first, last = (int(float(key[i + j:i + j + 10])) for j in (0, 10, 20))
                found.setdefault(line, []).append((first, last))
        return found


def compare_relations(actual, ideal, receivers):
    """Для кожного ПЗ: (зайвих ПП, відсутніх ПП, неіснуючих ПП), лише відмінності.

    Очікувана розстановка: ідеальна без ПП, яких немає у файлі R.
    """
    rows = {}
    for number in sorted(receivers):
        rows.setdefault(number // 10000, []).append(number % 10000)

    def inside(line, first, last):
        row = rows.get(line, [])
        return bisect.bisect_left(row, first), bisect.bisect_right(row, last)

    def differ(have, want):
        extra = missing = unknown = 0
        for line in have.keys() | want.keys():
            got = [inside(line, a, b) for a, b in have.get(line, ())]
            need = [inside(line, a, b) for a, b in want.get(line, ())]
            common = sum(max(0, min(b, d) - max(a, c)) for a, b in got for c, d in need)
            extra += sum(b - a for a, b in got) - common
            missing += sum(b - a for a, b in need) - common
            # крок ПП у розстановці 2; номери діапазону, яких немає у файлі R
            unknown += sum((b - a) // 2 + 1 for a, b in have.get(line, ()))
            unknown -= sum(b - a for a, b in got)
        return extra, missing, unknown

    cache, result = {}, {}
    for number in actual.shots.keys() & ideal.shots.keys():
        have, want = actual.spread(number), ideal.spread(number)
        key = id(have), id(want)
        if key not in cache:
            cache[key] = differ(have, want)
        if any(cache[key]):
            result[number] = cache[key]
    return dict(sorted(result.items()))


def shot_axis(points):
    """Одиничний вектор уздовж лінії ПЗ за ідеальною сіткою."""
    dx = dy = 0
    for number, p in points.items():
        if following := points.get(number + 1):
            dx += following.x - p.x
            dy += following.y - p.y
    length = math.hypot(dx, dy)
    if not length:
        raise MesaError("не вдалося визначити напрямок ліній ПЗ за ідеальним файлом")
    return dx / length, dy / length


def offsets(point, ideal, axis):
    """Відхилення ПЗ від ідеального: (уздовж лінії ПЗ, упоперек), м."""
    dx, dy = point.x - ideal.x, point.y - ideal.y
    return abs(dx * axis[0] + dy * axis[1]), abs(dx * axis[1] - dy * axis[0])


def box_offset(point, ideal, axis, box, slack):
    """Подробиця, якщо ПЗ вийшов за прямокутник допуску, інакше ''."""
    along, across = offsets(point, ideal, axis)
    if along <= box[0] + slack and across <= box[1] + slack:
        return ""
    return f"уздовж лінії ПЗ {along:.1f} м, упоперек {across:.1f} м"


def one_file(folder, suffix):
    found = [p for p in folder.glob("*") if p.suffix.lower() == suffix]
    if len(found) != 1:
        raise MesaError(f"у {folder} має бути рівно один файл {suffix}, а є {len(found)}")
    return found[0]


def broken_numbers(points, ideal):
    """Збої нумерації в усьому проєкті, разом із неактивними пунктами.

    Повертає (повтори, чужі, зниклі): списки (номер, подробиця).
    """
    groups = {}
    for p in points:
        groups.setdefault(p.number, []).append(p)

    def place(p):
        nearest = min(ideal, key=lambda n: math.dist((p.x, p.y), ideal[n][:2]))
        distance = math.dist((p.x, p.y), ideal[nearest][:2])
        state = "активний" if p.active else "неактивний"
        return f"{state}, за координатами це {label(nearest)}, відстань {distance:.1f} м"

    twice = [(n, " | ".join(map(place, same))) for n, same in groups.items() if len(same) > 1]
    alien = [(n, "") for n in sorted(groups.keys() - ideal.keys())]
    lost = [(n, "") for n in sorted(ideal.keys() - groups.keys())]
    return twice, alien, lost


def check(paths, whole, ideal_folder, agreed, limits):
    """Звіряє S/R/X з ідеальними. Повертає (зауваження, до відома, рядки таблиці,
    непогоджені ПЗ за межами допуску, критичні помилки нумерації)."""
    notes, info, table, critical = [], [], [], []

    def report(text, items, to=notes):
        """items: [(номер, подробиця)]"""
        shown = "; ".join(label(n) + (f" ({more})" if more else "") for n, more in items[:10])
        rest = f" та ще {len(items) - 10}, повний список у CSV" if len(items) > 10 else ""
        to.append(f"{text}: {len(items)}. {shown}{rest}")
        table.extend((text, label(n), more) for n, more in items)

    def numbers(text, found, to=notes):
        if found:
            report(text, [(n, "") for n in sorted(found)], to)

    ideal_s, _ = read_points(one_file(ideal_folder, ".sps"), "S")
    ideal_r, _ = read_points(one_file(ideal_folder, ".rps"), "R")
    shots, twice_s = read_points(paths["S"], "S")
    points, twice_r = read_points(paths["R"], "R")

    numbers("номер ПЗ повторюється у файлі S", twice_s, critical)
    numbers("номер ПП повторюється у файлі R", twice_r, critical)
    for kind, name, ideal in (("S", "ПЗ", ideal_s), ("R", "ПП", ideal_r)):
        titles = (f"номер {name} повторюється в проєкті",
                  f"{name} з номером, якого немає в ідеальних",
                  f"номера {name} з ідеальних немає в проєкті, навіть серед неактивних")
        for title, items in zip(titles, broken_numbers(whole[kind], ideal)):
            if items:
                report(title, items, critical)

    # координати
    radius, slack = limits["receiver_radius"], 0.1          # 0,1 м: округлення у файлах
    axis = shot_axis(ideal_s)
    out, known = [], 0
    for number in shots.keys() & ideal_s.keys():
        if detail := box_offset(shots[number], ideal_s[number], axis, limits["source_box"], slack):
            if number in agreed:
                known += 1
            else:
                out.append((number, detail))
    out.sort()
    far = [(n, f"{d:.1f} м") for n in sorted(points.keys() & ideal_r.keys())
           if (d := math.dist(points[n][:2], ideal_r[n][:2])) > radius + slack]
    if far:
        report(f"ПП далі ніж {radius} м від ідеальних", far)
    if agreed:
        info.append(f"погоджених ПЗ за межами допуску: {known} (у списку {len(agreed)}), "
                    "зауваженням не вважаються")
        numbers("погоджений ПЗ з номером, якого немає в ідеальних", agreed - ideal_s.keys())

    # відстріл
    if "X" in paths:
        actual, ideal = Relations(paths["X"]), Relations(one_file(ideal_folder, ".xps"))
        numbers("ПЗ є у файлі S, але немає у X", shots.keys() - actual.shots.keys())
        numbers("ПЗ є у файлі X, але немає у S", actual.shots.keys() - shots.keys())
        numbers("ПЗ повторюється у файлі X", actual.twice)
        changed = compare_relations(actual, ideal, points)
        if changed:
            report("змінено відстріл (розстановку ПП) проти ідеального",
                   [(n, f"зайвих ПП {a}, бракує {b}, немає у файлі R {c}")
                    for n, (a, b, c) in changed.items()])
        info.append(f"відстріл звірено для {len(actual.shots)} ПЗ")
    info.append(f"звірено з ідеальними: ПЗ {len(shots)}, ПП {len(points)}")
    return notes, info, table, out, critical


def changes(paths, earlier):
    """Що прибрали або додали проти попереднього проєкту: [(текст, номери)]."""
    result = []
    for kind, name in (("S", "ПЗ"), ("R", "ПП")):
        now, before = read_points(paths[kind], kind)[0], read_points(earlier[kind], kind)[0]
        result.append((f"{name} прибрано", sorted(before.keys() - now.keys())))
        result.append((f"{name} додано", sorted(now.keys() - before.keys())))
    return result
