# -*- coding: utf-8 -*-
"""Випавші ПП і стан нод у копії проєкту MESA.

Список випавших - це файл QC «випавші», стан нод - файли NodeStatus за кожну дату.

Випавші ПП вимикаються, ексклюзивка Dead_R отримує лише їх, а стан нод Quantum
записується в атрибути ПП. Повна історія встановлень іде в окрему таблицю.
"""
import datetime as dt
import math
import re
import shutil
import struct
import tempfile
import zipfile
from collections import Counter
from pathlib import Path
from xml.etree import ElementTree

import alternates
import maps
import mesa
import nodes
import xlsx

LAYER, REACH = "Dead_R", 30.0             # назва ексклюзивки, радіус кола навколо ПП, м
KEEP = 14                                 # за стільки останніх днів стан нод є в MESA
# код стану: більший - важливіший; від 3 нода потребує уваги
STATES = {0: "ноди немає на активному ПП", 1: "справна", 2: maps.FAILS["noise"][0],
          3: maps.FAILS["weak"][0], 4: maps.FAILS["gps"][0], 5: maps.FAILS["tests"][0],
          6: maps.FAILS["battery"][0], 7: maps.FAILS["record"][0], 8: maps.FAILS["dead"][0],
          9: "Нода далі допуску від точки топо", 10: "Нода на випавшому ПП"}
CODES = {"noise": 2, "weak": 3, "gps": 4, "tests": 5, "battery": 6, "record": 7, "dead": 8, "": 1}
NOW = ("Node_No", "Node_Dep_Date", "Node_Dep_Time", "Node_Pull_Date", "Node_Pull_Time",
       "Node_Battery", "Node_Noise", "Node_GPS", "Node_Installs")
NEEDED = ("GPS", "Battery %", "Geo. Noise", "Longitude", "Latitude")
READ = {}                                 # прочитані файли, щоб кілька дат поспіль не читати знову
GPS = {"ok": 1, "acquiring position": 2, "acquiring time": 3}


# ---------------------------------------------------------------- випавші ПП

def switch_off(project, dropped):
    """Вимикає випавші ПП так само, як це робить MESA.

    Повертає (скільки було активних, номери, яких немає в проєкті).
    """
    suffix, _, counter, length, *_ = alternates.PARTS["RPs"]
    rows, off = [list(r) for r in mesa.records(project, suffix, counter, length)], 0
    for r in rows:
        if r[0] in dropped and r[33] & 1:
            r[4], r[28], r[33] = 1, -1, r[33] & ~1
            off += 1
    project.with_suffix(suffix).write_bytes(
        b"".join(struct.pack(f"<{length // 4}i", *r) for r in rows))
    return off, sorted(set(dropped) - {r[0] for r in rows})


def exclusion_objects(lines, start):
    """[(рядок початку, рядок після кінця, назва ексклюзивки, назва об'єкта)] файлу .xcl."""
    found, layer, at = [], lines[start], start + 1
    while at < len(lines) - 1:
        if lines[at] == "LAYER":
            layer, at = lines[at + 1], at + 2
            continue
        begin, head = at, lines[at + 1].split()
        at += 2 + int(head[3])
        while at < len(lines) and (part := re.fullmatch(r"Shape:\d+\s+(\d+)", lines[at])):
            at += 1 + int(part[1])
        found.append((begin, at, layer, lines[begin]))
    return found


def read_exclusions(project):
    """(рядки .xcl, номер рядка з кількістю об'єктів, [об'єкт], [об'єкт Dead_R])."""
    path = project.with_suffix(".xcl")
    broken = mesa.MesaError(f"невідома будова файлу {path.name}")
    if not path.exists():
        raise mesa.MesaError(f"немає файлу {path.name}")
    lines = path.read_bytes().decode("latin-1").split("\r\n")
    start = next((i for i, line in enumerate(lines) if re.fullmatch(r"\s*\d+", line)), None)
    try:
        objects = exclusion_objects(lines, start + 1)
    except (IndexError, ValueError, TypeError):
        raise broken
    old = [o for o in objects if o[2] == LAYER]
    if lines[-1] or len(objects) != int(lines[start]):
        raise broken
    if not old:
        raise mesa.MesaError(f"у проєкті немає ексклюзивки {LAYER}")
    if old[-1][1] - old[0][0] != sum(o[1] - o[0] for o in old):
        raise broken
    return lines, start, objects, old


def rewrite_exclusion(project, dropped):
    """Залишає в ексклюзивці Dead_R рівно випавші ПП; решта файлу лишається байт у байт.

    Повертає (номери прибраних ПП, номери доданих ПП).
    """
    lines, start, objects, old = read_exclusions(project)
    head = next((lines[o[0] + 1] for o in old if lines[o[0] + 1].split()[3] == "1"), None)
    if head is None or float(head.split()[0]) != REACH:
        raise mesa.MesaError(f"в ексклюзивці {LAYER} немає кіл радіусом {REACH:.0f} м")
    rows = list(mesa.records(project, ".sta", "NUMSTA", 168))
    circles = [text for r in sorted(rows) if r[0] in dropped
               for text in (mesa.label(r[0]), head, f"{r[1] / 100:12.2f}{r[2] / 100:13.2f}")]
    lines[start] = f"{len(objects) - len(old) + len(circles) // 3:10d}"
    lines[old[0][0]:old[-1][1]] = circles
    project.with_suffix(".xcl").write_bytes("\r\n".join(lines).encode("latin-1"))

    # «1064/5219», «1064/5219 R30» і «1166.0    5305.0» - той самий запис номера
    before = {int(m[1]) * 10000 + int(m[2]) for o in old
              if (m := re.match(r"(\d+)(?:\.0)?[/\s]+(\d+)", o[3]))}
    return sorted(before - set(dropped)), sorted({r[0] for r in rows if r[0] in dropped} - before)


def check_exclusion(project, dropped):
    """[живі активні ПП, які потрапили в кола Dead_R]."""
    rows = list(mesa.records(project, ".sta", "NUMSTA", 168))
    dead = [(r[1] / 100, r[2] / 100) for r in rows if r[0] in dropped]
    return [r[0] for r in rows if r[33] & 1 and r[0] not in dropped
            and any(math.dist((r[1] / 100, r[2] / 100), place) <= REACH for place in dead
                    if abs(r[1] / 100 - place[0]) <= REACH)]


def verify(project, copy, dropped, off, circled):
    """Перечитує копію: крім випавших ПП, ексклюзивки Dead_R і атрибутів Node_ усе як було.

    project: копія до цих змін; off, circled: чи вимкнено випавші і чи переписано Dead_R.
    """
    suffix, extra, counter, length, *_ = alternates.PARTS["RPs"]
    old, new = (list(mesa.records(p, suffix, counter, length)) for p in (project, copy))
    fine = len(old) == len(new)
    for a, b in zip(old, new):
        if off and a[0] in dropped and a[33] & 1:     # раніше вимкнені лишаються як були
            a = [*a[:4], 1, *a[5:28], -1, *a[29:33], a[33] & ~1, *a[34:]]
        fine = fine and list(a) == list(b)
    before, after = (alternates.Attributes(p.with_suffix(extra), len(old)) for p in (project, copy))
    kept = [[(name, column) for name, column in zip(data.plain, data.columns)
             if not name[0].startswith(b"Node_")] for data in (before, after)]
    fine = fine and kept[0] == kept[1] and before.sets == after.sets
    if circled:
        rest = []
        for path in (project, copy):
            lines, start, _, dead = read_exclusions(path)
            rest.append(lines[:start] + lines[start + 1:dead[0][0]] + lines[dead[-1][1]:])
        names = sorted(line[3] for line in dead)
        fine = (fine and rest[0] == rest[1]
                and names == sorted(mesa.label(r[0]) for r in old if r[0] in dropped))
    if not fine:
        raise mesa.MesaError("перевірка випавших ПП і нод у копії не пройшла")


# ---------------------------------------------------------------- ноди

def node_files(root, first, day):
    """{дата: найновіший NodeStatus} на ПК від first до day; іншою датою файл не замінюється."""
    found = {}
    for folder in sorted(root.glob("20??-??-??")) if root else ():
        try:
            date = dt.date.fromisoformat(folder.name)
        except ValueError:
            continue
        if first <= date <= day and (files := nodes.find_files(folder)):
            found[date] = files[0]
    return found


def read_nodes(path):
    """[(Node лише з потрібними графами, клас помилки)]."""
    about = path.stat()
    key = path, about.st_mtime_ns, about.st_size
    if key not in READ:
        READ[key] = [(n._replace(row={k: n.row[k] for k in NEEDED if k in n.row}), nodes.fail_class(n))
                     for n in nodes.read(path)[0]]
    return READ[key]


def load(files, staked, dropped, radius):
    """({дата: ([Node], {ПП: код стану})}, [чого не прочитано]). staked: {дата: точки RPs_ALL}."""
    days, notes = {}, []
    for date, path in files.items():
        try:
            crew = read_nodes(path)
            if not crew:
                raise mesa.MesaError("жодної ноди не прочитано")
        except (OSError, mesa.MesaError, zipfile.BadZipFile, KeyError, ValueError, IndexError,
                ElementTree.ParseError) as exc:
            notes.append(f"ноди за {date:%d.%m}: {path.name} не прочитано ({exc})")
            continue
        days[date] = ([n for n, _ in crew],
                      {n.point: state(n, kind, staked.get(date), dropped, radius) for n, kind in crew})
    if blind := [f"{date:%d.%m}" for date in days if date not in staked]:
        notes.append("ноди без перевірки відстані, немає RPs_ALL: " + ", ".join(blind))
    return days, notes


def state(node, kind, staked, dropped, radius):
    """Код стану ноди; відстань рахується лише за надійним GPS."""
    if node.point in dropped:
        return 10
    away = nodes.distance(node, staked)
    if away is not None and away > radius and str(node.row.get("GPS", "")).strip().lower() == "ok":
        return 9
    return CODES[kind]


def whole(text):
    """Перше число тексту: «65-79%» -> 65, «<2048» -> 2048."""
    found = re.search(r"\d+", str(text))
    return int(found[0]) if found else None


def sensible(when, day):
    """Чи можлива дата: годинник ноди без GPS показує 1983 або 2028 рік."""
    return bool(when) and dt.date(2026, 9, 1) <= when.date() <= day


def stays(days):
    """Встановлення: {ПП: [[нода, перший файл, останній файл], ...]} за порядком дат.

    Нове встановлення - інша нода або інша дата Deployment.
    """
    found = {}
    for date, (crew, _) in sorted(days.items()):
        for node in crew:
            line = found.setdefault(node.point, [])
            if line and (line[-1][0].serial, line[-1][0].deployed) == (node.serial, node.deployed):
                line[-1][0], line[-1][2] = node, date
            else:
                line.append([node, date, date])
    return found


def put_nodes(project, days, day):
    """Атрибути нод у копії. days: {дата: ([Node], {ПП: код стану})}."""
    suffix, extra, counter, length, *_ = alternates.PARTS["RPs"]
    rows = list(mesa.records(project, suffix, counter, length))
    data = alternates.Attributes(project.with_suffix(extra), len(rows))
    active = {r[0] for r in rows if r[33] & 1}
    crew = days[day][0]
    now, history = {n.point: n for n in crew}, stays(days)

    def fill(name, kind, value):
        data.put(name, kind, [value(now[r[0]]) if r[0] in now else None for r in rows])

    def date(when):
        return int(f"{when:%Y%m%d}") if sensible(when, day) else 0

    def time(when):
        return int(f"{when:%H%M}") if sensible(when, day) else None

    text, number = alternates.TEXT, alternates.WHOLE
    fill("Node_No", text, lambda n: n.serial)
    fill("Node_Dep_Date", number, lambda n: date(n.deployed))
    fill("Node_Dep_Time", number, lambda n: time(n.deployed))
    fill("Node_Pull_Date", number, lambda n: date(n.pulled))
    fill("Node_Pull_Time", number, lambda n: time(n.pulled))
    fill("Node_Battery", number, lambda n: whole(n.row.get("Battery %", "")))
    fill("Node_Noise", number, lambda n: whole(n.row.get("Geo. Noise", "")))
    fill("Node_GPS", number, lambda n: GPS.get(str(n.row.get("GPS", "")).strip().lower(), 4))
    fill("Node_Installs", number, lambda n: len(history[n.point]))
    dates = [d for d in sorted(days) if d > day - dt.timedelta(days=KEEP)]
    fresh = {f"Node_{d:%d%m%Y}" for d in dates}
    for name, _ in list(data.plain):          # старіші дні вже є в таблиці
        if re.fullmatch(rb"Node_\d{8}", name) and name.decode() not in fresh:
            data.drop(name.decode())
    for d in dates:
        found = days[d][1]
        data.put(f"Node_{d:%d%m%Y}", number,
                 [found.get(r[0], 0 if r[0] in active else None) for r in rows])
    project.with_suffix(extra).write_bytes(data.pack())
    return dates


def clear_nodes(project):
    """Стирає поточний стан нод, якщо він лишився від іншої дати."""
    extra = project.with_suffix(alternates.PARTS["RPs"][1])
    data = alternates.Attributes(extra, sum(1 for _ in mesa.records(project, ".sta", "NUMSTA", 168)))
    stale = [(name.decode(), kind) for name, kind in data.plain if name.decode("latin-1") in NOW]
    for name, kind in stale:
        data.put(name, kind, [None] * data.count)
    if stale:
        extra.write_bytes(data.pack())


def history_book(days, day):
    """Таблиця: встановлення, заміни, стан за днями, пояснення кодів."""
    installs = [("Лінія", "Пікет", "№ за порядком", "Нода", "Дата Deployment", "Час Deployment",
                 "Перший файл", "Останній файл", "Днів у файлах", "Остання дата Pull", "Час Pull",
                 "Батарея", "Шум", "GPS", "Стан", "Чому запис змінився", "Примітка")]
    swaps = [("Лінія", "Пікет", "Файл із новою нодою", "Стара нода", "Нова нода",
              "Дата Deployment нової", "Час Deployment нової", "Стан старої в останньому файлі")]
    seen = Counter((n.point, n.serial, n.deployed) for crew, _ in days.values() for n in crew)

    def when(moment):
        if not moment:
            return "", ""
        return ((moment.date(), f"{moment:%H:%M}") if sensible(moment, day)
                else (f"{moment:%d.%m.%Y}", f"{moment:%H:%M}"))

    for point, line in sorted(stays(days).items()):
        for at, (node, first, last) in enumerate(line):
            after = line[at + 1][0] if at + 1 < len(line) else None
            code = days[last][1][point]
            why = ("стоїть зараз" if last == day else "ноди вже немає у файлі") if after is None else (
                f"заміна на {after.serial}" if after.serial != node.serial else "та сама нода, нова дата Deployment")
            row = node.row
            installs.append((*mesa.split(point), at + 1, node.serial, *when(node.deployed), first, last,
                             seen[point, node.serial, node.deployed], *when(node.pulled),
                             str(row.get("Battery %", "")), str(row.get("Geo. Noise", "")),
                             str(row.get("GPS", "")), STATES[code], why,
                             "" if sensible(node.deployed, day) else "неможлива дата Deployment"))
            if after and after.serial != node.serial:
                swaps.append((*mesa.split(point), line[at + 1][1], node.serial, after.serial,
                              *when(after.deployed), STATES[code]))
    dates = sorted(days)
    daily = [("Лінія", "Пікет", *(f"{d:%d.%m}" for d in dates))]
    points = sorted({p for _, codes in days.values() for p in codes})
    daily += [(*mesa.split(p), *(days[d][1].get(p, "") for d in dates)) for p in points]
    legend = [("Код", "Стан ноди"), *STATES.items(), ("порожньо", "ноди на цьому ПП у файлі немає")]
    return {"Встановлення": installs, "Заміни нод": swaps, "Стан за днями": daily, "Коди": legend}


# ---------------------------------------------------------------- разом

def inputs(dropped, files):
    """Дані для відбитка копії: список випавших і файли нод."""
    yield b"receivers 1" + repr(dropped and sorted(dropped)).encode()
    for date, path in sorted(files.items()):
        yield date.isoformat().encode() + path.read_bytes()


def apply(copy, dropped, files, staked, radius, day):
    """Вносить у копію випавші ПП, Dead_R і ноди та звіряє, що решта лишилася як була.

    Повертає (рядки для звіту, критичні помилки); крок, який не вдався, решту не зупиняє.
    """
    with tempfile.TemporaryDirectory() as folder:
        for suffix in (".mesa", ".sta", ".atr", ".xcl"):
            if copy.with_suffix(suffix).exists():
                shutil.copy2(copy.with_suffix(suffix), folder)
        return change(Path(folder) / copy.name, copy, dropped, files, staked, radius, day)


def change(before, copy, dropped, files, staked, radius, day):
    notes, failed, off, circled = [], [], False, False
    if not dropped:
        notes.append("НЕ ЗРОБЛЕНО: випавші ПП не вимкнено, Dead_R не змінено, "
                     "немає списку випавших від QC")
    else:
        count, missing = switch_off(copy, dropped)
        off = True
        notes.append(f"випавші ПП: у списку {len(dropped)}, вимкнено {count}"
                     + (f", уже були вимкнені {len(dropped) - count - len(missing)}"
                        if len(dropped) - count - len(missing) else "")
                     + (f", немає в проєкті {len(missing)}: "
                        + ", ".join(map(mesa.label, missing[:10])) if missing else ""))
        try:
            gone, added = rewrite_exclusion(copy, dropped)
            circled = True
            notes.append(f"{LAYER}: лише випавші ПП, {len(dropped) - len(missing)}; "
                         f"прибрано {len(gone)}, додано {len(added)}")
            if inside := check_exclusion(copy, dropped):
                notes.append(f"{LAYER}: у кола потрапили живі ПП: "
                             + ", ".join(map(mesa.label, inside[:10])))
        except mesa.MesaError as exc:
            failed.append(f"{LAYER} у копії не змінено: {exc}")
    days, unread = load(files, staked, dropped or {}, radius)
    if day in days:
        dates = put_nodes(copy, days, day)
        table = copy.with_name(f"NODE_HISTORY_{day:%d%m%Y}.xlsx")
        xlsx.write(table, history_book(days, day))
        notes.append(f"ноди: поточний стан {len(days[day][0])}, атрибути Node_ДДММРРРР за днів "
                     f"{len(dates)}, від {dates[0]:%d.%m} до {dates[-1]:%d.%m}; уся історія від "
                     f"{min(days):%d.%m.%Y} і пояснення кодів: {table.name}")
    else:                                    # про сам файл критична помилка вже є
        clear_nodes(copy)
        notes.append(f"НЕ ЗРОБЛЕНО: ноди не внесено, немає придатного NodeStatus за {day:%d.%m.%Y}")
    verify(before, copy, dropped or {}, off, circled)
    return notes + unread + [f"НЕ ЗРОБЛЕНО: {text}" for text in failed], failed
