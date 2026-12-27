# -*- coding: utf-8 -*-
"""Розмотка й підмотка за добу: таблиці для Quantum і звірка з їхнім добовим звітом.

Самі числа рахує nodes.day_work за NodeStatus, ті самі йдуть у дейлік. Звіт Quantum
«Daily Report_Recording_<дата>.xlsx» накопичувальний: аркуш на кожен день місяця, у ньому поруч
таблиці Rotation, Lay-out і Pick Up з відрізками ліній: R_Line, From, To, Stns.
"""
import re

import mesa
import topo
import xlsx

STEP = 2                                     # пікети ПП на лінії йдуть через один
LONGEST = 500                                # пікетів у відрізку; більше буває лише через описку
# вид роботи з nodes.day_work: (назва, початок назви таблиці у звіті Quantum)
WORKS = {"fresh": ("Розмотка", "lay"), "picked": ("Підмотка", "pick"), "turned": ("Ротація", "rot")}


def is_report(name):
    """Чи це добовий звіт Quantum."""
    name = name.rsplit("/", 1)[-1].lower()
    return name.endswith(".xlsx") and not name.startswith("~$") and "report_recording" in name.replace(" ", "_")


def table(kind, nodes, numbers, staked, live):
    """Таблиця розмотки чи підмотки за добу: {аркуш: рядки}, лише ноди на ПП з numbers.

    nodes: [Node], де ці ноди стоять: для розмотки сьогоднішні, для підмотки вчорашні.
    Координати точки топографів, а де її немає, проєктні.
    """
    rows = [("№", "Лінія / Line", "Пікет / Station", "Нода / Node", "X, м", "Y, м")]
    for node in sorted((n for n in nodes if n.point in numbers), key=lambda n: (n.point, n.serial)):
        place = (staked or {}).get(node.point) or (live or {}).get(node.point) or ("", "")
        rows.append((len(rows), *mesa.split(node.point), node.serial,
                     *(round(float(v), 2) if v != "" else "" for v in place[:2])))
    return {WORKS[kind][0]: rows}


# ---------------------------------------------------------------- звіт Quantum

def words(value):
    return re.sub(r"\s+", " ", value).strip().lower() if isinstance(value, str) else ""


def day_sheet(book, day):
    """Рядки аркуша за день: дата стоїть праворуч від «Date:»."""
    for rows in book.values():
        for row in rows[:12]:
            at = next((i for i, v in row.items() if words(v) == "date:"), None)
            if at is not None and xlsx.as_date(row.get(at + 1, "")) == day:
                return rows
    return None


def read(path, day):
    """Звіт -> ({вид роботи: номери ПП}, {вид роботи: число в рядку TOTAL}, [незрозумілі рядки]) або None.

    None: аркуша за цей день немає. Виду роботи, таблиці якого на аркуші немає, немає і в результаті.
    """
    if (rows := day_sheet(xlsx.read(path), day)) is None:
        return None
    head = next((i for i, row in enumerate(rows) if i and list(map(words, row.values())).count("r_line") > 1), None)
    if head is None:
        raise mesa.MesaError(f"{path.name}: на аркуші за {day:%d.%m.%Y} немає таблиць з графою R_Line")
    starts = sorted(at for at, v in rows[head].items() if words(v) == "r_line")
    titles = {}                              # {перша графа таблиці: вид роботи}
    for at, value in rows[head - 1].items():
        for work, (_, begin) in WORKS.items():
            if words(value).startswith(begin):
                titles[at] = work
    columns = {at: titles[max(t for t in titles if t <= at)] for at in starts if any(t <= at for t in titles)}
    found, totals, bad = {work: set() for work in titles.values()}, {}, []
    for number, row in enumerate(rows[head + 1:], head + 2):
        ends = {at: v for at, v in row.items() if at in titles and words(v).startswith("total")}
        if ends:
            for at in ends:
                last = max((c for c, work in columns.items() if work == titles[at]), default=at) + 3
                values = [row[c] for c in range(at + 1, last + 1) if isinstance(row.get(c), float)]
                if values:
                    totals[titles[at]] = int(values[-1])
            break
        for at, work in columns.items():
            cells = [row.get(at + i, "") for i in range(4)]
            if not any(words(v) or isinstance(v, float) and v for v in cells):
                continue
            line, first, last, count = (int(v) if isinstance(v, float) and v % 1 == 0 else 0 for v in cells)
            whole = (last - first) // STEP + 1
            if not (line and 0 < first <= last < 10000 and (last - first) % STEP == 0 and whole <= LONGEST
                    and whole == count):
                bad.append(f"рядок {number}, {WORKS[work][0].lower()}: "
                           + " | ".join(str(int(v)) if isinstance(v, float) else str(v) for v in cells))
                continue
            found[work].update(line * 10000 + flag for flag in range(first, last + 1, STEP))
    return found, totals, bad


def compare(ours, report, day):
    """Наші ПП за добу проти звіту Quantum: (topo.Remarks, [рядки для журналу]).

    ours: {вид роботи: номери ПП} з nodes.day_work; report: з read().
    """
    found, totals, bad = report
    result, lines = topo.Remarks(), []
    head = f"Добовий звіт Quantum за {day:%d.%m}"
    for work, (name, _) in WORKS.items():
        mine = set(ours[work])
        if work not in found:
            lines.append(f"{name}: за NodeStatus {len(mine)}, таблиці у звіті немає")
            if mine:
                result.skipped.append(f"{head}, {name.lower()}: таблиці у звіті немає, за NodeStatus ПП {len(mine)}")
            continue
        theirs = found[work]
        said = totals.get(work, len(theirs))
        same = mine == theirs and said == len(mine)
        lines.append(f"{name}: за NodeStatus {len(mine)}, у звіті {said}"
                     + (", пікети ті самі" if same else ""))
        if said != len(theirs):
            result.notes.append(f"{head}, {name.lower()}: у рядку TOTAL {said}, а за відрізками {len(theirs)}")
        result.add(f"{head}, {name.lower()}: ПП є за NodeStatus, а у звіті немає", [(n, "") for n in sorted(mine - theirs)])
        result.add(f"{head}, {name.lower()}: ПП є у звіті, а за NodeStatus немає", [(n, "") for n in sorted(theirs - mine)])
    if bad:
        result.notes.append(f"{head}: незрозумілі відрізки, не враховано: {'; '.join(bad[:10])}"
                            + (f" та ще {len(bad) - 10}" if bad[10:] else ""))
    return result, lines
