# -*- coding: utf-8 -*-
"""Файли Quantum NodeStatus: читання і контроль, де стоять ноди.

Правила QC:
  1. На випавших ПП (список «випавші») нод бути не повинно.
  2. Проєктні ПП - це список «живі»; від їх кількості рахуються всі відсотки.
  3. Нода може стояти лише там, де точку вже вибили топографи.
  4. Номер ноди у файлі не повторюється.
  5. Нода, яка вчора була на одному ПП, а сьогодні на іншому, - критична помилка.
  6. Нода, яка за GPS далі ніж radius від точки, вибитої топографами, - критична помилка.
  7. Заряд 0-19% - розряджена батарея, 20-34% - критичний стан батареї, навіть якщо
     Status без помилки.
  8. Зчитування ноди на тому самому ПП не може стати старішим, ніж було вчора: якщо
     стало, нове зчитування зникло з файлу, і це критична помилка.
"""
import datetime as dt
import filecmp
import math
import re
import zipfile
from collections import Counter, namedtuple
from xml.etree import ElementTree

import maps
import mesa
import topo
import xlsx

# point: номер ПП, row: {назва графи: значення}
Node = namedtuple("Node", "serial point deployed pulled row")
NEEDED = ("Status", "Node", "Line", "Flag", "Deployment time", "Pull time")
PLACING = "Розміщення нод, критичні"
LOST = "Дані Quantum, критичні"
STATUS = "Стан нод: Status з помилкою або слабка батарея"
NAME = re.compile(r"nodestatus.*\.xlsx$", re.I)


def moment(value):
    """Дата Excel разом із часом або None."""
    if not isinstance(value, float) or not 0 < value < 2958466:
        return None
    return dt.datetime(1899, 12, 30) + dt.timedelta(seconds=round(value * 86400))


def read(path):
    """NodeStatus -> ([Node], [рядки без зрозумілого номера ПП або ноди])."""
    rows = next(iter(xlsx.read(path).values()), [])
    names = {str(v).strip(): at for at, v in rows[0].items()} if rows else {}
    if missing := [n for n in NEEDED if n not in names]:
        raise mesa.MesaError("змінилася форма, немає граф: " + ", ".join(missing))
    nodes, bad = [], []
    for at, cells in enumerate(rows[1:], 2):
        row = {name: cells[i] for name, i in names.items() if i in cells}
        if not any(str(v).strip() for v in row.values()):
            continue
        try:
            line, flag = float(row["Line"]), float(row["Flag"])
            if line % 1 or flag % 1 or not 0 < flag < 10000 or not str(row["Node"]).strip():
                raise ValueError
        except (KeyError, ValueError):
            bad.append(at)
            continue
        nodes.append(Node(str(row["Node"]).strip(), int(line) * 10000 + int(flag),
                          moment(row.get("Deployment time")), moment(row.get("Pull time")), row))
    return nodes, bad


def find_files(folder):
    """Файли NodeStatus за день без однакових копій, найновіший перший."""
    found = []
    for path in sorted((p for p in folder.rglob("*") if p.is_file() and NAME.match(p.name)),
                       key=lambda p: (-p.stat().st_mtime, str(p))):
        if not any(filecmp.cmp(path, other, shallow=False) for other in found):
            found.append(path)
    return found


def repeated(items):
    """Значення, які трапляються більше одного разу."""
    seen, twice = set(), set()
    for item in items:
        (twice if item in seen else seen).add(item)
    return twice


def lost_reads(nodes, before, day):
    """Ноди, у яких зчитування старіше, ніж у вчорашньому файлі: [(нода, подробиця)].

    Майбутні дати вчора - це збій годинника, їх зникнення не рахується; ноду, яку після
    того зчитування перевстановили, теж не рахуємо.
    """
    old, result = {(n.serial, n.point): n for n in before}, []
    for node in nodes:
        last = old.get((node.serial, node.point))
        if (last is None or not last.pulled or last.pulled.date() > day
                or node.pulled and node.pulled >= last.pulled
                or node.deployed and node.deployed > last.pulled):
            continue
        now = f"{node.pulled:%d.%m.%Y %H:%M}" if node.pulled else "немає"
        charge = [str(n.row.get("Battery %", "")).strip() or "немає" for n in (last, node)]
        result.append((node, f"{node.serial}, учора було Pull {last.pulled:%d.%m.%Y %H:%M} "
                             f"({last.row.get('QC') or 'QC немає'}), Battery {charge[0]}; "
                             f"тепер Pull {now}, Battery {charge[1]}"))
    return result


def failed(node):
    """Чи позначив Quantum ноду помилкою у графі Status (хрестик); порожньо - помилок немає."""
    return bool(str(node.row.get("Status", "")).strip())


def about(node):
    """Подробиця для журналу: яка нода і коли."""
    def text(when):
        return f"{when:%d.%m.%Y %H:%M}" if when else "немає"
    return f"{node.serial}, Deployment {text(node.deployed)}, Pull {text(node.pulled)}"


def staked_points(folder, day):
    """(вибиті топографами ПП за дату day або None, чому перевірка неповна)."""
    files, _ = topo.find_files(folder)
    data, unread = {}, []
    for part in ("all", "day"):
        if ("RPs", part) in files:
            data[part], _, bad = topo.read_staked(files["RPs", part])
            if bad:
                unread.append(f"{files['RPs', part].name}: не прочитано рядків {len(bad)}")
    if not data.get("all"):
        return None, f"немає придатного файлу RPs_ALL топозагону за {day:%d.%m.%Y}"
    return {**data["all"], **data.get("day", {})}, "; ".join(unread)


def moved(nodes, before, places):
    """Ноди, які за вчорашнім файлом були на іншому ПП: [(нода, подробиця)].

    before: [Node] за вчора; places: {номер ПП: проєктна точка} для відстані.
    """
    old, result = {}, []
    for node in before:
        old.setdefault(node.serial, node)
    for node in nodes:
        last = old.get(node.serial)
        if last is None or last.point == node.point:
            continue
        ends = places.get(last.point), places.get(node.point)
        away = f"{math.dist(ends[0][:2], ends[1][:2]):.0f} м, " if all(ends) else ""
        again = node.deployed and last.pulled and node.deployed > last.pulled
        result.append((node, f"{about(node)}; учора була на {mesa.label(last.point)}, "
                                   f"{about(last).partition(', ')[2]}; {away}"
                                   + ("у файлі є нова дата встановлення" if again else
                                      "нової дати встановлення у файлі НЕМАЄ")))
    return result


def yesterday_nodes(folder, day):
    """([Node] за вчора або None, чому немає). Файлом за інший день учорашній не замінюється."""
    files = find_files(folder)
    if not files:
        return None, f"на ПК немає файлу NodeStatus за {day:%d.%m.%Y}"
    try:
        nodes = read(files[0])[0]
    except (OSError, mesa.MesaError, zipfile.BadZipFile, KeyError, ValueError, IndexError,
            ElementTree.ParseError) as exc:
        return None, f"{files[0].name} за {day:%d.%m.%Y} не прочитано ({exc})"
    return (nodes, "") if nodes else (None, f"{files[0].name}: жодної ноди не прочитано")


def far_nodes(nodes, staked, radius):
    """Ноди далі ніж radius м від точки, яку вибили топографи.

    Відстань рахуємо самі: GPS ноди проти координат топографів за ту саму дату. Графа
    Distance (m) не годиться: вона буває від старих координат, до перекоординації.
    Повертає ([(нода, подробиця)] з надійним GPS, те саме з ненадійним, нод без координат).
    """
    sure, unsure, blind = [], [], 0
    for node in nodes:
        if node.point not in staked:             # про це є окрема критична помилка
            continue
        away, gps = distance(node, staked), str(node.row.get("GPS", "")).strip()
        if away is None:
            blind += 1
        elif away > radius:
            (sure if gps.lower() == "ok" else unsure).append(
                (node, f"{away:.1f} м, GPS {gps or 'без стану'}, {about(node)}"))
    return sure, unsure, blind


def distance(node, staked):
    """Метри від GPS ноди до вибитої топографами точки або None. Без GPS Quantum пише нулі."""
    place = [node.row.get(name) for name in ("Longitude", "Latitude")]
    if node.point not in (staked or ()) or not all(isinstance(v, float) and v for v in place):
        return None
    return math.dist(maps.utm36(*place), staked[node.point][:2])


# ---------------------------------------------------------------- активна розстановка

# shots: ПЗ, які можна відпрацювати; points: проєктні ПП їхніх розстановок, з нодами й без
Spread = namedtuple("Spread", "shots points")


def active_spread(project, whole, live, placed, cover):
    """Активна розстановка: що можна відпрацювати з теперішніми нодами.

    ПЗ можна відпрацювати, якщо ноди стоять щонайменше на cover % проєктних ПП його
    розстановки. Розстановки беруться з проєкту MESA повні: і з тими ПП, які в MESA вимкнено
    через те, що ноди там немає. Випавших ПП у live немає, тож у розрахунок вони не входять.

    project: шлях .mesa; whole: {'S': усі ПЗ, 'R': усі ПП} проєкту; live: номери проєктних ПП;
    placed: номери ПП з нодами.
    """
    numbers = {p.number for p in whole["R"]}
    lines = sorted({n // 10000 for n in numbers})
    stations = sorted({n % 10000 for n in numbers})
    sums = []                                # для кожної лінії: скільки ПП і нод до станції i
    for line in lines:
        ours, taken = [0], [0]
        for station in stations:
            number = line * 10000 + station
            ours.append(ours[-1] + (number in live))
            taken.append(taken[-1] + (number in live and number in placed))
        sums.append((ours, taken))
    templates, shots, spans = mesa.read_templates(project), [], set()
    for p in whole["S"]:
        template, row0, station0 = p.shot
        if not p.active:
            continue
        if template not in templates:
            raise mesa.MesaError(f"для ПЗ {mesa.label(p.number)} немає розстановки в проєкті")
        mine, need, have = [], 0, 0
        for row, first, last in templates[template]:
            start, end = max(first + station0, 0), min(last + station0 + 1, len(stations))
            if 0 <= row + row0 < len(lines) and start < end:
                ours, taken = sums[row + row0]
                need += ours[end] - ours[start]
                have += taken[end] - taken[start]
                mine.append((row + row0, start, end))
        if need and 100 * have >= cover * need:
            shots.append(p.number)
            spans.update(mine)
    points = {lines[row] * 10000 + stations[i] for row, start, end in spans
              for i in range(start, end)}
    return Spread(shots, points & set(live))


# ---------------------------------------------------------------- класи помилок

# графи NodeStatus з результатами тестів: хрестик - тест не пройдено
TESTS = ("BITs", "THD", "Node Tilt", "Ch. Noise", "Response", "Gain", "Geophone Connection",
         "Nat. Freq", "Damping", "Sensitivity", "Geophone Tilt", "Sensor Init.")
LOUD = 2048                                   # з такої сходинки Geo. Noise Quantum ставить хрестик
CROSS = "\u274c"
# сходинка Battery % -> клас; точного заряду Quantum не пише
CHARGE = {"0-9%": "battery", "10-19%": "battery", "20-34%": "weak"}


def reasons(node):
    """{клас: подробиця} - що з нодою не так; ключі як у maps.FAILS."""
    row = {name: str(value).strip() for name, value in node.row.items()}
    noise, found = row.get("Geo. Noise", ""), {}
    if noise.lower() == "dead":
        found["dead"] = "Geo. Noise Dead"
    state = row.get("Acq. State", "")
    acquisition = [f"Acq. State {state}"] if state and state.lower() != "ok" else []
    if row.get("Acq. Error") == CROSS:
        acquisition.append("Acq. Error")
    if acquisition:
        found["record"] = ", ".join(acquisition)
    charge = row.get("Battery %", "")
    if charge in CHARGE:
        found[CHARGE[charge]] = f"Battery {charge}" + ("" if failed(node) else ", Status без помилки")
    if tests := [name for name in TESTS if row.get(name) == CROSS]:
        found["tests"] = "не пройдено " + ", ".join(tests)
    gps = row.get("GPS", "")
    if gps and gps.lower() != "ok":
        found["gps"] = f"GPS {gps}"
    if (level := re.search(r"\d+", noise)) and int(level[0]) >= LOUD:
        found["noise"] = f"Geo. Noise {noise}"
    return found


def fail_class(node):
    """Один клас для ноди з помилкою Status або слабкою батареєю, '' - помилки немає.

    Якщо причин кілька, береться перша за порядком maps.FAILS, решта лишається в подробицях.
    """
    found = reasons(node)
    if not failed(node):
        return next((name for name in ("battery", "weak") if name in found), "")
    return next((name for name in maps.FAILS if name in found), "tests")


def percent(part, whole):
    return f"{maps.grouped(part)} ({maps.percents([part], whole)[0]})"


def spread_counts(spread, nodes, placing):
    """Числа активної розстановки, ті самі, що в легенді карти: {назва або клас: кількість ПП}.

    placing: номери ПП з помилками розміщення. "" - ноди без помилок.
    """
    total = len(spread.points)
    kinds = maps.point_classes(((n.point, fail_class(n)) for n in nodes), placing)
    inside = {n: kind for n, kind in kinds.items() if n in spread.points}
    count = Counter(inside.values())
    count["missing"] = total - len(inside)
    count.update(total=total, placed=len(inside), outside=len(kinds) - len(inside),
                 critical=sum(count[k] for k in maps.CRITICAL))
    return count


def spread_lines(spread, count, cover):
    """Рядки журналу про активну розстановку; count зі spread_counts, відсотки від кількості її ПП."""
    total = count["total"]
    return [f"Активна розстановка: ПП {maps.grouped(total)} (100%), "
            f"ПЗ, які можна відпрацювати: {maps.grouped(len(spread.shots))}",
            f"  ноди встановлено: {percent(count['placed'], total)}",
            f"  без помилок: {percent(count[''], total)}",
            f"  критичний статус: {percent(count['critical'], total)}",
            *(f"    {name}: {percent(count[k], total)}" for k, (name, _) in maps.CRITICAL.items()),
            f"  {maps.FAILS['noise'][0]}: {percent(count['noise'], total)}",
            f"  ПП з нодами поза активною розстановкою: {maps.grouped(count['outside'])}",
            f"  ПЗ враховано, якщо ноди є щонайменше на {cover}% ПП його розстановки".replace(".", ",")]


def error_book(found, staked, spread=None):
    """Таблиця для Excel: {аркуш класу: [шапка, рядки]}, лише класи, де є помилки."""
    head = ("Лінія", "Пікет", "Нода", "Подробиці", "Від точки топографів, м", "Geo. Noise", "GPS",
            "Battery %", "Deployment time", "Pull time")

    def when(value):
        return f"{value:%d.%m.%Y %H:%M}" if value else ""
    book = {}
    for _, name, items in found.classes:
        for node, detail in items or ():
            away = distance(node, staked)
            book.setdefault(name[:31], [head]).append((
                *mesa.split(node.point), node.serial, detail,
                None if away is None else round(away, 1),
                *(str(node.row.get(c, "")).strip() for c in ("Geo. Noise", "GPS", "Battery %")),
                when(node.deployed), when(node.pulled)))
    if empty := sorted(spread.points - {n.point for n in found.nodes}) if spread else ():
        book["Не встановлено в активній"] = [("Лінія", "Пікет", "Вибито топографами"), *(
            (*mesa.split(n), "" if staked is None else "так" if n in staked else "ні")
            for n in empty)]
    return book


def class_lines(found):
    """Підсумок за класами для журналу: кількість у кожному, '-' якщо не перевірено."""
    lines, last = ["Класи помилок, усі ноди файлу:"], None
    for group, name, items in found.classes:
        if group != last:
            whole = [i for g, _, i in found.classes if g == group]
            total = f": {sum(map(len, whole))}" if group == STATUS else ""
            lines.append(f"  {group}{total}")
            last = group
        lines.append(f"    {name}: " + ("не перевірено" if items is None else str(len(items))))
    return lines


def day_work(nodes, before, day):
    """Робота за добу: ({шар карти: номери ПП}, [рядки для журналу]).

    before: ноди за вчора. Розстановка: на ПП з'явилась нода; збір: ноди не стало; ротація:
    нода інша; перевірено: нода та сама, а статус зчитано або її перевстановлено цього дня.
    Верифікація за добу це перевірені разом із ротацією.
    """
    now, old = {}, {}
    for group, items in ((now, nodes), (old, before)):
        for node in items:
            group.setdefault(node.point, {})[node.serial] = node
    both = now.keys() & old.keys()
    turned = {p for p in both if now[p].keys() - old[p].keys()}
    checked = {p: node for p in both - turned for node in now[p].values()
               if day in {when.date() for when in (node.pulled, node.deployed) if when}}
    lost = {node.point for node, _ in lost_reads(nodes, before, day)}
    late = sum(1 for p in both - turned - checked.keys() - lost
               if any(n.pulled != old[p][s].pulled for s, n in now[p].items()))
    far = sum(1 for node in checked.values() if node.row.get("QC") == "HyperQ")
    notes = [f"перевірено: дистанційно через HyperQ {far}, решта {len(checked) - far}"]
    if lost:
        notes.append(f"зчитування старіше, ніж учора: {len(lost)}, у перевірені не входять")
    if late:
        notes.append(f"статуси за інші дні, завантажені із запізненням, у перевірені "
                     f"не входять: {late}")
    return {"fresh": now.keys() - old.keys(), "picked": old.keys() - now.keys(),
            "turned": turned, "checked": checked.keys()}, notes


def check(folder, day, live, dropped, staked, no_staked, radius):
    """Перевіряє NodeStatus за день. Повертає (topo.Remarks, [Node]).

    folder: папка Quantum за цей день, поруч з нею папки за інші дні;
    live, dropped: {номер: точка} проєктних і випавших ПП або None, якщо списку немає;
    radius: найбільша дозволена відстань ноди від точки топографів, м;
    staked: {номер: точка}, вибиті топографами ПП за ту саму дату, або None; no_staked: що з ними не так.
    """
    found = topo.Remarks()
    found.nodes = []                         # прочитані ноди
    found.classes = []                       # [(група, клас, [(нода, подробиця)] або None)]
    files = find_files(folder)
    if not files:
        found.critical.append((0, f"немає файлу NodeStatus за {day:%d.%m.%Y}"))
        found.skipped.append(f"де стоять ноди: немає файлу NodeStatus за {day:%d.%m.%Y}")
        return found, []
    path = files[0]
    if len(files) > 1:
        found.critical.append((1, f"різні файли NodeStatus за один день: {len(files)}. "
                                  f"Перевірено найновіший, {path.relative_to(folder)}"))
        found.skipped.append("інші файли NodeStatus за цей день: "
                             + ", ".join(str(p.relative_to(folder)) for p in files[1:]))
    try:
        nodes, bad = read(path)
        if not nodes:
            raise mesa.MesaError("жодної ноди не прочитано")
    except (OSError, mesa.MesaError, zipfile.BadZipFile, KeyError, ValueError, IndexError,
            ElementTree.ParseError) as exc:
        if path.stat().st_size:                  # про порожній файл уже є критична помилка
            found.critical.append((0, f"{path.name} не прочитано: {exc}"))
        found.skipped.append(f"де стоять ноди: {path.name} не прочитано")
        return found, []
    if bad:
        found.critical.append((1, f"{path.name}: незрозумілий номер ноди або ПП у рядках "
                                  f"{', '.join(map(str, bad[:10]))}"
                                  + (f" та ще {len(bad) - 10}" if len(bad) > 10 else "")))
        found.skipped.append(f"{path.name}: не прочитано рядків {len(bad)}")

    nodes.sort(key=lambda n: (n.point, n.serial))
    found.nodes = nodes
    points, serials = repeated(n.point for n in nodes), repeated(n.serial for n in nodes)
    found.add("на одному ПП кілька нод", [(n.point, about(n)) for n in nodes if n.point in points])

    def rule(name, items, missing="", critical=True):
        """Клас розміщення: items [(нода, подробиця)] або None, якщо перевірити нема чим."""
        found.classes.append((PLACING, name, items))
        if items is None:
            found.skipped.append(f"{name}: {missing}")
        else:
            found.add(name, [(n.point, detail) for n, detail in items], critical=critical)

    rule("Нода на випавшому ПП", None if dropped is None else
         [(n, about(n)) for n in nodes if n.point in dropped], "немає списку випавших від QC")
    rule("Нода на ПП поза проєктом", None if live is None else
         [(n, about(n)) for n in nodes if n.point not in live and n.point not in (dropped or ())],
         "немає списку живих від QC")
    rule("Нода там, де точку не вибили", None if staked is None else
         [(n, about(n)) for n in nodes if n.point not in staked], no_staked)
    if staked is not None and no_staked:
        found.skipped.append(f"частина вибитих точок: {no_staked}")
    sure, unsure, blind = far_nodes(nodes, staked or {}, radius)
    rule(f"Нода далі {radius} м від точки топо", None if staked is None else sure, no_staked)
    rule("Номер ноди повторюється",
         [(n, about(n)) for n in sorted(nodes, key=lambda n: n.serial) if n.serial in serials])
    yesterday = day - dt.timedelta(days=1)
    before, no_before = yesterday_nodes(folder.with_name(yesterday.isoformat()), yesterday)
    rule(f"Нода на іншому ПП, ніж {yesterday:%d.%m}", None if before is None else
         moved(nodes, before, {**(dropped or {}), **(live or {})}), no_before)
    vanished = None if before is None else lost_reads(nodes, before, day)
    name = f"Зникло зчитування за {yesterday:%d.%m}"
    found.classes.append((LOST, name, vanished))
    if vanished is None:
        found.skipped.append(f"{name}: {no_before}")
    else:
        found.add(name, [(n.point, detail) for n, detail in vanished], critical=True)
    found.add(f"ноди далі {radius} м від точки топографів, але GPS ще не визначився",
              [(n.point, detail) for n, detail in unsure], info=True)
    if blind:
        found.info.append(f"ноди без координат GPS, відстань невідома: {blind}")

    kinds = {name: [] for name in maps.FAILS}
    for node in nodes:
        if kind := fail_class(node):
            kinds[kind].append((node, ", ".join(reasons(node).values()) or "причини у файлі немає"))
    for kind, items in kinds.items():
        name = maps.FAILS[kind][0]
        found.classes.append((STATUS, name, items))
        found.add(f"Нода з помилкою, {name}", [(n.point, f"{n.serial}, {d}") for n, d in items])

    pulled = [n.pulled for n in nodes if n.pulled]
    if not any(p.date() == day for p in pulled):
        last = f"останній {max(pulled):%d.%m.%Y %H:%M}" if pulled else "дат немає"
        found.notes.append(f"{path.name}: жодного Pull time за {day:%d.%m.%Y}, {last}")
    found.add("неможлива дата Deployment time",
              [(n.point, about(n)) for n in nodes
               if not n.deployed or not dt.date(day.year - 1, 1, 1) <= n.deployed.date() <= day],
              info=True)
    found.info.append(f"перевірено {path.name}: нод {len(nodes)}")
    if live:
        placed = len({n.point for n in nodes} & set(live))
        found.info.append(f"ноди є на {placed} з {len(live)} проєктних ПП")
        if staked is not None:
            empty = len((staked.keys() & set(live)) - {n.point for n in nodes})
            found.info.append(f"вибиті проєктні ПП, яких немає в NodeStatus: {empty}")
    found.done = True
    return found, nodes
