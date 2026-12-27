# -*- coding: utf-8 -*-
"""Втрачене й пошкоджене обладнання за переліком Quantum: читання, звірка, числа для дейліка.

Файл Project_MISSING_<дата>.xlsx накопичувальний. Аркуш Missing: одна втрата в рядку, там само
позначка «Declared Found» і дата, коли ноду знайшли. Аркуш Damage: пошкоджені ноди. Аркуш Lost
веде Quantum без номерів ПП, тому на карту він не йде.
"""
import re
import unicodedata
from collections import namedtuple

import mesa
import topo
import xlsx

# графа переліку: початок її назви малими літерами
MISSING = {"node": "serial", "point": "line & flag", "date": "date of missing",
           "declared": "declared in daily report", "mark": "declared found", "found": "date of found"}
DAMAGE = {"node": "serial", "point": "line & flag", "date": "date of damage",
          "declared": "declared in daily report"}

# place: аркуш і рядок; node: номер ноди як у NodeStatus або ''; date: коли сталося, або None;
# declared: коли внесено в рапорт, або None; state: missed чи damaged; returned: чи знайдено;
# found: дата, коли знайшли, або None
Item = namedtuple("Item", "place node point date declared state returned found")


def is_list(name):
    """Чи це перелік втрат від Quantum."""
    name = name.rsplit("/", 1)[-1].lower()
    return name.endswith(".xlsx") and not name.startswith("~$") and "missing" in name


def plain(value):
    """Текст клітинки без зайвих пробілів; 13565153.0 -> '13565153'."""
    if isinstance(value, float) and value.is_integer():
        value = int(value)
    return re.sub(r"\s+", " ", unicodedata.normalize("NFC", str(value))).strip()


def serial(text):
    """Номер ноди як у NodeStatus: 210573 -> 'Q00210573'; 'Unknown' -> ''."""
    number = re.fullmatch(r"[Qq]?0*(\d+)", text)
    return f"Q{int(number[1]):08d}" if number else ""


def read(path):
    """Перелік -> ([Item], [рядки, які не вдалося зрозуміти], скільки записів на аркуші Lost)."""
    book = {plain(name).lower(): rows for name, rows in xlsx.read(path).items()}
    items, bad = [], []
    for sheet, columns, state in (("Missing", MISSING, "missed"), ("Damage", DAMAGE, "damaged")):
        rows = book.get(sheet.lower())
        if not rows:
            raise mesa.MesaError(f"{path.name}: немає аркуша {sheet}")
        names = {plain(v).lower(): at for at, v in rows[0].items()}
        at = {key: next((i for name, i in names.items() if name.startswith(word)), None)
              for key, word in columns.items()}
        if missing := [columns[key] for key, i in at.items() if i is None]:
            raise mesa.MesaError(f"{path.name}, аркуш {sheet}: немає граф: {', '.join(missing)}")
        for number, row in enumerate(rows[1:], 2):
            cells = {key: row.get(i, "") for key, i in at.items()}
            if not plain(cells["node"]) and not plain(cells["point"]):
                continue
            date, declared, found = (xlsx.as_date(cells.get(key, "")) for key in ("date", "declared", "found"))
            point = plain(cells["point"]).replace(" ", "")
            place = f"аркуш {sheet}, рядок {number}"
            if not point.isdigit() or not (date or declared):
                bad.append(place)
                continue
            items.append(Item(place, serial(plain(cells["node"])), int(point), date, declared, state,
                              bool(found or plain(cells.get("mark", ""))), found))
    lost = sum(1 for row in book.get("lost", ()) if any(plain(v) for v in row.values()))
    return items, bad, lost


def since(item):
    """День, за який втрату рахує дейлік: коли її внесли в рапорт, інакше коли вона сталася."""
    return item.declared or item.date


def missing_on(item, day):
    """Чи ноду на кінець дня ще не повернули; знайдена без дати вважається повернутою."""
    return since(item) <= day and not (item.returned and (item.found is None or item.found <= day))


def on_day(items, day):
    """Шари карти на кінець дня: {шар: [Item]}.

    missed, damaged - досі втрачені й пошкоджені; missed_day, damaged_day - з них за цей день;
    found - знайдені за цей день, на карті там, де їх загубили.
    """
    layers = {state: [i for i in items if i.state == state and missing_on(i, day)] for state in ("missed", "damaged")}
    for state in ("missed", "damaged"):
        layers[f"{state}_day"] = [i for i in layers[state] if since(i) == day]
    layers["found"] = [i for i in items if i.found == day]
    return layers


def by_days(items, day):
    """Числа для дейліка: {дата: [не знайдено, пошкоджено, знайдено]} до дня day включно.

    Дні ті самі, що на карті, тож втрачене мінус знайдене дорівнює показаному на ній.
    """
    counts = {}
    for item in items:
        lost, found = since(item), None
        if item.returned or item.found:         # знайдену без дати карта від початку вважає повернутою
            found = max(item.found or lost, lost)
        for date, place in ((lost, 0 if item.state == "missed" else 1), (found, 2)):
            if date and date <= day:
                counts.setdefault(date, [0, 0, 0])[place] += 1
    return counts


def check(items, day, nodes, before, no_before, project):
    """Звіряє перелік з NodeStatus і проєктом. Повертає topo.Remarks.

    nodes: [Node] за цей день або None; before: [Node] за вчора або None, no_before: чому їх немає;
    project: номери живих і випавших ПП. Де стояла нода, перевіряємо в день втрати, за
    вчорашнім файлом: пізніше її місце займає інша.
    """
    found, head = topo.Remarks(), "Втрачене обладнання: "
    items = [i for i in items if since(i) <= day]

    def about(item):
        return f"{item.node or 'номера ноди немає'}, {item.place}, {(item.date or item.declared):%d.%m.%Y}"

    def add(text, chosen):
        found.add(head + text, [(i.point, about(i)) for i in chosen])
    add("ПП немає в проєкті", [i for i in items if i.point not in project])
    add("немає номера ноди", [i for i in items if not i.node])
    add("втрату не внесено в рапорт (Not declared)", [i for i in items if not i.declared])
    add("знайдено, але немає дати", [i for i in items if i.returned and not i.found])
    add("знайдено раніше, ніж втрачено", [i for i in items if i.found and i.date and i.found < i.date])
    open_items, seen, twice = [i for i in items if missing_on(i, day)], set(), []
    for item in open_items:
        if (key := (item.state, item.node or item.point)) in seen:
            twice.append(item)
        seen.add(key)
    add("повторний запис про ту саму ноду", twice)

    if nodes is None:
        found.skipped.append("чи не працюють втрачені ноди: немає придатного NodeStatus")
    else:
        latest = {}                          # {номер ноди: (остання дата, нода)}
        for node in nodes:
            when = max((d.date() for d in (node.pulled, node.deployed) if d and d.date() <= day), default=None)
            if when and (node.serial not in latest or when > latest[node.serial][0]):
                latest[node.serial] = when, node
        alive = []
        for item in open_items:
            when, node = latest.get(item.node, (None, None))
            if when and when > (item.date or item.declared):
                alive.append((item.point, f"{about(item)}; у NodeStatus нода стоїть на ПП "
                                          f"{mesa.label(node.point)}, остання дата {when:%d.%m.%Y}"))
        found.add(head + "ноду не позначено знайденою, а вона знову працює", alive)

    fresh = [i for i in items if i.state == "missed" and (i.date or i.declared) == day and i.node]
    if fresh and before is None:
        found.skipped.append(f"де стояло обладнання, втрачене за {day:%d.%m.%Y}: {no_before}")
    elif fresh:
        at = {}
        for node in before:
            at.setdefault(node.serial, set()).add(node.point)
        wrong = [(i.point, f"{about(i)}; учора в NodeStatus: "
                           + (", ".join(map(mesa.label, sorted(at.get(i.node, ())))) or "немає у файлі"))
                 for i in fresh if i.point not in at.get(i.node, ())]
        found.add(head + "нода не стояла на цьому ПП", wrong)
    return found
