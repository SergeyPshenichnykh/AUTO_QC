# -*- coding: utf-8 -*-
"""Копія проєкту MESA з координатами топозагону через альтернативні координати.

MESA тримає іменовані набори координат у файлах .atr (ПП) і .ats (ПЗ), а поточні
координати у .sta і .sor. Копія отримує набір із денного файлу топозагону за кожен день
(у ньому лише точки цього дня), набір ALL за вибраний день і останній ALL перед першим денним
файлом, резервний набір з координатами проєкту, і лише після цього поточними стають дані ALL
за вибраний день. Для старішої MESA 17.5.2 з готової копії
робиться друга. Формат
визначено за проєктами від 17 до 24.12.2026; якщо він інший, копія не створюється.
"""
import hashlib
import json
import math
import re
import shutil
import struct
from collections import Counter, defaultdict

import mesa
import xlsx

PREFIX = "SEC_ATT_"
ABSENT = (struct.unpack("<d", b"\xff" * 6 + b"\xef\x7f")[0],) * 3   # немає координат
REAL, WHOLE, TEXT = 0, 1, 3               # типи простих атрибутів, зустрічалися лише ці
NOTHING = -2 ** 31                       # так MESA позначає порожнє ціле значення
TIMES = {"RPs": ".rtr", "SPs": ".str"}  # часові записи MESA 17: день, час і ті самі координати
OLDER = "17.5.2"                          # версія MESA у QC
COMPUTED = {".4da", ".nor"}               # розрахунки, які MESA пише вже під час перегляду
MANIFEST = "AUTO_QC.json"                 # з чого зроблено копію
# вид: (файл точок, файл атрибутів, лічильник, довжина запису, поле X, поле ознак, назва в наборі)
PARTS = {"RPs": (".sta", ".atr", "NUMSTA", 168, 1, 33, "RCV"),
         "SPs": (".sor", ".ats", "NUMSOR", 216, 10, 45, "SRC")}


class Attributes:
    """Файл .atr або .ats: прості атрибути лишаються як є, набори координат розбираються."""

    def __init__(self, path, count):
        raw, at = path.read_bytes(), 20
        broken = mesa.MesaError(f"невідома будова файлу {path.name}")

        def text(empty=False):
            nonlocal at
            size, = struct.unpack_from("<i", raw, at)
            if not (0 if empty else 1) <= size < 1000:
                raise broken
            at += 4 + size
            return raw[at - size:at]
        try:
            # flag буває 0 або 1, на будову файлу не впливає, тому зберігаємо його без змін
            self.version, total, plain, sets, self.flag = struct.unpack_from("<5i", raw)
            if self.version != 2 or total != count or self.flag not in (0, 1):
                raise broken
            self.shown, self.plain = text(), []
            for _ in range(plain):
                name, (kind,) = text(), struct.unpack_from("<i", raw, at)
                at += 4
                if kind not in (REAL, WHOLE, TEXT):
                    raise mesa.MesaError(f"{broken}: атрибут {name.decode('cp1251', 'replace')} "
                                         f"має невідомий тип {kind}")
                self.plain.append((name, kind))
            names = [text().decode("latin-1") for _ in range(sets)]
            # значення йдуть стовпцями: спершу всі пункти першого атрибута, далі другого
            self.columns = []
            for _, kind in self.plain:
                start = at
                if kind == TEXT:              # довжина і сам текст на кожен пункт, буває порожній
                    for _ in range(count):
                        text(empty=True)
                else:
                    at += count * (4 if kind == WHOLE else 8)
                self.columns.append(raw[start:at])
        except struct.error:
            raise broken
        size = 24 * count
        if len(raw) - at != size * sets:
            raise broken
        self.sets = {name: raw[at + i * size:at + (i + 1) * size] for i, name in enumerate(names)}
        self.count = count

    def pack(self):
        def text(value):
            return struct.pack("<i", len(value)) + value
        out = [struct.pack("<5i", self.version, self.count, len(self.plain), len(self.sets), self.flag),
               text(self.shown)]
        out += [text(name) + struct.pack("<i", kind) for name, kind in self.plain]
        out += [text(name.encode("latin-1")) for name in self.sets]
        return b"".join(out + self.columns + list(self.sets.values()))

    def put(self, name, kind, values):
        """Додає простий атрибут або оновлює наявний з такою назвою; None - значення немає."""
        name = name.encode("latin-1")
        if kind == WHOLE:
            column = struct.pack(f"<{self.count}i", *(NOTHING if v is None else v for v in values))
        else:
            texts = [(v or "").encode("latin-1") for v in values]
            column = b"".join(struct.pack("<i", len(v)) + v for v in texts)
        for at, (old, was) in enumerate(self.plain):
            if old == name:
                if was != kind:
                    raise mesa.MesaError(f"атрибут {name.decode('latin-1')} у проєкті має інший тип")
                self.columns[at] = column
                return
        self.plain.append((name, kind))
        self.columns.append(column)

    def drop(self, name):
        """Прибирає простий атрибут; той, який зараз показано на карті, лишається."""
        name = name.encode("latin-1")
        for at, (old, _) in enumerate(self.plain):
            if old == name and name != self.shown:
                del self.plain[at], self.columns[at]
                return


def fields(raw, at, end):
    """Поля запису protobuf між at та end: (номер, вид, початок значення, кінець, ціле значення)."""
    def number():
        nonlocal at
        value = shift = 0
        while True:
            if at >= end or shift > 63:
                raise ValueError("обрізане число")
            byte = raw[at]
            value, shift, at = value | (byte & 127) << shift, shift + 7, at + 1
            if byte < 128:
                return value
    while at < end:
        key = number()
        kind, start, value = key & 7, at, None
        if kind == 0:
            value = number()
        elif kind == 1:
            at += 8
        elif kind == 2:
            size = number()
            start, at = at, at + size
        else:
            raise ValueError(f"невідомий вид поля {kind}")
        if at > end:
            raise ValueError("обрізане поле")
        yield key >> 3, kind, start, at, value


def times(path):
    """Часові записи .str або .rtr: [(рядок пункту, {0|1|2: місце X|Y|Z у файлі}, (X, Y, Z))].

    Файлу немає у версії 16; без записів він має лише номер формату.
    """
    raw, found = path.read_bytes() if path.exists() else b"", []
    try:
        for _, kind, start, end, _ in fields(raw, 0, len(raw)):
            if kind != 2:                     # номер формату
                continue
            record = list(fields(raw, start, end))
            row = next((value for name, kind, _, _, value in record if name == 1 and kind == 0), 0)
            for name, kind, start, end, _ in record:
                if (name, kind) == (1, 0):
                    continue
                if (name, kind) != (2, 2):
                    raise ValueError("невідомий запис")
                for name, kind, start, end, _ in fields(raw, start, end):
                    if (name, kind) != (5, 2):
                        raise ValueError("невідомий період")
                    spots = {name - 4: at for name, kind, at, _, _ in fields(raw, start, end)
                             if kind == 1 and name in (4, 5, 6)}
                    if not {0, 1} <= spots.keys():
                        raise ValueError("період без координат")
                    found.append((row, spots, tuple(    # нульове значення protobuf не записує
                        struct.unpack_from("<d", raw, spots[i])[0] if i in spots else 0.0
                        for i in range(3))))
    except ValueError as exc:
        raise mesa.MesaError(f"невідома будова часових записів {path.name}: {exc}")
    return found


def move_times(path, before, after):
    """Переносить часові записи, що стояли на місці пункту before, на його нове місце after.

    Повертає (скільки записів змінено, скільки стояли в іншому місці й лишилися без змін).
    """
    found, moved, apart = times(path), 0, 0
    if not found:
        return 0, 0
    raw = bytearray(path.read_bytes())
    for row, spots, place in found:
        if row >= len(before):
            raise mesa.MesaError(f"часові записи {path.name} не відповідають пунктам проєкту")
        if not same_place(place, before[row]):
            apart += 1
            continue
        if same_place(place, after[row]):
            continue
        for i, value in enumerate(after[row]):
            if i in spots:
                struct.pack_into("<d", raw, spots[i], value)
            elif value:
                raise mesa.MesaError(f"у часовому записі {path.name} немає висоти")
        moved += 1
    path.write_bytes(raw)
    return moved, apart


def fingerprint(project, history, daily, reasons, more=()):
    """Відбиток вхідних даних: ті самі дані не потребують нової копії. more: решта даних, bytes."""
    digest = hashlib.sha256()
    for path in sorted(project.parent.iterdir()):
        if path.is_file():
            digest.update(path.name.encode("utf-8") + b"\0" + path.read_bytes())
    for part, source in (("all", history), ("day", daily)):
        for kind, days in sorted(source.items()):
            for date, points in sorted(days.items()):
                digest.update(repr((part, kind, date, sorted(points.items()))).encode("utf-8"))
    digest.update(repr(reasons and sorted(reasons.items())).encode("utf-8"))
    if any(times(project.with_suffix(suffix)) for suffix in TIMES.values()):
        digest.update(b"times")               # копії, де ці записи не оновлено, треба перестворити
    for item in more:
        digest.update(hashlib.sha256(item).digest())
    return digest.hexdigest()


def is_current(folder, mark):
    try:
        return json.loads((folder / MANIFEST).read_text(encoding="utf-8")).get("inputs") == mark
    except (OSError, ValueError, AttributeError):
        return False


def same_place(first, second):
    return all(abs(a - b) < 0.006 for a, b in zip(first, second))


def packed(rows):
    return b"".join(struct.pack("<3d", *row) for row in rows)


def unpacked(rows):
    return list(struct.iter_unpack("<3d", rows))


def same_set(first, second):
    return first == second or all(map(same_place, unpacked(first), unpacked(second)))


def add_set(data, name, rows, spare):
    """Додає набір; наявний набір з іншими координатами лишається, новий отримує назву spare."""
    if name in data.sets and not same_set(data.sets[name], rows):
        name = spare
    if name in data.sets and not same_set(data.sets[name], rows):
        raise mesa.MesaError(f"у проєкті вже є інший набір {name[len(PREFIX):]}")
    data.sets.setdefault(name, rows)
    return name


def dated(kind, part, date):
    name = f"{PREFIX}{kind}_{'ALL_' if part == 'all' else ''}{date:%d%m%Y}"
    return name, f"{name}_TOPO"


def choose_sets(history, daily, day):
    """Які набори внести: {вид: [("all" або "day", дата, точки)]}.

    ALL потрібен за вибраний день і за останню дату перед першим денним файлом: точок,
    розбитих до неї, у денних файлах немає. Поки денних файлів не було, лишаються всі ALL.
    """
    chosen = {}
    for kind in sorted(history.keys() | daily.keys()):
        whole, days = history.get(kind, {}), daily.get(kind, {})
        dates = [date for date in sorted(whole) if date != day]
        if days:
            dates = [date for date in dates if date < min(days)][-1:]
        if day in whole:
            dates.append(day)
        chosen[kind] = ([("all", date, whole[date]) for date in dates]
                        + [("day", date, days[date]) for date in sorted(days)])
    return chosen


def match(rows, flags, points):
    """({рядок: точка}, [номери, яких немає в проєкті], [неоднозначні номери]).

    Точки шукаються за номером: кількість і порядок пунктів щодня різні.
    """
    where = defaultdict(list)
    for i, r in enumerate(rows):
        where[r[0]].append(i)
    chosen, missing, unclear = {}, [], []
    for number, point in points.items():
        found = where.get(number, [])
        if len(found) > 1:                    # номер повторюється: беремо єдиний активний
            found = [i for i in found if rows[i][flags] & 1]
        if len(found) == 1:
            chosen[found[0]] = point
        else:
            (unclear if number in where else missing).append(number)
    return chosen, missing, unclear


def apply(project, kind, sets, day):
    """Вносить набори топоданих одного виду пунктів, поточними стають дані ALL за day.

    sets: список з choose_sets. Повертає рядки для звіту.
    """
    suffix, extra, counter, length, x, flags, short = PARTS[kind]
    rows = [list(r) for r in mesa.records(project, suffix, counter, length)]
    data = Attributes(project.with_suffix(extra), len(rows))
    places = [tuple(v / 100 for v in r[x:x + 3]) for r in rows]
    notes, kept, past = [], set(data.sets), {"all": [], "day": []}

    if any(part == "all" and date == day for part, date, _ in sets):
        backup = f"{PREFIX}BACKUP_{short}_PRIMARY"
        # наявний бекап може зберігати інші координати
        backup = add_set(data, backup, packed([v / 100 for v in r[x:x + 3]] for r in rows),
                         f"{backup}_{day:%d%m%Y}")
    for part, date, points in sets:
        chosen, missing, unclear = match(rows, flags, points)
        name, spare = dated(kind, part, date)
        added = add_set(data, name, packed(chosen[i][:3] if i in chosen else ABSENT
                                           for i in range(len(rows))), spare)
        note = f"{added[len(PREFIX):]}: точок {len(chosen)}"
        if added != name:
            note += f" (у проєкті вже є {name[len(PREFIX):]} з іншими даними, його не змінено)"
        elif added in kept:
            note += " (такий набір уже є в проєкті)"
        current = part == "all" and date == day
        if current:
            changed = 0
            for i, p in chosen.items():
                place = [round(v * 100) for v in p[:3]]
                changed += rows[i][x:x + 3] != place
                rows[i][x:x + 3] = place
            note += (f", поточні координати, з них змінилися {changed}, "
                     f"бекап {backup[len(PREFIX):]}")
        if missing:
            note += f", немає в проєкті {len(missing)}"
        if unclear:
            note += ", пропущено через повтор номера " + ", ".join(map(mesa.label, sorted(unclear)))
        # звичайні попередні набори - одним рядком нижче
        if current or added != name or unclear:
            notes.append(note)
        if not current:
            past[part].append((date, len(chosen), added in kept, len(missing)))
    for part, what in (("all", f"{kind}_ALL, наборів за попередні дати"), ("day", f"{kind}, денних наборів")):
        if found := past[part]:
            lacking = max(m for *_, m in found)
            ready = sum(known for _, _, known, _ in found)
            notes.append(f"{what} {len(found)}, від {found[0][0]:%d.%m.%Y} до {found[-1][0]:%d.%m.%Y}, "
                         f"точок у наборі від {min(n for _, n, _, _ in found)} до {max(n for _, n, _, _ in found)}"
                         + (f", уже були в проєкті {ready}" if ready else "")
                         + (f", немає в проєкті до {lacking} точок" if lacking else ""))

    project.with_suffix(extra).write_bytes(data.pack())
    project.with_suffix(suffix).write_bytes(
        b"".join(struct.pack(f"<{length // 4}i", *r) for r in rows))
    timed = project.with_suffix(TIMES[kind])
    moved, apart = move_times(timed, places, [tuple(v / 100 for v in r[x:x + 3]) for r in rows])
    if moved:
        notes.append(f"часові записи {timed.name}: координати оновлено для {moved}")
    if apart:
        notes.append(f"часові записи {timed.name}: {apart} стояли не на місці пункту, їх не змінено")
    return notes


def verify(project, copy, chosen, day):
    """Перечитує копію: змінитися мали лише координати за day, а набори мають бути всі з chosen."""
    for kind, sets in chosen.items():
        suffix, extra, counter, length, x, _, _ = PARTS[kind]
        old = list(mesa.records(project, suffix, counter, length))
        new = list(mesa.records(copy, suffix, counter, length))
        before = Attributes(project.with_suffix(extra), len(old))
        after = Attributes(copy.with_suffix(extra), len(new))
        fine = (before.columns == after.columns and before.plain == after.plain
                and (before.flag, before.shown) == (after.flag, after.shown)
                and all(after.sets.get(name) == rows for name, rows in before.sets.items()))
        repeats = Counter(r[0] for r in old)
        current, target_points = {}, {}
        for part, date, points in sets:
            name, spare = dated(kind, part, date)
            rows = unpacked(after.sets[spare if spare in after.sets else name])
            found = {r[0]: place for r, place in zip(old, rows) if place != ABSENT}
            fine = (fine and all(n in points and same_place(place, points[n][:3])
                                 for n, place in found.items())
                    and all(repeats[n] != 1 for n in points.keys() - found.keys()))
            if part == "all" and date == day:
                target_points = points
                current = {i for i, place in enumerate(rows) if place != ABSENT}
                backup = packed([v / 100 for v in r[x:x + 3]] for r in old)
                fine = fine and any(same_set(rows, backup) for name, rows in after.sets.items()
                                    if name.startswith(f"{PREFIX}BACKUP_"))
        was, now = times(project.with_suffix(TIMES[kind])), times(copy.with_suffix(TIMES[kind]))
        fine = fine and len(was) == len(now)
        for (row, _, first), (same, _, second) in zip(was, now):
            stood = same_place(first, [v / 100 for v in old[row][x:x + 3]])
            fine = fine and row == same and same_place(
                second, [v / 100 for v in new[row][x:x + 3]] if stood else first)
        for i, (a, b) in enumerate(zip(old, new)):
            target = (same_place([v / 100 for v in b[x:x + 3]], target_points[a[0]][:3])
                      if i in current else b[x:x + 3] == a[x:x + 3])
            fine = fine and target and a[:x] == b[:x] and a[x + 3:] == b[x + 3:]
        if not fine:
            raise mesa.MesaError(f"перевірка копії не пройшла ({kind})")


def journal(history, reasons, day):
    """Таблиця внесення координат: рядок на кожну появу або зміну пункту.

    Набір у MESA тримає лише назву та X, Y, Z, тому код, зсув і причина записуються сюди.
    reasons: {номер: (причина, дата)} з Bias за day або None, якщо Bias немає.
    """
    book = {}
    for kind, days in sorted(history.items()):
        rows, last = [], {}
        for date, points in sorted(days.items()):
            events = []
            for number, p in points.items():
                was = last.get(number)
                if was == p:
                    continue
                shift = rise = ""
                if was is None:
                    event = "внесено"
                else:
                    shift, rise = round(math.dist(was[:2], p[:2]), 2), round(p.z - was.z, 2)
                    event = ", ".join(filter(None, ("змінено координати" if was[:3] != p[:3] else "",
                                                    "змінено код" if was.code != p.code else "")))
                events.append((number, event, p, shift, rise))
            events += [(n, "прибрано з файлу", last[n], "", "") for n in last.keys() - points.keys()]
            for number, event, p, shift, rise in sorted(events, key=lambda e: e[0]):
                why, when = ("НЕМАЄ BIAS", "") if reasons is None else reasons.get(number, ("", None))
                rows.append((*mesa.split(number), f"{date:%d.%m.%Y}", event, p.x, p.y, p.z, p.code,
                             shift, rise, why, f"{when:%d.%m.%Y}" if when else ""))
            last = points
        rows.sort(key=lambda r: r[:2])        # дати одного пункту лишаються за порядком
        book[kind] = [("Лінія", "Пікет", "Дата файлу", "Подія", "X", "Y", "Z", "Код",
                       "Зсув від попередніх, м", "Зміна висоти, м",
                       f"Причина з Bias за {day:%d.%m.%Y}", "Дата в Bias"), *rows]
    return book


def create(project, history, daily, reasons, folder, day):
    """Створює в порожній папці folder копію проєкту; повертає рядки для звіту.

    history: файли ALL за дні по day, daily: денні файли, {вид: {дата: точки}}.
    """
    chosen = choose_sets(history, daily, day)
    shutil.copytree(project.parent, folder)
    copy = folder / project.name
    notes = [note for kind, sets in chosen.items() for note in apply(copy, kind, sets, day)]
    verify(project, copy, chosen, day)
    table = folder / f"TOPO_HISTORY_{day:%d%m%Y}.xlsx"
    xlsx.write(table, journal(history, reasons, day))
    notes.append(f"коди, зсуви та причини за днями: {table.name} у папці копії")
    return notes


def sign(folder, mark):
    """Опис копії пишеться останнім: за ним видно, що копія ціла і з яких вона даних."""
    (folder / MANIFEST).write_text(json.dumps({"inputs": mark}), encoding="utf-8")


def version(project):
    """Версія MESA, у якій зберегли проєкт: «17.8.8», або порожньо, якщо її не записано."""
    path = project.with_suffix(".xml")
    found = path.exists() and re.search(rb"<Version>([\d.]+)</Version>", path.read_bytes())
    return found[1].decode() if found else ""


def opens_in_older(project):
    """Чи відкриє MESA OLDER цей проєкт без окремої копії."""
    def numbers(text):
        return [int(n) for n in text.split(".") if n]
    return 0 < len(numbers(version(project))) and numbers(version(project)) <= numbers(OLDER)


def make_older(project, folder):
    """Копія проєкту 17.8.8 для MESA 17.5.2: міняються лише чотири позначки версії.

    Самі дані в обох версіях записано однаково, часові записи джерел зберігаються.
    """
    changes = {".mesa": (rb"(VERSION\s+601\.7)3\b", rb"\g<1>2"),
               ".xml": (re.escape(f"<Version>{version(project)}</Version>".encode()),
                       f"<Version>{OLDER}</Version>".encode()),
               ".str": (rb"\A\x08\x03", b"\x08\x02"), ".rtr": (rb"\A\x08\x03", b"\x08\x02")}
    ready = {}
    for suffix, (old, new) in changes.items():
        path = project.with_suffix(suffix)
        ready[path.name], count = re.subn(old, new, path.read_bytes() if path.exists() else b"")
        if count != 1:
            raise mesa.MesaError(f"невідома версія проєкту {version(project)}: файл {path.name}")
    shutil.copytree(project.parent, folder)
    for name, raw in ready.items():
        (folder / name).write_bytes(raw)


def saved_later(folder):
    """Чи зберігали копію в MESA після створення: опис копії програма пише останнім.

    Якщо копію лише відкривали, MESA додає файли розрахунків; це не зміна проєкту.
    """
    try:
        made = (folder / MANIFEST).stat().st_mtime
    except OSError:
        return True
    return any(p.stat().st_mtime > made + 2 for p in folder.iterdir()
               if p.suffix.lower() not in COMPUTED)
