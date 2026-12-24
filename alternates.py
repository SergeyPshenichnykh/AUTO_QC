# -*- coding: utf-8 -*-
"""Копія проєкту MESA з координатами топозагону через альтернативні координати.

MESA тримає іменовані набори координат у файлах .atr (ПП) і .ats (ПЗ), а поточні
координати у .sta і .sor. Копія отримує набір з топоданими, резервний набір
з координатами проєкту, і лише після цього топодані стають поточними. Формат
визначено за проєктами від 17 до 23.12.2026; якщо він інший, копія не створюється.
"""
import hashlib
import json
import shutil
import struct
from collections import defaultdict

import mesa

PREFIX = "SEC_ATT_"
ABSENT = (struct.unpack("<d", b"\xff" * 6 + b"\xef\x7f")[0],) * 3   # немає координат
MANIFEST = "AUTO_QC.json"                 # з чого зроблено копію
# вид: (файл точок, файл атрибутів, лічильник, довжина запису, поле X, поле ознак, назва в наборі)
PARTS = {"RPs": (".sta", ".atr", "NUMSTA", 168, 1, 33, "RCV"),
         "SPs": (".sor", ".ats", "NUMSOR", 216, 10, 45, "SRC")}


class Attributes:
    """Файл .atr або .ats: прості атрибути лишаються як є, набори координат розбираються."""

    def __init__(self, path, count):
        raw, at = path.read_bytes(), 20
        broken = mesa.MesaError(f"невідома будова файлу {path.name}")

        def text():
            nonlocal at
            size, = struct.unpack_from("<i", raw, at)
            if not 0 < size < 1000:
                raise broken
            at += 4 + size
            return raw[at - size:at]
        try:
            # flag буває 0 або 1, на будову файлу не впливає, тому зберігаємо його без змін
            self.version, total, plain, sets, self.flag = struct.unpack_from("<5i", raw)
            if self.version != 2 or total != count or self.flag not in (0, 1):
                raise broken
            self.shown, self.plain, width = text(), [], 0
            for _ in range(plain):
                name, (kind,) = text(), struct.unpack_from("<i", raw, at)
                at += 4
                if kind not in (0, 1):
                    raise broken
                width += 4 if kind else 8
                self.plain.append((name, kind))
            names = [text().decode("latin-1") for _ in range(sets)]
        except struct.error:
            raise broken
        if len(raw) - at != count * (width + 24 * sets):
            raise broken
        self.values = raw[at:at + count * width]
        at += count * width
        size = 24 * count
        self.sets = {name: list(struct.iter_unpack("<3d", raw[at + i * size:at + (i + 1) * size]))
                     for i, name in enumerate(names)}
        self.count = count

    def pack(self):
        def text(value):
            return struct.pack("<i", len(value)) + value
        out = [struct.pack("<5i", self.version, self.count, len(self.plain), len(self.sets), self.flag),
               text(self.shown)]
        out += [text(name) + struct.pack("<i", kind) for name, kind in self.plain]
        out += [text(name.encode("latin-1")) for name in self.sets]
        out.append(self.values)
        out += [struct.pack("<3d", *row) for rows in self.sets.values() for row in rows]
        return b"".join(out)


def fingerprint(project, staked):
    """Відбиток вхідних даних: ті самі дані не потребують нової копії."""
    digest = hashlib.sha256()
    for path in sorted(project.parent.iterdir()):
        if path.is_file():
            digest.update(path.name.encode("utf-8") + b"\0" + path.read_bytes())
    for kind in sorted(staked):
        digest.update(repr((kind, sorted(staked[kind].items()))).encode("utf-8"))
    return digest.hexdigest()


def is_current(folder, mark):
    try:
        return json.loads((folder / MANIFEST).read_text(encoding="utf-8")).get("inputs") == mark
    except (OSError, ValueError, AttributeError):
        return False


def same_place(first, second):
    return all(abs(a - b) < 0.006 for a, b in zip(first, second))


def apply(project, kind, points, date):
    """Вносить точки топозагону в один вид пунктів; повертає рядок для звіту."""
    suffix, extra, counter, length, x, flags, short = PARTS[kind]
    rows = [list(r) for r in mesa.records(project, suffix, counter, length)]
    data = Attributes(project.with_suffix(extra), len(rows))
    current = [(r[x] / 100, r[x + 1] / 100, r[x + 2] / 100) for r in rows]

    where = defaultdict(list)
    for i, r in enumerate(rows):
        if r[0] in points:
            where[r[0]].append(i)
    chosen, unclear = {}, []
    for number, found in where.items():
        if len(found) > 1:                    # номер повторюється: беремо єдиний активний
            found = [i for i in found if rows[i][flags] & 1]
        if len(found) == 1:
            chosen[found[0]] = points[number]
        else:
            unclear.append(number)

    backup = f"{PREFIX}BACKUP_{short}_PRIMARY"
    if backup in data.sets and not all(map(same_place, data.sets[backup], current)):
        backup += f"_{date}"                  # наявний бекап зберігає інші координати
    data.sets[backup] = current
    name = f"{PREFIX}{kind}_ALL_{date}"
    data.sets[name] = [chosen[i][:3] if i in chosen else ABSENT for i in range(len(rows))]
    changed = 0
    for i, p in chosen.items():
        place = [round(v * 100) for v in p[:3]]
        changed += rows[i][x:x + 3] != place
        rows[i][x:x + 3] = place

    project.with_suffix(extra).write_bytes(data.pack())
    project.with_suffix(suffix).write_bytes(
        b"".join(struct.pack(f"<{length // 4}i", *r) for r in rows))
    note = f"{name[len(PREFIX):]}: точок {len(chosen)}, з них координати змінилися {changed}, бекап {backup[len(PREFIX):]}"
    if missing := points.keys() - where.keys():
        note += f", немає в проєкті {len(missing)}"
    if unclear:
        note += f", пропущено через повтор номера {', '.join(map(mesa.label, sorted(unclear)))}"
    return note


def verify(project, copy, staked, date):
    """Перечитує копію: змінитися мали лише координати точок топозагону."""
    for kind, points in staked.items():
        suffix, extra, counter, length, x, _, _ = PARTS[kind]
        old = list(mesa.records(project, suffix, counter, length))
        new = list(mesa.records(copy, suffix, counter, length))
        before = Attributes(project.with_suffix(extra), len(old))
        after = Attributes(copy.with_suffix(extra), len(new))
        topo_set = after.sets[f"{PREFIX}{kind}_ALL_{date}"]
        backups = [s for name, s in after.sets.items() if name.startswith(f"{PREFIX}BACKUP_")]
        place = [tuple(v / 100 for v in r[x:x + 3]) for r in old]
        fine = (before.values == after.values and before.plain == after.plain
                and (before.flag, before.shown) == (after.flag, after.shown)
                and all(after.sets.get(name) == rows for name, rows in before.sets.items())
                and any(all(map(same_place, s, place)) for s in backups))
        for a, b, alternative in zip(old, new, topo_set):
            target = b[x:x + 3] == a[x:x + 3]
            if alternative != ABSENT:
                target = (alternative == tuple(points[a[0]][:3])
                          and same_place([v / 100 for v in b[x:x + 3]], alternative))
            fine = fine and target and a[:x] == b[:x] and a[x + 3:] == b[x + 3:]
        if not fine:
            raise mesa.MesaError(f"перевірка копії не пройшла ({kind})")


def create(project, staked, folder, date, mark):
    """Створює в порожній папці folder копію проєкту; повертає рядки для звіту."""
    shutil.copytree(project.parent, folder)
    copy = folder / project.name
    notes = [apply(copy, kind, points, date) for kind, points in staked.items()]
    verify(project, copy, staked, date)
    (folder / MANIFEST).write_text(json.dumps({"inputs": mark}), encoding="utf-8")
    return notes
