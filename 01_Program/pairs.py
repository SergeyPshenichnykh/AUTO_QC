# -*- coding: utf-8 -*-
"""Дві папки сервера з тими самими даними: зведення в один список файлів.

Тут лише розрахунок: модуль до сервера не звертається.
Імена всюди такі, як їх передає сервер (latin-1); для порівняння їх декодує show().
"""
import datetime as dt
import re

SAME_TIME = 2                            # секунди: такий різнобій часу не вважаємо різницею
FULL_DATE = re.compile(r"(?<!\d)(?:(20\d\d)[-_. ]?(\d\d)[-_. ]?(\d\d)"
                       r"|(\d\d)[-_. ]?(\d\d)[-_. ]?(20\d\d))(?!\d)")


def as_date(found):
    y, m, d = (found[1], found[2], found[3]) if found[1] else (found[6], found[5], found[4])
    try:
        return dt.date(int(y), int(m), int(d)).isoformat()
    except ValueError:
        return ""


class Names:
    """Розпізнає папки місяців і днів, щоб зіставляти по-різному названі папки."""

    def __init__(self, show, months):
        self.show = show
        self.months = [re.compile(rf"(?:\d\d[-_. ]+)?(?:{m})[^\W\d_]*(?:[-_. ]*20\d\d)?", re.I)
                       for m in months]
        self.known = {}

    def part(self, wire):
        """(вид, значення): ("month", 11), ("day", "2026-11-24") або ("name", текст)."""
        if wire not in self.known:
            text = self.show(wire)
            month = next((i for i, p in enumerate(self.months, 1) if p.fullmatch(text)), 0)
            day = FULL_DATE.fullmatch(text)
            self.known[wire] = (("month", month) if month else
                                ("day", as_date(day)) if day and as_date(day) else
                                ("name", text.casefold()))
        return self.known[wire]

    def key(self, relative):
        """Однаковий для того самого файлу в обох папках.

        Папка місяця не враховується, якщо далі в шляху є повна дата.
        """
        *folders, name = relative.split("/")
        parts = [self.part(f) for f in folders]
        dated = any(kind == "day" for kind, _ in parts) or self.day(relative)
        return (*(p for p in parts if not (dated and p[0] == "month")),
                ("name", self.show(name).casefold()))

    def day(self, relative):
        """Повна дата: найглибша папка дня, інакше дата в назві файлу."""
        *folders, name = relative.split("/")
        for folder in reversed(folders):
            if self.part(folder)[0] == "day":
                return self.part(folder)[1]
        found = FULL_DATE.search(self.show(name))
        return as_date(found) if found else ""


def below(root, path):
    return path[len(root.rstrip("/")) + 1:]


def folder_tree(files, root):
    tree = {}
    for f in files:
        level = tree
        for folder in below(root, f["path"]).split("/")[:-1]:
            level = level.setdefault(folder, {})
    return tree


def place(relative, tree, names, empty=False):
    """Де цей файл лежав би в другій папці, з її власними назвами місяців і днів.

    empty: у другій папці ще немає жодного файлу, тож її поділ невідомий.
    """
    *folders, name = relative.split("/")
    level, out = tree, []
    day = names.day(relative)
    if day and not any(names.part(f)[0] == "month" for f in folders):
        # друга папка ділиться на місяці, а ця ні
        if fits := [f for f in tree if names.part(f) == ("month", int(day[5:7]))]:
            out.append(min(fits))
            level = tree[out[0]]
    for i, folder in enumerate(folders):
        kind = names.part(folder)
        fits = [f for f in level if names.part(f) == kind]
        if folder in level:
            found = folder
        elif fits:
            found = min(fits)
        elif (kind[0] == "month" and not empty and names.day("/".join(folders[i + 1:] + [name]))
              and not any(names.part(f)[0] == "month" for f in level)):
            continue                     # друга папка не ділиться на місяці
        else:
            found = folder
        out.append(found)
        level = level.get(found, {})
    return "/".join(out + [name])


def match(first, second, roots, names):
    """[(файл першої папки або None, файл другої або None, чи це повтор у першій папці)]."""
    groups = {}
    for side, files in enumerate((first, second)):
        for f in files:
            groups.setdefault(names.key(below(roots[side], f["path"])), ([], []))[side].append(f)
    # те саме ім'я за той самий день, але в іншій вкладеній папці
    lonely = {}
    for key, (a, b) in groups.items():
        if not a or not b:
            for side, files in enumerate((a, b)):
                for f in files:
                    if day := names.day(below(roots[side], f["path"])):
                        lonely.setdefault((day, key[-1]), ([], []))[side].append((key, f))
    for a, b in lonely.values():
        if len(a) == len(b) == 1:
            (key, f), (other, g) = a[0], b[0]
            if len(groups[key][0]) == len(groups[other][1]) == 1:
                del groups[key], groups[other]
                groups[key + other] = [f], [g]
    pairs = []
    for a, b in groups.values():
        if a and b:                          # файл може лежати в одній папці кілька разів
            top, best = max(a, key=age), max(b, key=age)
            pairs += [(f, best if f is top else None, f is not top) for f in a]
        elif a:
            pairs += [(f, None, False) for f in a]
        else:                                # повтори мали б на ПК те саме місце
            pairs.append((None, max(b, key=age), False))
    return pairs


def age(item):
    """Для вибору новішого файлу; порожній завжди програє."""
    return bool(item["size"]), item["modified"].timestamp() if item["modified"] else 0


def difference(first, second):
    """Чим відрізняються файли з двох папок; '' якщо розмір і час однакові."""
    parts = []
    if first["size"] != second["size"]:
        parts.append(f"розмір {first['size']} і {second['size']} байт")
    if abs(age(first)[1] - age(second)[1]) > SAME_TIME:
        dates = [f"{f['modified'].astimezone():%d.%m.%Y %H:%M}" if f["modified"] else "невідома"
                 for f in (first, second)]
        parts.append(f"дата {dates[0]} і {dates[1]}")
    return ", ".join(parts)


def merge(first, second, roots, names):
    """Один список файлів з двох папок; якщо файл є в обох, береться новіший.

    "path" - місце в першій папці (за ним файл отримує місце на ПК), "from" - звідки
    читати, "where" - "both", "first" або "second", "differ" - чим відрізняються копії.
    """
    tree, root = folder_tree(first, roots[0]), roots[0].rstrip("/")
    out = []
    for a, b, repeat in match(first, second, roots, names):
        path = a["path"] if a else f"{root}/{place(below(roots[1], b['path']), tree, names, not first)}"
        best = max((f for f in (a, b) if f), key=age)
        out.append({**best, "path": path, "from": best["path"],
                    "where": "both" if repeat or a and b else "first" if a else "second",
                    "differ": difference(a, b) if a and b else ""})
    out.sort(key=lambda f: f["path"])
    return out
