# -*- coding: utf-8 -*-
"""Перевірка щоденних файлів топозагону: RPs/SPs за день і ALL, Daily_report, Bias."""
import datetime as dt
import math
import re
import zipfile
from collections import namedtuple
from xml.etree import ElementTree

import mesa
import xlsx

Staked = namedtuple("Staked", "x y z code")
NOTICE = 1                                # м: менші розбіжності з проєктом не показуються
CODES = {"S": "V1", "E": "E1"}            # код у файлі топозагону -> код у проєкті MESA
KINDS = (("SPs", "ПЗ", "S"), ("RPs", "ПП", "R"))
# стовпці аркуша Топо_Survey: (номер, початок назви у шапці)
DAILY = {"RPs": {"new": (4, "Пікетів в день"), "again": (10, "Перекоординація ПП"),
                 "total": (8, "Пікетів за проект")},
         "SPs": {"new": (15, "Пікетів за день"), "again": (22, "Перекоординація ПЗ"),
                 "total": (19, "Пікетів за проект")}}
# перезнімання ПЗ топозагін пише лише в примітці Daily_report, графи в нього порожні
# у двох порядках слів: «Пере зйомка ПЗ - 4 пк» і «4 пк пере зйомка ПЗ» (без крапки між ними,
# інакше число належить попередньому реченню)
REDONE_SP = r"(?:Пере\s*зйомка|Зміщення|Перекоординація)\s+ПЗ"
MOVED_SP = re.compile(rf"{REDONE_SP}[^.]*?-\s*(\d+)\s*пк|(\d+)\s*пк\s+{REDONE_SP}(?!\s*-)", re.I)


BEYOND = {                                # таблиця точок поза допуском: шапки аркушів
    "SPs": ("Лінія", "Пікет", "Дата розбивки", "Розбито цього дня",
            "X ідеальна", "Y ідеальна", "X у проєкті", "Y у проєкті", "X топо", "Y топо",
            "Уздовж лінії ПЗ, м", "Упоперек лінії ПЗ, м",
            "Перевищення вздовж, м", "Перевищення впоперек, м",
            "Код топо", "Причина з Bias", "Дата в Bias"),
    "RPs": ("Лінія", "Пікет", "Дата розбивки", "Розбито цього дня",
            "X ідеальна", "Y ідеальна", "X у проєкті", "Y у проєкті", "X топо", "Y топо",
            "Відстань від ідеальної, м", "Перевищення радіуса, м",
            "Код топо", "Причина з Bias", "Дата в Bias")}


REMOVE = ("Лінія", "Пікет", "Номер", "X топо", "Y топо", "Z топо", "У файлах топозагону",
          "Розбито цього дня", "Дата розбивки", "Запис про випадання в Bias", "Дата в Bias")


class Remarks:
    """Зауваження, рядки «до відома» і повна таблиця для CSV."""

    def __init__(self):
        self.notes, self.info, self.table = [], [], []
        self.remove = []                     # ПП на видалення з постплота, перший рядок - шапка
        self.lost = []                       # ПП з аркушів Bias «Випавші_R»
        self.beyond = {}                     # {назва аркуша: рядки} точок поза допуском
        self.skipped = []                    # чого не перевірено і чому
        self.no_bias = ""                    # чому немає даних Bias
        self.critical = []                   # [(0 - немає файлу, 1 - інше, текст)]
        self.far = {}                        # {вид: номери пунктів поза допуском}
        self.no_lost = ""                    # чому немає списку випавших ПП з Bias
        self.done = False                    # чи був хоч один файл з пунктами

    def add(self, text, items, info=False, critical=False):
        """items: [(номер, подробиця)]; порожній список нічого не додає."""
        if not items:
            return
        shown = "; ".join(mesa.label(n) + (f" ({more})" if more else "") for n, more in items[:10])
        rest = f" та ще {len(items) - 10}, повний список у CSV" if len(items) > 10 else ""
        line = f"{text}: {len(items)}. {shown}{rest}"
        if critical:
            self.critical.append((1, line))
        else:
            (self.info if info else self.notes).append(line)
        self.table.extend((text, mesa.label(n), more) for n, more in items)


# топографи інколи пишуть дату з крапками, гублять «.txt» або псують його:
# SPs_ALL_12.12.2026, RPS_ALL_11.12.2026.txt.2026, SPs_15122026,txt
STAKED_NAME = re.compile(r"([RS]Ps)_(ALL_)?(?:.*\.txt|\d\d\.?\d\d\.?\d{4}(?:\W*txt\W*\d*)?)$", re.I)


def find_files(folder):
    """{('RPs', 'day'|'all'): шлях, 'daily': шлях, 'bias': шлях}; повтори теж повертає."""
    found, twice = {}, []
    for path in sorted(p for p in folder.rglob("*") if p.is_file()):
        if m := STAKED_NAME.match(path.name):
            key = (m[1][0].upper() + "Ps", "all" if m[2] else "day")
        elif re.match(r"daily.*\.xlsx$", path.name, re.I):
            key = "daily"
        elif re.match(r"bias.*\.xlsx$", path.name, re.I):
            key = "bias"
        else:
            continue
        if key in found:
            twice.append(path.name)
        found.setdefault(key, path)
    return found, twice


def read_staked(path):
    """Файл RPs/SPs -> ({номер: Staked}, [повтори], [незрозумілі рядки])."""
    points, twice, bad = {}, [], []
    for at, row in enumerate(path.read_text(encoding="cp1251", errors="replace").splitlines(), 1):
        if not row.strip():
            continue
        try:
            number, x, y, z, code = row.split()
            number, point = int(number), Staked(float(x), float(y), float(z), code.upper())
        except ValueError:
            bad.append(at)
            continue
        if number in points:
            twice.append(number)
        points[number] = point
    return points, twice, bad


def history(root, day):
    """Топодані на ПК за дні до day: ({вид: {дата: точки}}, [чого немає або не прочитано]).

    День без файлу лишається без даних, дані іншої дати замість нього не беруться.
    """
    found, notes = {}, []
    for folder in sorted(root.glob("20??-??-??")):
        try:
            date = dt.date.fromisoformat(folder.name)
        except ValueError:
            continue
        if date >= day:
            break
        files, twice = find_files(folder)
        for kind in ("RPs", "SPs"):
            if not (path := files.get((kind, "all"))):
                continue
            stated = re.search(r"(\d\d)\.?(\d\d)\.?(\d{4})", path.name)
            if stated and "".join(stated.groups()) != f"{date:%d%m%Y}":
                notes.append(f"{date:%d.%m.%Y}: у назві {path.name} інша дата, файл не взято")
                continue
            points, repeated, bad = read_staked(path)
            if points:
                found.setdefault(kind, {})[date] = points
            if any(n.lower().startswith(f"{kind}_all".lower()) for n in twice):
                notes.append(f"{date:%d.%m.%Y}: кілька файлів {kind}_ALL, взято {path.name}")
            if bad:
                notes.append(f"{path.name}: незрозумілих рядків {len(bad)}, їх пропущено")
            if repeated:
                notes.append(f"{path.name}: номери повторюються, взято останній рядок: "
                             + ", ".join(map(mesa.label, sorted(set(repeated))[:10])))
    for kind, days in found.items():
        first = min(days)
        gaps = [first + dt.timedelta(n) for n in range((day - first).days)]
        if gaps := [f"{date:%d.%m}" for date in gaps if date not in days]:
            notes.append(f"немає {kind}_ALL, набору за ці дні не буде: {', '.join(gaps)}")
    return found, notes


def day_reasons(folder):
    """Причини зміщень з Bias за день або None, якщо його немає чи він пошкоджений."""
    path = find_files(folder)[0].get("bias")
    try:
        return bias_reasons(xlsx.read(path))[0] if path else None
    except (OSError, mesa.MesaError, zipfile.BadZipFile, KeyError, ValueError, IndexError,
            ElementTree.ParseError):
        return None


def whole_number(value):
    text = str(value).strip()
    return int(float(text)) if re.fullmatch(r"\d{7,9}(\.0)?", text) else None


def bias_reasons(book):
    """{номер: (причина, дата)} з аркушів зміщень і {номер: дата} з аркуша заміни коду."""
    reasons, replaced = {}, {}
    for name, rows in book.items():
        for row in rows:
            number = next((n for v in row.values() if (n := whole_number(v))), None)
            if number is None:
                continue
            if "заміна" in name.lower():
                replaced[number] = next((d for v in row.values() if (d := xlsx.as_date(v))), None)
            elif "зміщення" in name.lower():
                words = [v.strip() for v in row.values()
                         if isinstance(v, str) and len(v.strip()) > 2 and not whole_number(v)
                         and not xlsx.as_date(v)]
                date = next((d for v in row.values() if (d := xlsx.as_date(v))), None)
                reasons[number] = (words[0] if words else "без причини", date)
    return reasons, replaced


def bias_lost(book):
    """{номер: (аркуш, причина, дата)} з аркушів «Випавші_R», основний має перевагу."""
    lost = {}
    for name, rows in sorted(book.items(), key=lambda s: "тимчасово" in s[0].lower()):
        if not name.lower().startswith("випавші_r"):
            continue
        for row in rows:
            if number := whole_number(row.get(0, "")):
                reason = str(row.get(3) or "").strip() or "без причини"
                lost.setdefault(number, (name, reason, xlsx.as_date(row.get(4))))
    return lost


def removals(everything, today, dropped, names, lost, when, blank):
    """ПП, які випали з проєкту, але лишилися в постплоті топозагону: шапка і рядки."""
    rows = [REMOVE]
    for number in sorted(everything.keys() & dropped):
        point = everything[number]
        sheet, reason, date = lost.get(number, ("", "", None))
        note = f"{sheet}: {reason}" if sheet else blank
        rows.append((*mesa.split(number), number, *map(float, point[:3]),
                     ", ".join(name for name, points in names.items() if number in points),
                     "так" if number in today else "", when("RPs", number), note, date))
    return rows


def moved_sources(row):
    """Скільки ПЗ перезнято за приміткою в рядку Daily_report; спільне для карт і дейліка."""
    return sum(int(m[1] or m[2]) for m in MOVED_SP.finditer(str(row.get(24, ""))))


def daily_row(book, day):
    """Рядок Daily_report за дату; перевіряє, що форма звіту не змінилась."""
    rows = next((r for name, r in book.items() if name.startswith("Топо")), None)
    if rows is None:
        raise mesa.MesaError("немає аркуша Топо_Survey")
    for columns in DAILY.values():
        for at, title in columns.values():
            if not any(str(r.get(at, "")).strip().startswith(title) for r in rows):
                raise mesa.MesaError(f"змінилася форма: не знайдено стовпець «{title}»")
    return next((r for r in rows if xlsx.as_date(r.get(0)) == day), None)


def outside(kind, points, ideal, limits, axis):
    """Пункти за межами допуску: {номер: подробиця}."""
    result, slack = {}, 0.1                  # 0,1 м: округлення в ідеальних файлах
    for number in sorted(points.keys() & ideal.keys()):
        if kind == "SPs":
            detail = mesa.box_offset(points[number], ideal[number], axis, limits["source_box"], slack)
        else:
            away = math.dist(points[number][:2], ideal[number][:2])
            detail = f"{away:.1f} м" if away > limits["receiver_radius"] + slack else ""
        if detail:
            result[number] = detail
    return result


def staked_dates(root, day):
    """Дати розбивки за папками на ПК: функція (вид, номер) -> дата або текст."""
    days, first = {}, {}
    for folder in sorted(root.glob("20??-??-??")):
        try:
            date = dt.date.fromisoformat(folder.name)
        except ValueError:
            continue
        if date > day:
            break
        files, _ = find_files(folder)
        for kind in ("SPs", "RPs"):
            if (kind, "all") in files:
                for number in read_staked(files[kind, "all"])[0]:
                    first.setdefault((kind, number), date)
            if (kind, "day") in files:       # остання розбивка або зміщення
                days.update({(kind, n): date for n in read_staked(files[kind, "day"])[0]})

    def find(kind, number):
        if (kind, number) in days:
            return days[kind, number]
        if (kind, number) in first:
            return f"до {first[kind, number]:%d.%m.%Y}"
        return ""
    return find


def beyond_rows(kind, numbers, today, staked, ideal, active, limits, axis, reasons, when, blank):
    """Рядки таблиці точок поза допуском для одного аркуша, разом із шапкою."""
    rows = [BEYOND[kind]]
    for number in sorted(numbers):
        point, target, current = staked[number], ideal[number], active.get(number)
        reason, date = reasons.get(number, (blank, None))
        if kind == "SPs":
            found = mesa.offsets(point, target, axis)
            over = [max(0.0, a - b) for a, b in zip(found, limits["source_box"])]
        else:
            found = [math.dist(point[:2], target[:2])]
            over = [found[0] - limits["receiver_radius"]]
        place = [float(v) for p in (target, current, point) for v in (p[:2] if p else ())]
        if not current:
            place[2:2] = [None, None]
        rows.append((*mesa.split(number), when(kind, number), "так" if number in today else "",
                     *place, *(round(v, 2) for v in (*found, *over)), point.code, reason, date))
    return rows


def compare(crew, name, staked, active, whole, dropped):
    """Номери й координати топозагону проти проєкту MESA.

    active: {номер: Sps} активних пунктів, whole: усі пункти проєкту,
    dropped: випавші, для них є окрема відмітка.
    """
    places = {p.number: (p.x, p.y) for p in whole}
    alien = []
    for number in sorted(staked.keys() - places.keys()):
        here = staked[number][:2]
        nearest = min(places, key=lambda n: math.dist(here, places[n]))
        alien.append((number, f"за координатами найближчий у проєкті {mesa.label(nearest)}, "
                              f"відстань {math.dist(here, places[nearest]):.1f} м"))
    crew.add(f"{name} з номером, якого немає в проєкті MESA", alien, critical=True)
    crew.add(f"{name} розбито, але в проєкті MESA вони неактивні",
             [(n, "") for n in sorted((staked.keys() & places.keys()) - active.keys() - dropped)],
             info=True)
    moved = sorted(((math.dist(staked[n][:2], active[n][:2]), n)
                    for n in staked.keys() & active.keys()), reverse=True)
    crew.add(f"{name}, де координати топозагону відрізняються від проєкту MESA понад {NOTICE} м",
             [(n, f"{d:.1f} м") for d, n in moved if d > NOTICE], info=True)


def check(folder, earlier, day, ideal_folder, project, agreed, dropped, limits):
    """Перевіряє папку топозагону за день.

    earlier: (дата, папка) попередніх даних або None;
    project: {'S': (активні, усі), 'R': (активні, усі)} пункти проєкту MESA або None;
    dropped: номери ПП, які випали з проєкту.
    Повертає (зауваження топозагону, ПЗ з іншим типом джерела для уточнення,
    {'SPs': точки, 'RPs': точки} з тих видів, для яких є файл ALL).
    """
    crew, retyped = Remarks(), []
    files, twice = find_files(folder)
    if twice:
        crew.notes.append("кілька файлів одного типу, перевірено лише перший: " + ", ".join(twice))
    if odd := [p.name for key, p in files.items()
               if isinstance(key, tuple) and p.suffix.lower() != ".txt"]:
        crew.notes.append("неправильна назва файлу, має закінчуватись на .txt, файл прочитано: "
                          + ", ".join(sorted(odd)))
    reasons, replaced, lost, row, unread = {}, {}, {}, None, {}
    for key, name in (("bias", "Bias"), ("daily", "Daily_report")):
        if key not in files:
            unread[key] = f"немає {name} за {day:%d.%m.%Y}"
            crew.critical.append((0, unread[key]))
            continue
        try:
            book = xlsx.read(files[key])
            if key == "bias":
                reasons, replaced = bias_reasons(book)
                lost = bias_lost(book)
                if not any(sheet.lower().startswith("випавші_r") for sheet in book):
                    crew.no_lost = "у Bias немає аркуша «Випавші_R»"
            else:
                row = daily_row(book, day)
                if row is None:
                    unread[key] = f"у Daily_report немає рядка за {day:%d.%m.%Y}"
                    crew.critical.append((0, unread[key]))
        except (mesa.MesaError, zipfile.BadZipFile, KeyError, ValueError, IndexError,
                ElementTree.ParseError) as exc:
            unread[key] = f"{files[key].name} не прочитано"
            if files[key].stat().st_size:    # про порожній файл уже є помилка завантаження
                crew.critical.append((0, f"{unread[key]}, файл пошкоджений: {exc}"))
    crew.no_bias = unread.get("bias", "")
    crew.no_lost = crew.no_bias or crew.no_lost
    blank = "НЕ ПЕРЕВІРЕНО" if crew.no_bias else "немає запису"
    if crew.no_bias:
        crew.skipped.append(f"{crew.no_bias}: причини зміщень, заміни типу джерела, випавші ПП")
    if "daily" in unread:
        crew.skipped.append(f"{unread['daily']}: кількість пунктів за день і за проєкт")
    if not project:
        crew.skipped.append("номери, координати й тип джерела проти проєкту MESA: "
                            "немає SPS з проєкту за цю дату")
    if not earlier:
        crew.skipped.append("зміни проти попередніх даних: на ПК немає даних топозагону "
                            "за попередні дні")
    elif (day - earlier[0]).days != 1:
        crew.skipped.append("чи всі нові пункти у файлах ALL є у файлі за день: на ПК немає даних "
                            f"топозагону за попередній день, останні за {earlier[0]:%d.%m.%Y}")
    before, _ = find_files(earlier[1]) if earlier else ({}, [])
    ideal_s, _ = mesa.read_points(mesa.one_file(ideal_folder, ".sps"), "S")
    ideal_r, _ = mesa.read_points(mesa.one_file(ideal_folder, ".rps"), "R")
    axis, staked, when = mesa.shot_axis(ideal_s), {}, None

    for kind, name, letter in KINDS:
        ideal = ideal_s if kind == "SPs" else ideal_r
        data = {}
        for part in ("day", "all"):
            if (kind, part) not in files:
                continue
            path = files[kind, part]
            data[part], repeated, bad = read_staked(path)
            if bad and data[part]:
                crew.notes.append(f"{path.name}: незрозумілі рядки {', '.join(map(str, bad[:10]))}"
                                  + (f" та ще {len(bad) - 10}" if len(bad) > 10 else ""))
            if not data[part]:               # порожній чи зіпсований файл - це не «пунктів немає»
                if path.stat().st_size:      # про порожній файл уже є помилка завантаження
                    crew.critical.append((0, f"{path.name}: файл пошкоджений або порожній, "
                                             "жодного пункту не прочитано"))
                del data[part]
                continue
            if bad:
                crew.skipped.append(f"{path.name}: не прочитано рядків {len(bad)}")
            crew.add(f"{path.name}: номер {name} повторюється", [(n, "") for n in repeated],
                     critical=True)
            crew.add(f"{path.name}: {name} з номером, якого немає в ідеальних",
                     [(n, "") for n in sorted(data[part].keys() - ideal.keys())], critical=True)
        today, total = data.get("day", {}), data.get("all")
        if "day" not in data and row is None:
            crew.skipped.append(f"{name} за день: немає ні даних у файлі {kind}, "
                                "ні рядка в Daily_report")

        # Daily_report проти кількості пунктів у файлах
        if row is not None:
            value = {k: int(float(row.get(at, 0) or 0)) for k, (at, _) in DAILY[kind].items()}
            shifted = moved_sources(row)
            if kind == "SPs" and not value["again"] and shifted:
                value["again"] = shifted
                crew.info.append(f"зміщені ПЗ ({shifted}) у Daily_report вказано лише в примітці, "
                                 "графа «Перекоординація ПЗ» порожня")
            if "day" not in data and value["new"] + value["again"]:
                reason = f"немає придатного файлу {kind} за {day:%d.%m.%Y}"
                if (kind, "day") not in files:
                    crew.critical.append((0, f"немає файлу {kind} за {day:%d.%m.%Y}, а в Daily_report "
                                             f"за цей день {value['new']} нових + "
                                             f"{value['again']} повторних {name}"))
                crew.skipped.append(f"{reason}: {name} за день")
            elif len(today) != value["new"] + value["again"]:
                crew.notes.append(f"{name} за день: у файлі {len(today)}, у Daily_report "
                                  f"{value['new']} нових + {value['again']} повторних")
            if total is not None and len(total) != value["total"]:
                crew.notes.append(f"{name} за проєкт: у файлі ALL {len(total)}, "
                                  f"у Daily_report {value['total']}")
        if total is None:
            if (kind, "all") not in files:
                crew.critical.append((0, f"немає файлу {kind}_ALL за {day:%d.%m.%Y}"))
            crew.skipped.append(f"немає придатного {kind}_ALL за {day:%d.%m.%Y}: {name} за весь проєкт")
        else:
            crew.add(f"{name} є у файлі за день, але немає в {kind}_ALL",
                     [(n, "") for n in sorted(today.keys() - total.keys())])
            crew.add(f"{name}: дані у файлі за день і в {kind}_ALL різні",
                     [(n, "") for n in sorted(today.keys() & total.keys()) if today[n] != total[n]])
        everything = {**(total or {}), **today}

        # проти попередніх даних топозагону
        if total is not None and earlier and (kind, "all") not in before:
            crew.skipped.append(f"зміни {name} проти попередніх даних: за {earlier[0]:%d.%m.%Y} "
                                f"на ПК немає файлу {kind}_ALL")
        if total is not None and (kind, "all") in before:
            old, _, _ = read_staked(before[kind, "all"])
            since = f"{earlier[0]:%d.%m}"
            crew.add(f"{name} зникли з {kind}_ALL проти {since}",
                     [(n, "") for n in sorted(old.keys() - total.keys())])
            if (day - earlier[0]).days == 1:
                crew.add(f"{name} додано або змінено в {kind}_ALL проти {since}, "
                         "але у файлі за день їх немає",
                         [(n, "змінено" if n in old else "новий") for n in sorted(total)
                          if total[n] != old.get(n) and n not in today])

        # допуски
        far = {n: detail + (f"; Bias: {reasons[n][0]}" if n in reasons
                            else "" if crew.no_bias else "; у Bias немає")
               for n, detail in outside(kind, everything, ideal, limits, axis).items()}
        if kind == "RPs":
            crew.lost = [(n, *note, n in everything) for n, note in sorted(lost.items())]
        if kind == "RPs" and (everything.keys() & dropped):
            when = when or staked_dates(folder.parent, day)
            names = {files[kind, part].name: points for part, points in data.items()}
            crew.remove = removals(everything, today, dropped, names, lost, when, blank)
            far = {n: d for n, d in far.items() if n not in dropped}
        if kind == "SPs":
            skipped = far.keys() & agreed
            far = {n: d for n, d in far.items() if n not in agreed}
            if skipped:
                crew.info.append(f"погоджених ПЗ за межами допуску серед розбитих: {len(skipped)}")
        crew.add(f"{name} за межами допуску, розбиті або зміщені цього дня",
                 [(n, d) for n, d in far.items() if n in today])
        crew.add(f"{name} за межами допуску, розбиті раніше",
                 [(n, d) for n, d in far.items() if n not in today])

        crew.far[kind] = set(far)
        if far:
            when = when or staked_dates(folder.parent, day)
            crew.beyond[name] = beyond_rows(kind, far, today, everything, ideal,
                                            project[letter][0] if project else {},
                                            limits, axis, reasons, when, blank)

        # проти проєкту MESA за цю дату
        if project:
            active, whole = project[letter]
            compare(crew, name, everything, active, whole, dropped if kind == "RPs" else set())
            if kind == "SPs":
                retyped = [
                    (n, active[n].code, p.code, n in replaced, replaced.get(n))
                    for n, p in sorted(everything.items())
                    if n in active and CODES.get(p.code) != active[n].code]
        if total is not None:
            staked[kind] = everything
        if data:
            crew.done = True
            crew.info.append(f"перевірено {name}: за день {len(today)}, усього {len(everything)}")
    return crew, retyped, staked
