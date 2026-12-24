# -*- coding: utf-8 -*-
"""Щоденний звіт: вносить дані топозагону у вкладку «Заповнювати» копії шаблону.

Змінюються лише значення: дата звіту на «Дейлік» і стовпці U:Z на «Заповнювати».
Формули, оформлення, графіки й малюнки копіюються з файлу-основи без змін.
"""
import datetime as dt
import os
import re
import shutil
import zipfile
from pathlib import Path
from xml.etree import ElementTree

import mesa
import topo
import xlsx

ROOT = Path(__file__).resolve().parent.parent
TEMPLATES = ROOT / "tool"                       # ШАБЛОН_<назва>_РРРРММДД.xlsx
OUT = ROOT / "06_Daily_Reports"                 # готові дейліки, по папці на дату
PREFIX = "ШАБЛОН_"
MAIN, INPUT = "Дейлік", "Заповнювати"
DATE_CELL = "J4"                                # дата звіту на вкладці «Дейлік»
FIRST_ROW = 5                                   # перший рядок з датою на «Заповнювати»
# стовпець «Заповнювати» -> (номер стовпця Daily_report топозагону, початок його назви, що це)
COLUMNS = {"U": (4, "Пікетів в день", "розбито ПП"),
           "V": (11, "Відновлення ПП", "відновлено ПП"),
           "W": (10, "Перекоординація ПП", "перекоординовано ПП"),
           "X": (15, "Пікетів за день", "розбито ПЗ"),
           "Y": (21, "Відновлення ПЗ", "відновлено ПЗ"),
           "Z": (22, "Перекоординація ПЗ", "перекоординовано ПЗ")}
TOTALS = {"U": ("RPs", 8), "X": ("SPs", 19)}    # накопичена кількість за проєкт у Daily_report


def serial(day):
    return (day - dt.date(1899, 12, 30)).days


def name_date(path):
    """Дата з кінця назви файлу (..._20261205.xlsx) або None."""
    found = re.search(r"_(\d{8})$", path.stem)
    try:
        return dt.datetime.strptime(found[1], "%Y%m%d").date() if found else None
    except ValueError:
        return None


# ---------------------------------------------------------------- дані топозагону

def crew_rows(path):
    """{дата: рядок} з Daily_report топозагону; перевіряє, що форма не змінилась."""
    rows = next((r for name, r in xlsx.read(path).items() if name.startswith("Топо")), None)
    if rows is None:
        raise mesa.MesaError("у Daily_report немає аркуша Топо_Survey")
    for at, title, _ in COLUMNS.values():
        if not any(str(r.get(at, "")).strip().startswith(title) for r in rows):
            raise mesa.MesaError(f"змінилася форма Daily_report: не знайдено стовпець «{title}»")
    return {day: r for r in rows if (day := xlsx.as_date(r.get(0)))}


def crew_values(row):
    """{стовпець дейліка: ціле число}; порожні й нечислові клітинки пропускаються."""
    return {column: int(row[at]) for column, (at, _, _) in COLUMNS.items()
            if isinstance(row.get(at), float)}


# ---------------------------------------------------------------- клітинки в тексті аркуша

def sheet_paths(book):
    """{назва вкладки: шлях у файлі xlsx}."""
    targets = {r.get("Id"): r.get("Target") for r in
               ElementTree.fromstring(book.read("xl/_rels/workbook.xml.rels"))}
    return {s.get("name"): (t.lstrip("/") if (t := targets[s.get(xlsx.LINK)]).startswith("/")
                            else "xl/" + t)
            for s in ElementTree.fromstring(book.read("xl/workbook.xml")).iter(xlsx.MAIN + "sheet")}


def numbers(text):
    """{адреса: число} клітинок з числами."""
    found = {}
    for cell in ElementTree.fromstring(text.encode("utf-8")).iter(xlsx.MAIN + "c"):
        value = cell.find(xlsx.MAIN + "v")
        if value is not None and value.text and cell.get("t") in (None, "n"):
            found[cell.get("r")] = float(value.text)
    return found


def put(text, address, value):
    """Замінює лише число в клітинці; стиль лишається, формулу не чіпає."""
    row_number = re.search(r"\d+", address)[0]
    row = re.search(rf'<row r="{row_number}"[^>]*?(?:/>|>.*?</row>)', text, re.S)
    if not row or row[0].endswith("/>"):
        raise mesa.MesaError(f"немає рядка {row_number}")
    cell = re.search(rf'<c r="{address}"([^>]*?)(?:/>|>(.*?)</c>)', row[0], re.S)
    if cell:
        if "<f" in (cell[2] or ""):
            raise mesa.MesaError(f"у клітинці {address} формула, дані не внесено")
        style = re.sub(r'\s+t="[^"]*"', "", cell[1]).rstrip()
        start, end = cell.span()
    else:                                       # клітинки ще немає: ставимо за порядком стовпців
        style, start = "", len(row[0]) - len("</row>")
        for other in re.finditer(r'<c r="([A-Z]+)\d+"', row[0]):
            if xlsx.column(other[1]) > xlsx.column(address):
                start = other.start()
                break
        end = start
    fresh = f'{row[0][:start]}<c r="{address}"{style}><v>{value}</v></c>{row[0][end:]}'
    return text[:row.start()] + fresh + text[row.end():]


def date_rows(text):
    """{дата: номер рядка} на вкладці «Заповнювати»."""
    found = {}
    for address, value in numbers(text).items():
        if (m := re.fullmatch(r"C(\d+)", address)) and int(m[1]) >= FIRST_ROW:
            if day := xlsx.as_date(value):
                found.setdefault(day, int(m[1]))
    return found


def add_dates(text, day):
    """Продовжує перелік дат до потрібної: нові рядки з тим самим оформленням."""
    rows = date_rows(text)
    if not rows:
        raise mesa.MesaError(f"на вкладці «{INPUT}» немає дат")
    last = max(rows)
    number = rows[last]
    if day <= last:
        raise mesa.MesaError(f"на вкладці «{INPUT}» немає рядка за {day:%d.%m.%Y}")
    if (day - last).days > 366:
        raise mesa.MesaError(f"дати на вкладці «{INPUT}» закінчуються {last:%d.%m.%Y}")
    pattern = re.search(rf'<row r="{number}".*?</row>', text, re.S)
    blank = re.sub(r'<c r="([A-Z]+)\d+"([^>]*?)(?:/>|>.*?</c>)',
                   lambda m: '<c r="{}#"{}/>'.format(m[1], re.sub(r'\s+t="[^"]*"', "", m[2]).rstrip()),
                   pattern[0], flags=re.S)
    fresh = ""
    for step in range(1, (day - last).days + 1):
        if re.search(rf'<row r="{number + step}"', text):
            raise mesa.MesaError(f"рядок {number + step} на вкладці «{INPUT}» зайнятий, дату не додано")
        row = blank.replace(f'<row r="{number}"', f'<row r="{number + step}"', 1)
        row = row.replace('#"', f'{number + step}"')
        fresh += put(row, f"C{number + step}", serial(last + dt.timedelta(days=step)))
    return text[:pattern.end()] + fresh + text[pattern.end():]


# ---------------------------------------------------------------- файл дейліка

def find_base(day):
    """(файл-основа, готовий файл): дейлік за цю дату, інакше найновіший попередній або шаблон."""
    templates = {d: p for p in sorted(TEMPLATES.glob(f"{PREFIX}*.xlsx")) if (d := name_date(p))}
    if not templates:
        raise mesa.MesaError(f"немає шаблону {PREFIX}..._РРРРММДД.xlsx у папці {TEMPLATES}")
    title = re.sub(r"_\d{8}$", "", templates[max(templates)].stem)[len(PREFIX):]
    target = OUT / day.isoformat() / f"{title}_{day:%Y%m%d}.xlsx"
    if target.exists():
        return target, target
    ready = {d: p for p in sorted(OUT.glob(f"20??-??-??/{title}_*.xlsx")) if (d := name_date(p))}
    choice = {d: p for d, p in {**ready, **templates}.items() if d <= day}
    if not choice:
        raise mesa.MesaError(f"шаблон новіший за {day:%d.%m.%Y}, підсумки за проєкт були б хибні")
    return choice[max(choice)], target


def copy_book(base, fresh, changed):
    """Копія xlsx, у якій замінено лише частини changed {назва: текст}; решту звіряє за CRC."""
    with zipfile.ZipFile(base) as old, zipfile.ZipFile(fresh, "w") as new:
        for item in old.infolist():
            info = zipfile.ZipInfo(item.filename, item.date_time)
            info.compress_type, info.external_attr = item.compress_type, item.external_attr
            if item.filename in changed:
                new.writestr(info, changed[item.filename].encode("utf-8"))
            else:
                info.file_size = item.file_size
                with old.open(item) as source, new.open(info, "w") as target:
                    shutil.copyfileobj(source, target, 1 << 20)
    with zipfile.ZipFile(base) as old, zipfile.ZipFile(fresh) as new:
        before = {i.filename: i.CRC for i in old.infolist() if i.filename not in changed}
        after = {i.filename: i.CRC for i in new.infolist() if i.filename not in changed}
    if before != after:
        raise mesa.MesaError("копія дейліка відрізняється від основи, файл не збережено")


def fill(folder, day, stamp, set_aside):
    """Створює або оновлює дейлік за день. Повертає (файл, [рядки для звіту]).

    folder: папка топозагону за цей день; set_aside(шлях, stamp) прибирає замінений файл.
    """
    files, _ = topo.find_files(folder)
    if "daily" not in files:
        raise mesa.MesaError("немає Daily_report топозагону")
    crew = crew_rows(files["daily"])
    if day not in crew:
        raise mesa.MesaError(f"у Daily_report топозагону немає рядка за {day:%d.%m.%Y}")
    base, target = find_base(day)
    notes = [f"основа: {base.name}"]

    with zipfile.ZipFile(base) as book:
        paths = sheet_paths(book)
        if not {MAIN, INPUT} <= paths.keys():
            raise mesa.MesaError(f"у {base.name} немає вкладок «{MAIN}» і «{INPUT}»")
        main, data, whole = (book.read(p).decode("utf-8")
                             for p in (paths[MAIN], paths[INPUT], "xl/workbook.xml"))
    original = main, data
    if day not in date_rows(data):
        data = add_dates(data, day)
    rows, cells = date_rows(data), numbers(data)

    differ, added = [], []
    for date in sorted(d for d in crew if d <= day and d in rows):
        values, number = crew_values(crew[date]), rows[date]
        now = {c: cells.get(f"{c}{number}") for c in COLUMNS}
        wrong = {c: v for c, v in values.items() if v != (now[c] or 0)}
        if date == day:
            wrong = {c: v for c, v in values.items() if v != now[c]}
            replaced = [f"{COLUMNS[c][2]} {now[c]:.0f} -> {v}" for c, v in wrong.items()
                        if now[c] is not None]
            if replaced:
                notes.append("УВАГА, замінено значення за цей день: " + "; ".join(replaced))
        elif any(v is not None for v in now.values()):
            if wrong:                           # уже заповнений день не переписуємо
                differ.append(f"{date:%d.%m} ({', '.join(f'{COLUMNS[c][2]} {now[c] or 0:.0f}, у топозагону {v}' for c, v in wrong.items())})")
            continue
        elif wrong:
            added.append(f"{date:%d.%m}")
        for column, value in wrong.items():
            data = put(data, f"{column}{number}", value)
    if numbers(main).get(DATE_CELL) != serial(day):
        main = put(main, DATE_CELL, serial(day))

    # перевірка внесеного
    cells, number = numbers(data), rows[day]
    notes.append("за день: " + ", ".join(f"{COLUMNS[c][2]} {cells.get(f'{c}{number}', 0):.0f}"
                                         for c in COLUMNS))
    if added:
        notes.append("також внесено пропущені дні: " + ", ".join(added))
    for column, (kind, at) in TOTALS.items():
        total = sum(cells.get(f"{column}{n}", 0) for n in rows.values())
        name, expected = COLUMNS[column][2], crew[day].get(at)
        if expected is None or total != expected:
            notes.append(f"УВАГА, {name} за проєкт: у дейліку {total:.0f}, у топозагону "
                         + (f"{expected:.0f}" if isinstance(expected, float) else "не вказано"))
        elif (kind, "all") in files and len(topo.read_staked(files[kind, "all"])[0]) != total:
            notes.append(f"УВАГА, {name} за проєкт: у дейліку {total:.0f}, "
                         f"у файлі {kind}_ALL інша кількість")
        else:
            notes.append(f"{name} за проєкт: {total:.0f}, збігається з топозагоном")
    moved = topo.moved_sources(crew[day])
    if moved and "Z" not in crew_values(crew[day]) and not cells.get(f"Z{number}"):
        notes.append(f"УВАГА, зміщені ПЗ ({moved}) топозагін вказав лише в примітці, "
                     "графа порожня; у дейлік не внесено")
    if differ:
        notes.append("раніше внесені дні відрізняються від топозагону, не змінено: "
                     + "; ".join(differ))

    if base == target and (main, data) == original:
        notes.append(f"дейлік уже актуальний: {target}")
        return target, notes
    # формули перерахує Excel під час відкриття
    whole = re.sub(r'\s+fullCalcOnLoad="[^"]*"', "", whole)
    whole = re.sub(r"<calcPr\b", '<calcPr fullCalcOnLoad="1"', whole, count=1)
    target.parent.mkdir(parents=True, exist_ok=True)
    fresh = target.with_name(f"{target.stem}.part_{stamp}")
    try:
        copy_book(base, fresh, {paths[MAIN]: main, paths[INPUT]: data, "xl/workbook.xml": whole})
        if target.exists():
            set_aside(target, stamp)
        os.replace(fresh, target)
    finally:
        fresh.unlink(missing_ok=True)
    notes.append(f"Файл: {target}")
    notes.append("Решту (погода, коментар, тривоги, обладнання, буріння, карти, фото) "
                 "програма ще не оновлює: там дані з файлу-основи")
    return target, notes
