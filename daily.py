# -*- coding: utf-8 -*-
"""Щоденний звіт: вносить дані дня у вкладку «Заповнювати» копії шаблону й ставить карти та фото.

У таблицях змінюються лише значення: дата звіту й періоди дощу на «Дейлік» і графи погоди, ф.с.,
топозагону, обладнання й буріння на «Заповнювати». Затверджену форму таблиць наводить tables.py,
карти, фото, рисунок погоди і сторінки для друку складає form.py. Шаблон не змінюється.
"""
import datetime as dt
import os
import re
import shutil
import zipfile
from pathlib import Path
from xml.etree import ElementTree
from xml.sax.saxutils import escape

import form
import maps
import mesa
import tables
import topo
import weather
import xlsx

ROOT = Path(__file__).resolve().parent.parent
TEMPLATES = ROOT / "tool"                       # ШАБЛОН_<назва>_РРРРММДД.xlsx
OUT = ROOT / "07_Daily_Reports"                 # готові дейліки, по папці на дату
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
DRILLED = {"AH": "E1", "AI": "E2"}              # пробурено ПЗ за день, разом з недобуреними
# графа «Заповнювати» -> що це; вносяться лише в порожні клітинки дня
WEATHER = {"D": "температура мін.", "E": "температура макс.", "F": "вітер, м/с", "G": "опади, мм"}
RECORDED = {"H": "вібраційні", "I": "вибухові E1", "J": "вибухові E2", "K": "ф.с. разом"}
EQUIPMENT = {"AA": "розстановка", "AB": "збір", "AC": "верифікація разом з ротацією", "AD": "ротація"}
LATE = 23 * 60                                  # погода повна, якщо запис станції не раніший, хвилин
GAP_DAYS = 31                                   # за скільки днів шукати порожнє обладнання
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
    """Замінює лише значення клітинки (число, текст або None); стиль лишається, формулу не чіпає."""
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
    body = ("/>" if value is None else f"><v>{value}</v></c>" if not isinstance(value, str) else
            f' t="inlineStr"><is><t>{escape(value)}</t></is></c>')
    fresh = f'{row[0][:start]}<c r="{address}"{style}{body}{row[0][end:]}'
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
    if not OUT.is_dir():                        # папку перейменовано: другу поруч не створюємо
        raise mesa.MesaError(f"немає папки готових дейліків {OUT}")
    title = re.sub(r"_\d{8}$", "", templates[max(templates)].stem)[len(PREFIX):]
    target = OUT / day.isoformat() / f"{title}_{day:%Y%m%d}.xlsx"
    if target.exists():
        return target, target
    ready = {d: p for p in sorted(OUT.glob(f"20??-??-??/{title}_*.xlsx")) if (d := name_date(p))}
    choice = {d: p for d, p in {**ready, **templates}.items() if d <= day}
    if not choice:
        raise mesa.MesaError(f"шаблон новіший за {day:%d.%m.%Y}, підсумки за проєкт були б хибні")
    return choice[max(choice)], target


def empty(text, address):
    """Чи порожня клітинка; нуль, формула й текст порожніми не є."""
    cell = re.search(rf'<c r="{address}"[^>]*?(?:/>|>(.*?)</c>)', text, re.S)
    return not (cell and re.search(r"<(v|f|is)\b", cell[1] or ""))


def same_book(base, changed, added, removed):
    """Чи вже містить файл усе це."""
    with zipfile.ZipFile(base) as old:
        names = set(old.namelist())
        return (not removed & names and added.keys() <= names
                and all(old.read(n) == b for n, b in added.items())
                and all(old.read(n) == t.encode("utf-8") for n, t in changed.items()))


def copy_book(base, fresh, changed, added=None, removed=()):
    """Копія xlsx: замінено частини changed {назва: текст}, додано added {назва: байти}, без removed.

    Решту звіряє за CRC.
    """
    added = added or {}
    skip = {*changed, *added, *removed}
    with zipfile.ZipFile(base) as old, zipfile.ZipFile(fresh, "w") as new:
        for item in old.infolist():
            if item.filename in removed or item.filename in added:
                continue
            info = zipfile.ZipInfo(item.filename, item.date_time)
            info.compress_type, info.external_attr = item.compress_type, item.external_attr
            if item.filename in changed:
                new.writestr(info, changed[item.filename].encode("utf-8"))
            else:
                info.file_size = item.file_size
                with old.open(item) as source, new.open(info, "w") as target:
                    shutil.copyfileobj(source, target, 1 << 20)
        for name, body in added.items():        # зображення вже стиснені
            new.writestr(zipfile.ZipInfo(name, (1980, 1, 1, 0, 0, 0)), body)
    with zipfile.ZipFile(base) as old, zipfile.ZipFile(fresh) as new:
        before = {i.filename: i.CRC for i in old.infolist() if i.filename not in skip}
        after = {i.filename: i.CRC for i in new.infolist() if i.filename not in skip}
    if before != after:
        raise mesa.MesaError("копія дейліка відрізняється від основи, файл не збережено")


def fill_drilled(data, rows, day, drilled):
    """Вносить буріння в порожні дні. Повертає (текст аркуша, [рядки для звіту]).

    Уже внесені дні, і сьогоднішній теж, не переписуємо: їх вносили вручну. Дні після дати
    файла буріння не чіпаємо, бо скільки тоді пробурено, невідомо.
    """
    cells, notes, added, differ = numbers(data), [], [], []

    def split(values):
        return ", ".join(f"{kind} {values[c]:.0f}" for c, kind in DRILLED.items())
    for date in sorted(d for d in rows if d <= min(day, drilled.dated)):
        holes = (drilled.days.get(date) or {}).values()
        values = {c: sum(h.group == kind for h in holes) for c, kind in DRILLED.items()}
        now = {c: cells.get(f"{c}{rows[date]}") for c in DRILLED}
        if any(now.values()):
            if any(values[c] != (now[c] or 0) for c in DRILLED):
                differ.append((date, {c: now[c] or 0 for c in DRILLED}, values))
            continue
        if not any(values.values()) and (date != day or None not in now.values()):
            continue
        for column, value in values.items():
            if value != now[column] and (value or date == day):
                data = put(data, f"{column}{rows[date]}", value)
        if date != day:
            added.append(f"{date:%d.%m} ({split(values)})")
    cells = numbers(data)
    if drilled.dated < day:
        notes.append(f"УВАГА, буріння за день не внесено: останній файл буріння за {drilled.dated:%d.%m.%Y}")
    else:
        notes.append("пробурено за день: " + split({c: cells.get(f"{c}{rows[day]}", 0) for c in DRILLED}))
    if added:
        notes.append("буріння: внесено пропущені дні: " + ", ".join(added))
    total = sum(cells.get(f"{c}{n}", 0) for c in DRILLED for d, n in rows.items() if d <= day)
    expected = sum(len(holes or ()) for d, holes in drilled.days.items() if d <= day)
    notes.append(f"пробурено за проєкт: {total:.0f}, збігається з файлом буріння" if total == expected else
                 f"УВАГА, пробурено за проєкт: у дейліку {total:.0f}, у файлі буріння {expected}")
    if differ:
        notes.append("буріння: раніше внесені дні відрізняються від файлу буріння, не змінено: " + "; ".join(
            f"{d:%d.%m} ({split(now)}, у файлі {split(values)})" for d, now, values in differ))
    return data, notes


def fill_day(data, number, values, titles, what):
    """Вносить {графа: значення} дня у порожні клітинки. Повертає (текст аркуша, рядок для звіту).

    Непорожнє не переписуємо, бо його вносили вручну; про відмінність повідомляємо.
    """
    cells, differ = numbers(data), []
    for column, value in values.items():
        address = f"{column}{number}"
        if empty(data, address) or not cells.get(address) and value and address in cells:
            data = put(data, address, value)
        elif address in cells and cells[address] != value:
            differ.append(f"{titles[column]} {cells[address]:g}, за даними {value}")
    note = f"{what}: " + ", ".join(f"{titles[c]} {v}" for c, v in values.items())
    return data, note + (f". УВАГА, внесене раніше не змінено: {'; '.join(differ)}" if differ else "")


def fill_field(data, rows, day, field, drilled):
    """Погода, відпрацьовані ф.с. і обладнання за день. Повертає (текст аркуша, [рядки для звіту])."""
    number, notes, sky = rows[day], [], field.get("weather")
    if sky:
        data, note = fill_day(data, number, {
            "D": weather.whole(sky.low), "E": weather.whole(sky.high),
            "F": f"{weather.whole(sky.calm)}-{weather.whole(sky.gust)}", "G": round(sky.rain, 1)}, WEATHER, "погода")
        notes.append(note)
        if sky.ends < LATE:
            notes.append(f"УВАГА, дані метеостанцій лише до {sky.ends // 60:02d}:{sky.ends % 60:02d}, доба неповна")
    shots = field.get("shots")
    if shots is None:
        notes.append("УВАГА, ф.с. за день не внесено: немає даних сейсмостанції")
    else:
        kinds = {n: h.group for holes in (drilled.days.values() if drilled else ()) for n, h in (holes or {}).items()}
        blasts = [kinds.get(n, "E1") for n, shot in shots.items() if shot.group == "E"]
        counts = {"H": len(shots) - len(blasts), "I": blasts.count("E1"), "J": blasts.count("E2"), "K": len(shots)}
        if not empty(data, f"K{number}") and f"K{number}" not in numbers(data) or \
                re.search(rf'<c r="K{number}"[^>]*>\s*<f', data):
            counts.pop("K")                     # підсумок рахує формула
        data, note = fill_day(data, number, counts, RECORDED, "відпрацьовано за день")
        notes.append(note)
        if unknown := [n for n, shot in shots.items() if shot.group == "E" and n not in kinds]:
            notes.append(f"УВАГА, немає у файлі буріння, рахуємо як E1: {maps.listed(unknown)}")
        if shots:
            notes.append("УВАГА, забраковані та прийняті ф.с. внесіть вручну: програма їх не визначає")
    work = field.get("work")
    if work is None:
        notes.append("УВАГА, обладнання за день не внесено: немає придатних NodeStatus за сьогодні і вчора")
    else:
        data, note = fill_day(data, number, {
            "AA": len(work["fresh"]), "AB": len(work["picked"]),
            "AC": len(work["checked"]) + len(work["turned"]), "AD": len(work["turned"])}, EQUIPMENT, "обладнання за день")
        notes.append(note)
    gaps = [d for d in sorted(rows) if 0 < (day - d).days <= GAP_DAYS
            and all(empty(data, f"{c}{rows[d]}") for c in EQUIPMENT)]
    if gaps:
        notes.append(f"УВАГА, підсумки обладнання за проєкт неповні, не внесено дні: "
                     + ", ".join(f"{d:%d.%m}" for d in gaps))
    return data, notes


def fill_history(data, rows, days, history):
    """Дні з дейліків, складених до програми. Вносить лише в порожні клітинки і замість нуля."""
    cells, added = numbers(data), []
    for date in sorted(days):
        before = data
        for column, value in history.get(date.isoformat(), {}).items():
            address = f"{column}{rows[date]}" if re.fullmatch(r"[A-Z]{1,2}", column) else None
            if address and (empty(data, address) or value and cells.get(address) == 0):
                data = put(data, address, value)
        if data != before:
            added.append(f"{date:%d.%m}")
    return data, [f"внесено з дейліків, складених раніше: {', '.join(added)}"] if added else []


def drop_calc_chain(book, changed):
    """Прибирає перелік формул: після зміни формул він хибний, Excel складе його сам."""
    name = "xl/calcChain.xml"
    if name not in book.namelist():
        return set()
    for part, pattern in (("[Content_Types].xml", r"<Override\b[^>]*calcChain\.xml[^>]*>"),
                          ("xl/_rels/workbook.xml.rels", r"<Relationship\b[^>]*calcChain\.xml[^>]*>")):
        text = changed.get(part) or book.read(part).decode("utf-8")
        changed[part] = re.sub(pattern + r"(?:</\w+>)?", "", text)
    return {name}


def fill_rain(main, shared, sky, fresh):
    """Періоди дощу на «Дейлік». Новий файл (fresh) починаємо з порожніх, заповнені вручну не чіпаємо."""
    texts = form.cell_texts(main, shared)
    column, top = form.find(texts, form.RAIN)
    last = form.find(texts, form.SURVEYING)[1]
    left, right = xlsx.letters(column), xlsx.letters(column + 1)
    places = [(f"{left}{r}", f"{right}{r}") for r in range(top + 2, last)]
    if fresh:
        for address in (a for pair in places for a in pair if not empty(main, a)):
            main = put(main, address, None)
    periods = sky.periods if sky else []
    if not periods or any(not empty(main, a) for pair in places for a in pair):
        return main, []
    for pair, period in zip(places, periods):
        for address, minute in zip(pair, period):
            main = put(main, address, minute / 1440)
    return main, [f"періодів дощу: {len(periods)}, метеостанція {sky.wet.name}"] + (
        [f"УВАГА, у таблицю вмістилося лише {len(places)}"] if len(periods) > len(places) else [])


def fill(folder, day, stamp, set_aside, drilled=None, field=None):
    """Створює або оновлює дейлік за день. Повертає (файл, [рядки для звіту]).

    drilled: drilling.Known або None, якщо файлу буріння немає.
    field: {"meteo": папка станції за день, "shots": {ПЗ: Shot}, "work": робота з нодами за добу,
    "maps": папка карт дня, "photos": папка фото дня}; чого немає, того не вносимо.
    folder: папка топозагону за цей день; set_aside(шлях, stamp) прибирає замінений файл.
    """
    files, _ = topo.find_files(folder)
    if "daily" not in files:
        raise mesa.MesaError("немає Daily_report топозагону")
    crew = crew_rows(files["daily"])
    if day not in crew:
        raise mesa.MesaError(f"у Daily_report топозагону немає рядка за {day:%d.%m.%Y}")
    base, target = find_base(day)
    field = dict(field or {})
    notes = [f"основа: {base.name}"]

    with zipfile.ZipFile(base) as book:
        paths = sheet_paths(book)
        if not {MAIN, INPUT} <= paths.keys():
            raise mesa.MesaError(f"у {base.name} немає вкладок «{MAIN}» і «{INPUT}»")
        main, data, whole = (book.read(p).decode("utf-8")
                             for p in (paths[MAIN], paths[INPUT], "xl/workbook.xml"))
        shared = book.read("xl/sharedStrings.xml").decode("utf-8")
        original, pies = (main, data), {}
        restyled = not tables.is_ready(main, shared)
        if restyled:
            main = tables.approved(main, shared, book.read("xl/styles.xml").decode("utf-8"), INPUT)
            pies = tables.charts(book)
            data = tables.approved_input(data)
            notes.append("таблиці приведено до затвердженої форми")
    history = tables.history()
    if day not in date_rows(data):
        data = add_dates(data, day)
    month_end = (day.replace(day=1) + dt.timedelta(days=31)).replace(day=1) - dt.timedelta(days=1)
    if month_end not in date_rows(data):        # графік ф.с. показує весь місяць
        data = add_dates(data, month_end)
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
    if drilled:
        data, about = fill_drilled(data, rows, day, drilled)
    else:
        about = ["УВАГА, буріння не внесено: немає придатного файлу буріння"]
    past = [d for d in rows if d < day]
    data, said = fill_history(data, rows, past, history)
    about += said
    if field.get("meteo"):
        field["weather"], said = weather.day_weather(field["meteo"], day)
        about += said
    data, said = fill_field(data, rows, day, field, drilled)
    about += said
    data, said = fill_history(data, rows, [day], history)
    if restyled or base != target:              # тривоги й коментар у файлі-основі за інший день
        for address in [*tables.ALERTS, tables.COMMENT]:
            if not empty(main, address):
                main = put(main, address, None)
    if empty(main, tables.COMMENT) and (comment := history.get(day.isoformat(), {}).get("comment")):
        main = put(main, tables.COMMENT, comment)
    main, wet = fill_rain(main, shared, field.get("weather"), base != target)
    about += said + wet
    counted = {c: sum(numbers(data).get(f"{c}{n}", 0) for n in rows.values()) for c in DRILLED}
    known = {c: sum(h.group == kind for d, holes in drilled.days.items() if d <= day for h in (holes or {}).values())
             for c, kind in DRILLED.items()} if drilled else None
    if known and sum(known.values()) != sum(counted.values()):
        known = None                            # різна кількість: лишаємо внесене, про різницю вже сказано
    main = tables.drilled_total(main, INPUT, counted, known)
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

    notes += about
    changed, added, removed = {paths[MAIN]: main, paths[INPUT]: data, **pies}, {}, set()
    if field.get("maps") and maps.has_pillow():
        with zipfile.ZipFile(base) as book:
            try:
                parts, added, removed, said = form.dress(
                    book, paths, (MAIN, INPUT), (main, whole), (data, rows, numbers(data)), day,
                    (field["maps"], field["photos"]), field.get("weather"), base == target)
                changed.update(parts)
                whole = changed.pop("xl/workbook.xml")
            except (mesa.MesaError, KeyError, StopIteration, TypeError) as exc:
                said = [f"УВАГА, карти й фото не вставлено, дані внесено: {exc}"]
        notes += said
    else:
        notes.append("УВАГА, карти й фото не вставлено: немає Pillow")
    with zipfile.ZipFile(base) as book:
        removed = removed | drop_calc_chain(book, changed)
    # формули перерахує Excel під час відкриття
    whole = re.sub(r'\s+fullCalcOnLoad="[^"]*"', "", whole)
    whole = re.sub(r"<calcPr\b", '<calcPr fullCalcOnLoad="1"', whole, count=1)
    if base == target and (added or (main, data) == original) and same_book(base, changed, added, removed):
        notes.append(f"дейлік уже актуальний: {target}")
        return target, notes
    target.parent.mkdir(parents=True, exist_ok=True)
    fresh = target.with_name(f"{target.stem}.part_{stamp}")
    try:
        copy_book(base, fresh, {**changed, "xl/workbook.xml": whole}, added, removed)
        if target.exists():
            set_aside(target, stamp)
        os.replace(fresh, target)
    finally:
        fresh.unlink(missing_ok=True)
    notes.append(f"Файл: {target}")
    notes.append("Вручну: коментар, тривоги, витрати часу, забраковані й прийняті ф.с., "
                 "втрачене і знайдене обладнання")
    return target, notes
