# -*- coding: utf-8 -*-
"""Щоденний звіт: вносить дані дня у вкладку «Заповнювати» копії шаблону й ставить карти та фото.

У таблицях змінюються лише значення: дата звіту й періоди дощу на «Дейлік» і графи погоди, ф.с.,
топозагону, обладнання й буріння на «Заповнювати». Числа ті самі, що на картах: внесене раніше, яке
не збігається з даними підрозділів, програма замінює і пише про це у звіт. Вручну вносять лише те,
чого в даних немає: забраковані ф.с., приймання, витрати часу. Форма, формули і дані до дати шаблону беруться
з найновішого шаблону в папці tool, сам шаблон не змінюється. Карти, фото, рисунок погоди
і сторінки для друку складає form.py, числа у формулах рахує calc.py.
"""
import datetime as dt
import os
import re
import shutil
import zipfile
from pathlib import Path
from xml.etree import ElementTree
from xml.sax.saxutils import escape

import calc
import form
import maps
import mesa
import shifts
import topo
import sirens
import weather
import xlsx

ROOT = Path(__file__).resolve().parent.parent
TEMPLATES = ROOT / "tool"                       # ШАБЛОН_<назва>_РРРРММДД.xlsx
OUT = ROOT / "07_Daily_Reports"                 # готові дейліки, по папці на дату
PREFIX = "ШАБЛОН_"
MAIN, INPUT = "Дейлік", "Заповнювати"
DATE_CELL = "C2"                                # дата звіту на вкладці «Заповнювати», звідти її беруть формули
COMMENT, OLD_COMMENT = "A11", "E17"             # коментар за день у нинішній формі й попередній
# (стовпці початку, кінця і району тривог, їхні рядки від заголовка таблиці)
ALERT_PLACES, OLD_ALERT_PLACES = ("BCH", range(2, 19)), ("CEJ", range(4, 21))
FORM_MARK = "Проєкт / Project:"                 # A3 у нинішній формі, A5 у попередній
LATEST = "CT2"                                  # швидкість вітру окремо від поривів, є лише в нинішній формі
# пишемо словами, щоб порожня таблиця не виглядала забутою; «не було» лише коли дані отримано
NO_RAIN, NO_WEATHER = ("Не було", "None"), ("Немає даних", "No data")
NO_ALERTS, NO_SOURCE = "Тривог за добу не було / No alerts today", "Немає даних про тривоги / No alert data"
MARK = "A"                                      # 1 у кожному дні реєстрації, за ним рахується їх кількість
ALERTED = "AX"                                  # архів тривалості тривог за добу
FIRST_ROW = 5                                   # перший рядок з датою на «Заповнювати»
# стовпець «Заповнювати» -> (номер стовпця Daily_report топозагону, початок його назви, що це)
COLUMNS = {"U": (4, "Пікетів в день", "розбито ПП"),
           "V": (11, "Відновлення ПП", "відновлено ПП"),
           "W": (10, "Перекоординація ПП", "перекоординовано ПП"),
           "X": (15, "Пікетів за день", "розбито ПЗ"),
           "Y": (21, "Відновлення ПЗ", "відновлено ПЗ"),
           "Z": (22, "Перекоординація ПЗ", "перекоординовано ПЗ")}
PLANNED = {"BE4": "проєктні ПП", "BK2": "проєктні вібраційні ПЗ", "BJ2": "проєктні вибухові ПЗ"}
DRILLED = {"AH": "E1", "AI": "E2"}              # пробурено ПЗ за день, разом з недобуреними
# графа «Заповнювати» -> що це
WEATHER = {"D": "температура мін.", "E": "температура макс.", "F": "вітер і пориви, м/с", "G": "опади, мм",
           "CT": "вітер мін.", "CU": "вітер середній", "CV": "вітер макс.", "CW": "пориви мін.", "CX": "пориви макс."}
RECORDED = {"H": "вібраційні", "I": "вибухові E1", "J": "вибухові E2", "R": "повторні вібраційні",
            "T": "повторні вибухові"}
# стан на кінець доби, вносить лише програма; числа ті самі, що в легендах карт
SPREAD = {"BX": ("total", "активна розстановка"), "BY": ("placed", "ноди встановлено"),
          "BZ": ("", "без помилок"), "CA": ("critical", "критичний статус"), "CB": ("noise", "високий шум")}
READY = "CC"                                    # ПЗ, готові до відпрацювання, разом
READY_KINDS = {"CQ": ("S", "вібратори"), "CR": ("E", "вибухи")}
UNDER = {"CD": "E1", "CE": "E2"}                # недобурені, які ще не відпрацьовано
DRAFT = "CF"                                    # чернетка коментаря, яку склала програма
PLAN = "BC4"                                    # план ПЗ/день, вноситься в шаблон
EQUIPMENT = {"AA": "розстановка", "AB": "збір", "AC": "верифікація разом з ротацією", "AD": "ротація"}
LOSSES = {"AE": "не знайдено", "AF": "пошкоджено", "AG": "знайдено"}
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
            if isinstance(row.get(at), float)} | (
        # перезнімання ПЗ топозагін пише лише в примітці
        {} if isinstance(row.get(COLUMNS["Z"][0]), float) or not topo.moved_sources(row)
        else {"Z": topo.moved_sources(row)})


def staked_days(root, day, crew, dropped=()):
    """{стовпець: {дата: кількість}} розбитих, з яких сума за проєкт дорівнює файлу ALL, як на карті.

    Числа за день беремо зі звіту топозагону. Якщо пункти потім прибрали з файлу ALL, віднімаємо їх від
    дня, коли їх розбили: дивимось від останньої дати, за яку сума звітів дорівнювала файлу.
    dropped: випавші ПП; карта не рахує їх розбитими, навіть коли вони ще є у файлі ALL.
    """
    stored, result = topo.stored(root, day, "all")[0], {}
    for column, kind in (("U", "RPs"), ("X", "SPs")):
        files = stored.get(kind, {})
        counts = {d: crew_values(r).get(column, 0) for d, r in crew.items() if d <= day}
        if not files or not counts:
            continue
        now = files[max(files)].keys() - (set(dropped) if kind == "RPs" else set())
        if sum(counts.values()) == len(now):
            continue

        def spread(difference, days):
            """Додає різницю до днів, від пізніших до раніших; від'ємних чисел не буває."""
            for date in sorted(days, reverse=True):
                step = max(difference, -counts[date])
                counts[date], difference = counts[date] + step, difference - step
        agreed = max((d for d in files if sum(n for c, n in counts.items() if c <= d) == len(files[d])), default=None)
        known, since = (files[agreed].keys(), agreed) if agreed else (set(), dt.date.min)
        for number in known - now:
            first = min(d for d in files if number in files[d])
            spread(-1, [d for d in counts if d <= first])
        later = [d for d in counts if d > since]
        # за сам день число має лишитися зі звіту, тож різницю віддаємо попереднім
        spread(len(now - known) - sum(counts[d] for d in later),
               [d for d in later if d != day] or later or list(counts))
        result[column] = counts
    return result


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

    def clean(cell):                            # лишає оформлення і формули свого ж рядка
        formula = re.search(r"<f>([^<]*)</f>", cell[3] or "")
        look = '<c r="{}#"{}'.format(cell[1], re.sub(r'\s+t="[^"]*"', "", cell[2]).rstrip())
        return look + (f"><f>{re.sub(rf'(?<=[A-Z]){number}(?![0-9])', '#', formula[1])}</f><v>0</v></c>"
                       if formula else "/>")
    blank = re.sub(r'<c r="([A-Z]+)\d+"([^>]*?)(?:/>|>(.*?)</c>)', clean, pattern[0], flags=re.S)
    fresh = ""
    for step in range(1, (day - last).days + 1):
        if re.search(rf'<row r="{number + step}"', text):
            raise mesa.MesaError(f"рядок {number + step} на вкладці «{INPUT}» зайнятий, дату не додано")
        row = blank.replace(f'<row r="{number}"', f'<row r="{number + step}"', 1)
        row = row.replace("#", str(number + step))
        fresh += put(row, f"C{number + step}", serial(last + dt.timedelta(days=step)))
    return text[:pattern.end()] + fresh + text[pattern.end():]


# ---------------------------------------------------------------- файл дейліка

def read_book(path):
    """(шляхи вкладок, «Дейлік», «Заповнювати», workbook.xml, спільні тексти) файлу дейліка."""
    with zipfile.ZipFile(path) as book:
        paths = sheet_paths(book)
        if not {MAIN, INPUT} <= paths.keys():
            raise mesa.MesaError(f"у {path.name} немає вкладок «{MAIN}» і «{INPUT}»")
        return paths, *(book.read(p).decode("utf-8") for p in
                        (paths[MAIN], paths[INPUT], "xl/workbook.xml", "xl/sharedStrings.xml"))


def current(path):
    """Чи складено файл за нинішньою формою: роботи на першій сторінці, вітер окремо від поривів."""
    _, main, data, _, shared = read_book(path)
    return form.cell_texts(main, shared).get("A3") == FORM_MARK and LATEST in form.cell_texts(data, shared)


def alert_cells(main, shared):
    """Клітинки повітряних тривог на «Дейлік»: початок, кінець і район у кожному рядку."""
    texts = form.cell_texts(main, shared)
    columns, rows = ALERT_PLACES if texts.get("A3") == FORM_MARK else OLD_ALERT_PLACES
    top = form.find(texts, form.ALERTS)[1]
    return [f"{c}{top + r}" for r in rows for c in columns]


def find_base(day):
    """(файл-основа, готовий файл, шаблон, його дата, [дейліки старої форми після дати шаблону]).

    Основа: дейлік за цю дату, інакше найновіший попередній, інакше шаблон. Дейлік старої форми
    основою не буває: у ньому немає даних за частину днів.
    """
    templates = {d: p for p in sorted(TEMPLATES.glob(f"{PREFIX}*.xlsx")) if (d := name_date(p))}
    if not templates:
        raise mesa.MesaError(f"немає шаблону {PREFIX}..._РРРРММДД.xlsx у папці {TEMPLATES}")
    if not OUT.is_dir():                        # папку перейменовано: другу поруч не створюємо
        raise mesa.MesaError(f"немає папки готових дейліків {OUT}")
    since = max(templates)
    template = templates[since]
    if not current(template):
        raise mesa.MesaError(f"шаблон старої форми: {template.name}. Покладіть новіший у папку {TEMPLATES}")
    title = re.sub(r"_\d{8}$", "", template.stem)[len(PREFIX):]
    target = OUT / day.isoformat() / f"{title}_{day:%Y%m%d}.xlsx"
    ready = {d: p for p in OUT.glob(f"20??-??-??/{title}_*.xlsx")
             if (d := name_date(p)) and (d == day or since <= d < day)}
    old = []
    for date in sorted(ready, reverse=True):
        if current(ready[date]):
            return ready[date], target, template, since, old
        old.append(ready[date])
    return template, target, template, since, old


def clear_after(data, day):
    """Прибирає внесене за дні після day: шаблон містить і новіші дні. Дати й формули лишаються."""
    later = {str(number) for date, number in date_rows(data).items() if date > day}

    def wipe(row):
        return row[0] if row[1] not in later else re.sub(
            r'<c r="(?!C\d)([A-Z]+\d+)"([^>]*?)(?<!/)>(?!\s*<f).*?</c>',
            lambda c: '<c r="{}"{}/>'.format(c[1], re.sub(r'\s+t="[^"]*"', "", c[2]).rstrip()), row[0], flags=re.S)
    return re.sub(r'<row r="(\d+)"[^>]*?(?<!/)>.*?</row>', wipe, data, flags=re.S)


def contents(sheet, shared, address):
    """Число або текст клітинки, внесені не формулою, інакше None."""
    cell = re.search(rf'<c r="{address}"[^>]*?(?:/>|>(.*?)</c>)', sheet, re.S)
    if not cell or "<f" in (cell[1] or "<f"):
        return None
    alone = f'<x xmlns="{xlsx.MAIN[1:-1]}">{cell[0]}</x>'
    return form.cell_texts(cell[0], shared).get(address) or numbers(alone).get(address)


def carry_over(data, path, since, day, alerts):
    """Переносить внесене з дейліка старої форми за дні після дати шаблону.

    alerts: клітинки тривог у новій формі. Повертає (текст «Заповнювати», {адреса в новій формі:
    коментар і тривоги, якщо дейлік за цей самий день}).
    """
    _, main, old, _, shared = read_book(path)
    places, rows = date_rows(old), date_rows(data)
    for date in (d for d in places if since <= d <= day and d in rows):
        row = re.search(rf'<row r="{places[date]}".*?</row>', old, re.S)[0]
        for column in re.findall(r'<c r="([A-Z]+)\d+"', row):
            address = f"{column}{rows[date]}"
            value = contents(row, shared, f"{column}{places[date]}")
            if column in ("A", "B", "C") or value is None or re.search(rf'<c r="{address}"[^>]*>\s*<f', data):
                continue
            if empty(data, address) or numbers(data).get(address) == 0:
                data = put(data, address, value)
    texts = form.cell_texts(main, shared)
    if name_date(path) != day or FORM_MARK not in (texts.get("A3"), texts.get("A5")):
        return data, {}                         # у зовсім старій формі коментар і тривоги за інший день
    marks = {COMMENT if texts.get("A3") == FORM_MARK else OLD_COMMENT: COMMENT, **dict(zip(alert_cells(main, shared), alerts))}
    words = {to: v for a, to in marks.items() if (v := contents(main, shared, a)) is not None}
    if day in places and words.get(COMMENT) == contents(old, shared, f"{DRAFT}{places[day]}"):
        words.pop(COMMENT, None)                # чернетку програма складе заново
    return data, words


def keep_alerts(main, data, shared):
    """Дописує в архів тривалість тривог дня, за який складено основу: далі її таблиця очищується."""
    cells, last = numbers(data), int(alert_cells(main, shared)[-1][1:])
    row = date_rows(data).get(xlsx.as_date(cells.get(DATE_CELL)))
    total = numbers(main).get(f"F{last + 1}")    # підсумок стоїть одразу під переліком
    return put(data, f"{ALERTED}{row}", total) if row and total is not None and empty(data, f"{ALERTED}{row}") else data


def archive_alerts(data, rows, day):
    """Тривалість тривог за попередні дні місяця: їх підсумовує місячний звіт. Внесене не змінює."""
    added, missing = [], []
    for date in sorted((d for d in rows if day.replace(day=1) <= d < day), reverse=True):
        if not empty(data, f"{ALERTED}{rows[date]}"):
            continue
        # два дні поспіль без відповіді: джерела недоступні, решту не питаємо
        alerts = sirens.day_alerts(date)[0] if len(missing) < 2 else None
        if alerts is None:
            missing.append(date)
            continue
        data = put(data, f"{ALERTED}{rows[date]}", sum(b - a for a, b in alerts if b is not None) / 1440)
        added.append(date)
    notes = [f"тривоги за попередні дні місяця внесено в архів: {len(added)} дн."] if added else []
    if missing:
        notes.append("УВАГА, у місячному звіті немає тривог за " + ", ".join(f"{d:%d.%m}" for d in sorted(missing)))
    return data, notes


def mark_days(data, rows, day):
    """Позначає дні реєстрації: від першого відстрілу поспіль, разом із днями без нього."""
    cells = numbers(data)
    last = max((d for d, n in rows.items() if d <= day and cells.get(f"{MARK}{n}")), default=None)
    first = min((d for d, n in rows.items() if d <= day and cells.get(f"K{n}")), default=None)
    for date in sorted(d for d in rows if d <= day and (last and d > last or not last and first and d >= first)):
        data = put(data, f"{MARK}{rows[date]}", 1)
    return data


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
    """Вносить буріння за всі дні до дати файлу буріння. Повертає (текст аркуша, [рядки для звіту]).

    Дні після дати файлу не чіпаємо, бо скільки тоді пробурено, невідомо.
    """
    cells, notes, added, differ = numbers(data), [], [], []

    def split(values):
        return ", ".join(f"{kind} {values[c]:.0f}" for c, kind in DRILLED.items())
    for date in sorted(d for d in rows if d <= min(day, drilled.dated)):
        holes = (drilled.days.get(date) or {}).values()
        values = {c: sum(h.group == kind for h in holes) for c, kind in DRILLED.items()}
        now = {c: cells.get(f"{c}{rows[date]}") for c in DRILLED}
        if all(values[c] == (now[c] or 0) for c in DRILLED) and (date != day or None not in now.values()):
            continue
        for column, value in values.items():
            data = put(data, f"{column}{rows[date]}", value)
        if any(now.values()):
            differ.append(f"{date:%d.%m} ({split({c: now[c] or 0 for c in DRILLED})} -> {split(values)})")
        elif date != day:
            added.append(f"{date:%d.%m} ({split(values)})")
    cells = numbers(data)
    if drilled.dated < day:
        notes.append(f"УВАГА, буріння за день не внесено: останній файл буріння за {drilled.dated:%d.%m.%Y}")
    else:
        notes.append("пробурено за день: " + split({c: cells.get(f"{c}{rows[day]}", 0) for c in DRILLED}))
    if added:
        notes.append("буріння: внесено пропущені дні: " + ", ".join(added))
    if differ:
        notes.append("УВАГА, буріння: внесене раніше замінено за файлом буріння: " + "; ".join(differ))
    total = sum(cells.get(f"{c}{n}", 0) for c in DRILLED for d, n in rows.items() if d <= day)
    expected = sum(len(holes or ()) for d, holes in drilled.days.items() if d <= day)
    notes.append(f"пробурено за проєкт: {total:.0f}, збігається з файлом буріння" if total == expected else
                 f"УВАГА, пробурено за проєкт: у дейліку {total:.0f}, у файлі буріння {expected}")
    return data, notes


def fill_day(data, shared, number, values, titles, what, keep=False):
    """Вносить {графа: значення} дня. Повертає (текст аркуша, рядок для звіту).

    Внесене раніше, яке відрізняється від даних, замінює і повідомляє; keep: лишає внесене.
    """
    differ = []

    def shown(value):
        return format(value, "g") if isinstance(value, float) else value
    for column, value in values.items():
        address = f"{column}{number}"
        now = contents(data, shared, address)
        if keep and now is not None:
            values = {**values, column: now}
            continue
        if now == value:
            continue
        if now is not None and (now or value):
            differ.append(f"{titles[column]} {shown(now)} -> {shown(value)}")
        data = put(data, address, value)
    note = f"{what}: " + ", ".join(f"{titles[c]} {shown(v)}" for c, v in values.items())
    return data, note + (f". УВАГА, замінено внесене раніше: {'; '.join(differ)}" if differ else "")


def fill_shots(data, shared, rows, day, history, drilled):
    """Відпрацьовані ПЗ за рапортами сейсмостанції за всі дні. Повертає (текст аркуша, [рядки для звіту]).

    history: {дата: {ПЗ: Shot}}. ПЗ, відпрацьований ще раз в інший день, іде лише в повторні,
    тож за проєкт він рахується один раз, як на карті.
    """
    notes, done, unknown = [], set(), []
    kinds = {n: h.group for holes in (drilled.days.values() if drilled else ()) for n, h in (holes or {}).items()}
    for date in sorted(d for d in history if d <= day and d in rows):
        shots = history[date]
        fresh, again = ([s for n, s in shots.items() if (n in done) == repeated] for repeated in (False, True))
        blasts = [kinds.get(s.number, "E1") for s in fresh if s.group == "E"]
        unknown += [s.number for s in fresh if s.group == "E" and s.number not in kinds]
        done |= shots.keys()
        values = {"H": len(fresh) - len(blasts), "I": blasts.count("E1"), "J": blasts.count("E2")}
        more = {"R": sum(s.group != "E" for s in again), "T": sum(s.group == "E" for s in again)}
        values |= {c: v for c, v in more.items() if v or contents(data, shared, f"{c}{rows[date]}")}
        if date != day:                         # порожнє в минулому дні і є нуль
            values = {c: v for c, v in values.items() if v or contents(data, shared, f"{c}{rows[date]}")}
        data, note = fill_day(data, shared, rows[date], values, RECORDED,
                              "відпрацьовано за день" if date == day else f"відпрацьовано {date:%d.%m}")
        if date == day or "УВАГА" in note:
            notes.append(note)
    if unknown:
        notes.append(f"УВАГА, немає у файлі буріння, рахуємо як E1: {maps.listed(unknown)}")
    return data, notes


def equipment_day(work):
    """{графа: число} роботи з нодами за добу, див. nodes.day_work."""
    return {"AA": len(work["fresh"]), "AB": len(work["picked"]),
            "AC": len(work["checked"]) + len(work["turned"]), "AD": len(work["turned"])}


def fill_field(data, shared, rows, day, field, drilled):
    """Погода, відпрацьовані ф.с. і обладнання за день. Повертає (текст аркуша, [рядки для звіту])."""
    number, notes, sky = rows[day], [], field.get("weather")
    if sky:
        data, note = fill_day(data, shared, number, {
            "D": weather.whole(sky.low), "E": weather.whole(sky.high),
            "F": f"{weather.whole(sky.calm)}-{weather.whole(sky.gust)}", "G": round(sky.rain, 1),
            **dict(zip(("CT", "CU", "CV", "CW", "CX"), (round(v, 1) for v in weather.speeds(sky))))}, WEATHER, "погода",
            sky.ends < LATE)
        notes.append(note)
        if sky.ends < LATE:
            notes.append(f"УВАГА, дані метеостанцій лише до {sky.ends // 60:02d}:{sky.ends % 60:02d}, доба неповна")
    history = field.get("history") or {}
    data, said = fill_shots(data, shared, rows, day, history, drilled)
    notes += said
    if day not in history:
        notes.append("УВАГА, ф.с. за день не внесено: немає даних сейсмостанції")
    elif history[day]:
        notes.append("УВАГА, забраковані ф.с. внесіть вручну: графік ф.с. показує записані без браку")
    work = field.get("work")
    if work is None:
        notes.append("УВАГА, обладнання за день не внесено: немає придатних NodeStatus за сьогодні і вчора")
    else:
        data, note = fill_day(data, shared, number, equipment_day(work), EQUIPMENT, "обладнання за день")
        notes.append(note)
    if (losses := field.get("losses")) is None:
        notes.append("УВАГА, втрачене й знайдене обладнання не внесено: немає переліку Quantum за цей день")
    else:
        data, said = fill_losses(data, shared, rows, day, losses)
        notes += said
    gaps = [d for d in sorted(rows) if 0 < (day - d).days <= GAP_DAYS
            and all(empty(data, f"{c}{rows[d]}") for c in EQUIPMENT)]
    for date in [d for d in gaps if field.get("gap_work") and d > field["since"]]:     # дейліка за той день не робили
        if (work := field["gap_work"](date)) is not None:
            data, note = fill_day(data, shared, rows[date], equipment_day(work), EQUIPMENT, f"обладнання за {date:%d.%m}")
            notes.append(note)
            gaps.remove(date)
    if gaps:
        notes.append("УВАГА, підсумки обладнання за проєкт неповні, не внесено дні: "
                     + ", ".join(f"{d:%d.%m}" for d in gaps))
    return data, notes


def fill_losses(data, shared, rows, day, losses):
    """Втрати за переліком Quantum: він накопичувальний. losses: див. equipment.by_days.

    Дні до першого запису переліку не чіпаємо. Серед ненайдених у переліку тих нод уже немає, тож їх
    повернення лишаємо в днях, де в дейліку знайдених більше, ніж у переліку.
    """
    cells, first = numbers(data), min(losses, default=day)
    changed, today = [], losses.get(day, (0, 0, 0))
    lost, _, found = (sum(cells.get(f"{c}{n}", 0) for d, n in rows.items() if d < first) for c in LOSSES)
    before = int(lost - found)
    for date in sorted(d for d in rows if first <= d <= day):
        values = list(losses.get(date, (0, 0, 0)))
        now = [contents(data, shared, f"{c}{rows[date]}") for c in LOSSES]
        if before > 0 and date != day and (extra := min(before, int(now[2] or 0) - values[2])) > 0:
            values[2], before = values[2] + extra, before - extra
        if [n or 0 for n in now] == values and (date != day or None not in now):
            continue
        for column, value in zip(LOSSES, values):
            data = put(data, f"{column}{rows[date]}", value)
        if any(now) or date != day:
            changed.append(f"{date:%d.%m} {'-'.join(f'{n or 0:g}' for n in now)} -> {'-'.join(map(str, values))}")
    notes = ["втрати за день: " + ", ".join(f"{name} {v}" for name, v in zip(LOSSES.values(), today))]
    if changed:
        notes.append("УВАГА, втрати замінено за переліком Quantum (не знайдено-пошкоджено-знайдено): "
                     + "; ".join(changed))
    if before > 0:
        notes.append(f"УВАГА, {before} нод, втрачених до {first:%d.%m}, у дейліку не повернуто, а в переліку їх немає")
    return data, notes


def fill_state(data, number, field, drilled, day):
    """Стан на кінець доби: ноди, готові й недобурені ПЗ. Повертає (текст аркуша, [рядки для звіту]).

    Ці графи веде лише програма, тож повторний запуск їх оновлює разом з картами. Чого немає, того не чіпає.
    """
    values, notes = {}, []
    if spread := field.get("spread"):
        values |= {c: spread[key] for c, (key, _) in SPREAD.items()}
        notes.append("стан нод: " + ", ".join(f"{name} {values[c]}" for c, (_, name) in SPREAD.items()))
    else:
        notes.append("УВАГА, стан нод не внесено: немає активної розстановки за цей день")
    if field.get("open") is not None:
        values |= {c: field["open"][kind] for c, (kind, _) in READY_KINDS.items()}
        values[READY] = sum(field["open"].values())
        notes.append(f"ПЗ, готові до відпрацювання: {values[READY]}, з них "
                     + ", ".join(f"{name} {values[c]}" for c, (_, name) in READY_KINDS.items()))
    else:
        notes.append("УВАГА, готові до відпрацювання ПЗ не внесено: немає проєкту MESA або активної розстановки")
    if drilled:
        done = field.get("finished") or ()
        left = [h.group for d, holes in drilled.days.items() if d <= day
                for n, h in (holes or {}).items() if not h.full and n not in done]
        values |= {c: left.count(kind) for c, kind in UNDER.items()}
        notes.append("недобурені: " + ", ".join(f"{kind} {values[c]}" for c, kind in UNDER.items()))
    now = numbers(data)
    for column, value in values.items():
        if now.get(f"{column}{number}") != value:
            data = put(data, f"{column}{number}", value)
    return data, notes


def clock(minute):
    return f"{minute // 60:02d}:{minute % 60:02d}"


def compose(data, number, sky):
    """Чернетка коментаря: лише роботи, які видно з внесених за день чисел."""
    cells = numbers(data)

    def listed(names, tail=""):
        """Види робіт з кількістю через кому, останній через «та»; перша літера велика."""
        parts = [f"{name} ({n:.0f}{unit})" for column, name, unit in names if (n := cells.get(f"{column}{number}"))]
        text = " та ".join(filter(None, (", ".join(parts[:-1]), *parts[-1:])))
        return f"{text[0].upper()}{text[1:]}{tail}." if text else ""
    blasts, holes = (sum(cells.get(f"{c}{number}", 0) for c in columns) for columns in ("IJ", DRILLED))
    shots = [f"{name} джерелами ({n:.0f} ПЗ)" for name, n in
             (("вібраційними", cells.get(f"H{number}", 0)), ("вибуховими", blasts)) if n]
    lines = [f"Відпрацювання {' та '.join(shots)}." if shots else "",
             listed((("U", "розбивка ПП", ""), ("X", "розбивка ПЗ", ""), ("V", "відновлення ПП", ""),
                     ("Y", "відновлення ПЗ", ""), ("W", "перекоординація ПП", ""), ("Z", "перекоординація ПЗ", ""))),
             f"Буріння ({holes:.0f} ПЗ)." if holes else "",
             listed((("AA", "розстановка", ""), ("AB", "збір", ""), ("AC", "верифікація", ""),
                     ("AD", "ротація", "")), " нодів")]
    if sky and sky.periods:
        spans = sky.periods if len(sky.periods) <= 3 else [(sky.periods[0][0], sky.periods[-1][1])]
        lines.append(("Дощ: " if spans is sky.periods else "Дощ з перервами: ")
                     + ", ".join(f"{clock(a)}–{clock(b)}" for a, b in spans) + ".")
    return " ".join(filter(None, lines))


def fill_comment(main, data, shared, number, sky):
    """Ставить чернетку коментаря, якщо його ще ніхто не писав. Повертає (обидва аркуші, [рядки для звіту]).

    Чернетка лежить і на «Заповнювати»: доки коментар з нею збігається, його не правили і можна оновити.
    """
    place, text = f"{DRAFT}{number}", compose(data, number, sky)
    written, before = contents(main, shared, COMMENT), contents(data, shared, place)
    if written and written != before:
        return main, data, ["коментар внесено вручну, не змінено"]
    if not text:
        return main, data, ["УВАГА, чернетку коментаря не складено: за день немає внесених робіт"]
    if text != written:
        main = put(main, COMMENT, text)
    if text != before:
        data = put(data, place, text)
    return main, data, ["УВАГА, коментар є чернеткою з чисел за день: перевірте його і допишіть причини"]


def calculate(book, paths, changed, shared):
    """Рахує формули на всіх вкладках і числа діаграм. Повертає [рядки для звіту]."""
    sheets = {name: changed.get(p) or book.read(p).decode("utf-8") for name, p in paths.items()}
    counted = calc.Book(sheets, shared)
    for name, text in sheets.items():
        changed[paths[name]] = counted.write(name, text)
    for part in book.namelist():
        if re.fullmatch(r"xl/charts/chart\d+\.xml", part):
            changed[part] = counted.chart(changed.get(part) or book.read(part).decode("utf-8"))
    return [f"УВАГА, не пораховано формули: {', '.join(counted.unknown)}"] if counted.unknown else []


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


def fill_header(main, shared, day, same):
    """Партія і прізвища за вахтою цього дня. Повертає («Дейлік», [рядки для звіту]).

    same: файл уже складено за цей день, тож про заміну в ньому повідомляємо.
    """
    found, notes = shifts.header(TEMPLATES / shifts.FILE, day)
    replaced = []
    for address, value in found.items():
        now = contents(main, shared, address)
        if value != now:
            main = put(main, address, value)
            if same and now:
                replaced.append(f"{now} -> {value}")
    if found:
        notes.insert(0, "шапка за вахтою: " + ", ".join(found.values()))
    if replaced:
        notes.append("УВАГА, у шапці замінено: " + "; ".join(replaced))
    return main, notes


def fill_rain(main, shared, sky, fresh):
    """Періоди дощу на «Дейлік». Новий файл (fresh) починаємо з порожніх, заповнені вручну не чіпаємо."""
    texts = form.cell_texts(main, shared)
    column, top = form.find(texts, form.RAIN)
    last = form.find(texts, form.ALERTS)[1]
    left, right = xlsx.letters(column), xlsx.letters(column + 1)
    places = [(f"{left}{r}", f"{right}{r}") for r in range(top + 2, last)]
    if fresh:
        for address in (a for pair in places for a in pair if not empty(main, a)):
            main = put(main, address, None)
    periods = sky.periods if sky else []
    if texts.get(places[0][0]) in (NO_RAIN[0], NO_WEATHER[0]):      # слова програма писала сама
        for address in places[0]:
            main = put(main, address, None)
    if not periods and all(empty(main, a) for pair in places for a in pair):
        for address, word in zip(places[0], NO_RAIN if sky else NO_WEATHER):
            main = put(main, address, word)
    if not periods or any(not empty(main, a) for pair in places for a in pair):
        return main, []
    for pair, period in zip(places, periods):
        for address, minute in zip(pair, period):
            main = put(main, address, minute / 1440)
    return main, [f"періодів дощу: {len(periods)}, метеостанція {sky.wet.name}"] + (
        [f"УВАГА, у таблицю вмістилося лише {len(places)}"] if len(periods) > len(places) else [])


def fill_alerts(main, shared, day):
    """Тривоги дня на «Дейлік». Повертає (текст, [рядки для звіту], чи лишилося щось внести вручну).

    Внесене не переписуємо, лише дописуємо той самий перелік: дейлік могли скласти до кінця доби.
    """
    alerts, notes = sirens.day_alerts(day)
    cells = alert_cells(main, shared)
    rows = [cells[i:i + 3] for i in range(0, len(cells), 3)]
    if contents(main, shared, cells[2]) in (NO_ALERTS, NO_SOURCE):
        main = put(main, cells[2], None)
    blank = all(empty(main, a) for a in cells)
    if alerts is None:
        return (put(main, cells[2], NO_SOURCE) if blank else main,
                notes + ["УВАГА, тривоги не внесено: внесіть їх вручну"], True)
    if not alerts and blank:
        main = put(main, cells[2], NO_ALERTS)
    values = numbers(main)
    now = [tuple(None if (v := values.get(a)) is None else round(v * 1440) for a in row[:2])
           for row in rows if not all(empty(main, a) for a in row[:2])]

    def same(mine, known):
        """Джерела й ручний запис можуть розійтися на хвилину; порожній кінець: тривога ще тривала."""
        return all(m is not None and k is not None and abs(m - k) < 2 or i and m is None
                   for i, (m, k) in enumerate(zip(mine, known)))

    if len(now) > len(alerts) or not all(map(same, now, alerts)):
        return main, notes + [f"УВАГА, внесені раніше тривоги не змінено: у дейліку {sirens.listed(now)}, "
                              f"за даними {sirens.listed(alerts)}"], True
    for row, alert in zip(rows, alerts):
        for address, value in zip(row, (*(None if m is None else m / 1440 for m in alert), sirens.AREA)):
            if value is not None and empty(main, address):
                main = put(main, address, value)
    if not alerts:
        return main, notes + ["тривог за добу не було"], False
    total = sum(b - a for a, b in alerts if b is not None)
    notes.append(f"тривог {len(alerts)}, разом {sirens.clock(total)}: {sirens.listed(alerts)}")
    if len(alerts) > len(rows):
        notes.append(f"УВАГА, у таблицю вмістилося лише {len(rows)} тривог з {len(alerts)}")
    return main, notes, len(alerts) > len(rows)


def fill(folder, day, stamp, set_aside, drilled=None, field=None):
    """Створює або оновлює дейлік за день. Повертає (файл, [рядки для звіту]).

    drilled: drilling.Known або None, якщо файлу буріння немає.
    field: {"meteo": папка станції за день, "config": налаштування з ключами ecowitt.net,
    "active": [(x, y)] ПП активної розстановки, "contour": полігони площі робіт,
    "history": {дата: {ПЗ: Shot}} за рапортами сейсмостанції, "planned": {клітинка: проєктна кількість},
    "work": робота з нодами за добу, "gap_work": функція, що дає її за дату після шаблону,
    "spread": числа активної розстановки, "open": скільки ПЗ готові {"S": вібро, "E": вибух}, "finished": відпрацьовані ПЗ,
    "losses": числа втрат за дні з equipment.by_days,
    "maps": папка карт дня, "photos": папка або список фото дня}; чого немає, того не вносимо.
    folder: папка топозагону за цей день; set_aside(шлях, stamp) прибирає замінений файл.
    """
    files, _ = topo.find_files(folder)
    if "daily" not in files:
        raise mesa.MesaError("немає Daily_report топозагону")
    crew = crew_rows(files["daily"])
    if day not in crew:
        raise mesa.MesaError(f"у Daily_report топозагону немає рядка за {day:%d.%m.%Y}")
    base, target, template, since, old = find_base(day)
    field = {**(field or {}), "since": since}
    notes = [f"основа: {base.name}"]
    paths, main, data, whole, shared = read_book(base)
    original = main, data
    if base == template and day < since:
        data = clear_after(data, day)
    if base != template:                        # план міг змінитися в шаблоні після складання основи
        _, _, latest, _, words = read_book(template)
        plan = contents(latest, words, PLAN)
        if plan is not None and plan != contents(data, shared, PLAN):
            data = put(data, PLAN, plan)
    if day not in date_rows(data):
        data = add_dates(data, day)
    month_end = (day.replace(day=1) + dt.timedelta(days=31)).replace(day=1) - dt.timedelta(days=1)
    if month_end not in date_rows(data):        # графік ф.с. показує весь місяць
        data = add_dates(data, month_end)
    alerts = alert_cells(main, shared)
    if base != target and not (base == template and day == since):     # коментар і тривоги за інший день
        if base != template:
            data = keep_alerts(main, data, shared)
        for address in (COMMENT, *alerts):
            if not empty(main, address):
                main = put(main, address, None)
    for path in old:
        data, words = carry_over(data, path, since, day, alerts)
        for address, value in words.items():
            if empty(main, address):            # коментар і тривоги з шаблону за цей самий день важливіші
                main = put(main, address, value)
        if name_date(path) > since:
            notes.append(f"{path.name} старої форми: внесене в ньому перенесено, дейлік складено за шаблоном")
    rows, cells = date_rows(data), numbers(data)

    for address, name in PLANNED.items():
        value, now = (field.get("planned") or {}).get(address), cells.get(address)
        if value and value != now:
            data = put(data, address, value)
            notes.append(f"УВАГА, {name}: {now or 0:.0f} -> {value}, як на картах")
    differ, added, staked = [], [], staked_days(folder.parent, day, crew, field.get("dropped") or ())
    for date in sorted(d for d in crew if d <= day and d in rows):
        values, number = crew_values(crew[date]), rows[date]
        values |= {c: counts[date] for c, counts in staked.items() if date in counts}
        now = {c: cells.get(f"{c}{number}") for c in COLUMNS}
        # порожню графу топозагону карта рахує як нуль
        values |= {c: 0 for c, v in now.items() if v and c not in values}
        wrong = {c: v for c, v in values.items() if v != (now[c] or 0)}
        if date == day:
            wrong = {c: v for c, v in values.items() if v != now[c]}
            replaced = [f"{COLUMNS[c][2]} {now[c]:.0f} -> {v}" for c, v in wrong.items()
                        if now[c] is not None]
            if replaced:
                notes.append("УВАГА, замінено значення за цей день: " + "; ".join(replaced))
        elif any(v is not None for v in now.values()):
            if wrong:
                differ.append(f"{date:%d.%m} ({', '.join(f'{COLUMNS[c][2]} {now[c] or 0:.0f} -> {v}' for c, v in wrong.items())})")
        elif wrong:
            added.append(f"{date:%d.%m}")
        for column, value in wrong.items():
            data = put(data, f"{column}{number}", value)
    if drilled:
        data, about = fill_drilled(data, rows, day, drilled)
    else:
        about = ["УВАГА, буріння не внесено: немає придатного файлу буріння"]
    if field.get("meteo") or field.get("config"):
        field["weather"], said = weather.day_weather(field.get("meteo"), day, field.get("config"),
                                                     field.get("active"), field.get("contour"))
        about += said
    data, said = fill_field(data, shared, rows, day, field, drilled)
    about += said
    data = mark_days(data, rows, day)
    data, said = fill_state(data, rows[day], field, drilled, day)
    about += said
    main, said = fill_header(main, shared, day, base == target)
    about += said
    main, wet = fill_rain(main, shared, field.get("weather"), base != target)
    about += wet
    main, said, by_hand = fill_alerts(main, shared, day)
    about += said
    data, said = archive_alerts(data, rows, day)
    about += said
    main, data, said = fill_comment(main, data, shared, rows[day], field.get("weather"))
    about += said
    if numbers(data).get(DATE_CELL) != serial(day):
        data = put(data, DATE_CELL, serial(day))

    # перевірка внесеного
    cells, number = numbers(data), rows[day]
    notes.append("за день: " + ", ".join(f"{COLUMNS[c][2]} {cells.get(f'{c}{number}', 0):.0f}"
                                         for c in COLUMNS))
    if added:
        notes.append("також внесено пропущені дні: " + ", ".join(added))
    for column, (kind, at) in TOTALS.items():
        total = sum(cells.get(f"{column}{n}", 0) for n in rows.values())
        name, stated = COLUMNS[column][2], crew[day].get(at)
        staked_all = len(topo.read_staked(files[kind, "all"])[0]) if (kind, "all") in files else stated
        text = f"{name} за проєкт: {total:.0f}"
        if total != staked_all:
            notes.append(f"УВАГА, {text}, у файлі {kind}_ALL "
                         + ("немає даних" if staked_all is None else f"{staked_all:.0f}"))
        else:
            notes.append(f"{text}, збігається з топозагоном" if stated == total else
                         f"{text}, як у файлі {kind}_ALL і на карті; у Daily_report топозагону "
                         + (f"{stated:.0f}" if isinstance(stated, float) else "не вказано"))
    if differ:
        notes.append("УВАГА, внесене за попередні дні замінено даними топозагону: "
                     + "; ".join(differ))

    notes += about
    changed, added, removed = {paths[MAIN]: main, paths[INPUT]: data}, {}, set()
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
        notes += calculate(book, paths, changed, shared)
    # числа вже пораховано; Excel перерахує їх після ручних змін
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
    notes.append(f"Вручну: причини в коментарі, {'тривоги, ' if by_hand else ''}витрати часу, забраковані ф.с., результат приймання"
                 + (", втрачене і знайдене обладнання" if field.get("losses") is None else ""))
    return target, notes
