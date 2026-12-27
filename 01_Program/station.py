# -*- coding: utf-8 -*-
"""Рапорти оператора сейсмостанції (Observer): які ПЗ і коли відпрацьовано.

Правила QC:
  1. Запис з коментарем Void - проба, а не відпрацьований ПЗ.
  2. Коментар ..._real_1306 означає, що оператор записав не той номер: відпрацьовано
     пікет 1306 тієї самої лінії.
  3. ПЗ рахується один раз, навіть якщо його відпрацьовано повторно.
  4. День, за який дані станції є, а записів немає, - день без відстрілу.
"""
import datetime as dt
import re
from collections import namedtuple

import mesa

# group: E вибуховий, S вібраційний, за типом запису
Shot = namedtuple("Shot", "number x y group")
# shots: {день: {номер ПЗ: Shot}}; absent: дні без даних станції; errors: критичні помилки
Record = namedtuple("Record", "shots absent errors notes")
NEEDED = ("Line Name", "Point Number", "Comment", "Date", "Easting", "Northing", "Process Type")
REAL = re.compile(r"_real_(\d+)", re.I)
MONTHS = ("jan", "feb", "mar", "apr", "may", "jun", "jul", "aug", "sep", "oct", "nov", "dec")


def written_date(text):
    """Dec 20, 2026 -> дата. Назви місяців у файлі завжди англійські."""
    month, day, year = re.fullmatch(r"(\w{3})\w*\.? (\d+), (\d{4})", text.strip()).groups()
    return dt.date(int(year), MONTHS.index(month.lower()) + 1, int(day))


def read(path, day):
    """Рапорт за день -> ({номер ПЗ: Shot}, критичні помилки, записи для журналу)."""
    names, shots, errors, notes = None, {}, [], []
    for at, line in enumerate(path.read_text(encoding="utf-8-sig", errors="replace").splitlines(), 1):
        row = [cell.strip() for cell in line.split("\t")]
        if row[0] == "File #":
            names = row
            if lost := [n for n in NEEDED if n not in names]:
                return {}, [f"{path.name}: немає граф {', '.join(lost)}"], []
        elif names and any(row):
            cells = dict(zip(names, row))
            comment = cells.get("Comment", "")
            if comment.lower() == "void":
                continue
            try:
                line_number, station = (int(float(cells[n])) for n in ("Line Name", "Point Number"))
                x, y, when = float(cells["Easting"]), float(cells["Northing"]), written_date(cells["Date"])
                kind = cells["Process Type"].upper()
            except (KeyError, ValueError, AttributeError):
                errors.append(f"{path.name}: не прочитано рядок {at}")
                continue
            number = line_number * 10000 + station
            if real := REAL.search(comment):
                number, wrong = line_number * 10000 + int(real[1]), number
                notes.append(f"запис {row[0]}: у рапорті ПЗ {mesa.label(wrong)}, за коментарем "
                             f"оператора відпрацьовано {mesa.label(number)}")
            if when != day:
                errors.append(f"{path.name}: запис {row[0]} має дату {when:%d.%m.%Y}")
            if number in shots:
                notes.append(f"ПЗ {mesa.label(number)} за {day:%d.%m} відпрацьовано повторно")
            shots[number] = Shot(number, x, y, "E" if kind.startswith("IMPULS") else "S")
    if names is None:
        errors.append(f"{path.name}: немає таблиці записів")
    return shots, errors, notes


def history(root, day):
    """Record: усі відпрацьовані ПЗ по днях до day включно за папками root\\<дата>."""
    shots, errors, notes, days = {}, [], [], set()
    for folder in sorted(root.glob("20??-??-??")):
        try:
            date = dt.date.fromisoformat(folder.name)
        except ValueError:
            continue
        files = [p for p in folder.rglob("*") if p.is_file()]
        if date > day or not files:
            continue
        days.add(date)
        reports = sorted(p for p in files if re.search(r"observer.*\.txt$", p.name, re.I))
        if not reports and any(p.suffix.lower() == ".segd" for p in files):
            errors.append(f"за {date:%d.%m.%Y} є записи Segd, але немає рапорту Observer")
            continue                         # скільки відпрацьовано, невідомо
        shots[date] = {}
        for path in reports:
            fresh, bad, said = read(path, date)
            shots[date].update(fresh)
            errors += bad
            notes += said if date == day else ()
    first = min(days, default=day)
    absent = [first + dt.timedelta(days=i) for i in range((day - first).days + 1)]
    return Record(shots, [d for d in absent if d not in days], errors, notes)
