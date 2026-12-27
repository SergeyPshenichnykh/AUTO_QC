# -*- coding: utf-8 -*-
"""Повітряні тривоги за добу для дейліка.

Основне джерело: сторінка району на alerts.na-agency.com, там останні 30 тривог з точністю до хвилини.
Запасне, а для давніших дат єдине: відкритий набір офіційних даних ukrainealarm.com на GitHub
(Vadimkin/ukrainian-air-raid-sirens-dataset, оновлюється раз на добу). Обидва джерела беруть дані з
офіційної системи «Повітряна тривога».
Правила (звірено з дейліком за 05.12.2026): хвилини без округлення вгору; тривогу, що переходить через
північ, ділимо між добами: кінець 24:00, початок 00:00.
Повна доба зберігається в 02_Field_Data\\06_Alerts, вдруге її не завантажуємо.
"""
import csv
import datetime as dt
import html
import io
import json
import re
import urllib.error
import urllib.request
from pathlib import Path

FOLDER = Path(__file__).resolve().parent.parent / "02_Field_Data" / "06_Alerts"
AREA = "Миргородський"                      # так район підписано в дейліку
OBLAST, RAION, HROMADA = "Полтавська область", "Миргородський район", "Заводська"
SITE = "https://alerts.na-agency.com/region/108-myrhorodskyi-raion"
SPARE = ("https://raw.githubusercontent.com/Vadimkin/ukrainian-air-raid-sirens-dataset/main/"
         "datasets/official_data_uk.csv")
NAMES = {SITE: "alerts.na-agency.com", SPARE: "офіційні дані ukrainealarm.com (GitHub)"}
AGENT = {"User-Agent": "Mozilla/5.0"}
FRESH = dt.timedelta(minutes=5)             # стільки не перепитуємо джерело, коли дат багато
MIDNIGHT = 24 * 60
LOADED = {}                                 # {адреса: (коли, що прочитано)}


class SourceError(Exception):
    """Джерело не віддало дані; текст готовий для звіту."""


def load(url):
    """Текст за адресою."""
    try:
        with urllib.request.urlopen(urllib.request.Request(url, headers=AGENT), timeout=60) as reply:
            return reply.read().decode("utf-8")
    except urllib.error.HTTPError as exc:
        raise SourceError(f"HTTP {exc.code}")
    except (OSError, ValueError) as exc:
        raise SourceError(f"немає зв'язку ({getattr(exc, 'reason', None) or type(exc).__name__})")


def ours(name):
    return name in (OBLAST, RAION) or name.startswith(HROMADA)


def from_site(text):
    """([(початок, кінець або None)], з якої дати історія повна) зі сторінки району, час київський."""
    table = re.search(r'<table class="[^"]*table-history.*?</table>', text, re.S)
    if not table:
        raise SourceError("на сторінці немає таблиці історії, мабуть, сайт змінився")
    found, starts = [], []
    for row in re.findall(r"<tr>(.*?)</tr>", table[0], re.S):
        cells = {name: html.unescape(re.sub(r"<[^>]+>", "", body)).strip()
                 for name, body in re.findall(r'<td class="c-(\w+)"[^>]*>(.*?)</td>', row, re.S)}
        when = re.search(r'<time datetime="(\d{4}-\d\d-\d\dT\d\d:\d\d)', row)
        if not cells:
            continue                        # заголовок
        if not when or not {"region", "type", "end", "dur"} <= cells.keys():
            raise SourceError("рядок історії не прочитано, мабуть, сайт змінився")
        start, end = dt.datetime.fromisoformat(when[1]), None
        starts.append(start)
        if clock := re.fullmatch(r"(\d\d):(\d\d)", cells["end"]):
            # дати кінця на сайті немає: беремо ту, що найближча до початку плюс тривалість
            lasts = dt.timedelta(minutes=sum(
                int(n) * {"д": MIDNIGHT, "г": 60, "х": 1}[unit]
                for n, unit in re.findall(r"(\d+)\s*(д|г|х)", cells["dur"])))
            first = start.replace(hour=int(clock[1]), minute=int(clock[2]))
            end = min((first + dt.timedelta(days=n) for n in range(lasts.days + 3)),
                      key=lambda moment: abs(moment - start - lasts))
        if ours(cells["region"]) and cells["type"].startswith("Повітряна"):
            found.append((start, end))
    if not starts:
        raise SourceError("історія на сторінці порожня")
    return found, min(starts).date() + dt.timedelta(days=1)


def from_spare(text):
    """([(початок, кінець)], {дати, за які є хоч якісь дані}, останній запис) з CSV; час там UTC."""
    found, days, last = [], set(), dt.datetime.min
    for row in csv.DictReader(io.StringIO(text)):
        if not row["started_at"] or not row["finished_at"]:
            continue
        mine = row["oblast"] == OBLAST and (row["level"] == "oblast" or row["raion"] == RAION and (
            row["level"] == "raion" or (row["hromada"] or "").startswith(HROMADA)))
        # місцевий час цього ПК; переводити всі 200 тисяч рядків довго, тож для решти досить дати
        start, end = (dt.datetime.fromisoformat(row[k]) for k in ("started_at", "finished_at"))
        days.add(start.date())
        last = max(last, end.replace(tzinfo=None))
        if mine:
            found.append(tuple(t.astimezone().replace(second=0, microsecond=0, tzinfo=None)
                               for t in (start, end)))
    if not days:
        raise SourceError("файл порожній або змінився")
    return found, days, last


def known(url, parse):
    """Прочитане джерело; кілька хвилин беремо з пам'яті."""
    now = dt.datetime.now()
    if url not in LOADED or not dt.timedelta() <= now - LOADED[url][0] < FRESH:
        LOADED[url] = now, parse(load(url))
    return LOADED[url][1]


def clip(alerts, day):
    """[(початок, кінець або None)] у хвилинах доби; накладені одна на одну зведено в одну."""
    zero, found = dt.datetime.combine(day, dt.time()), []
    for start, end in sorted(alerts, key=lambda a: a[0]):
        first = max(0, int((start - zero).total_seconds() // 60))
        last = None if end is None else min(MIDNIGHT, int((end - zero).total_seconds() // 60))
        if first >= MIDNIGHT or last is not None and last <= first:
            continue
        if last is None and dt.datetime.now() >= zero + dt.timedelta(days=1):
            last = MIDNIGHT                 # триває досі, а доба вже минула
        if found and (found[-1][1] is None or first < found[-1][1]):
            if found[-1][1] is not None:
                found[-1][1] = None if last is None else max(found[-1][1], last)
            continue
        found.append([first, last])
    return [tuple(a) for a in found]


def day_alerts(day):
    """([(початок, кінець або None)] у хвилинах або None, якщо не вдалося, [рядки для звіту])."""
    path, notes = FOLDER / f"{day.isoformat()}.json", []
    try:
        kept = json.loads(path.read_text(encoding="utf-8"))
        return [tuple(a) for a in kept["alerts"]], [f"тривоги: {kept['source']}, збережено {kept['asked']}"]
    except (OSError, ValueError, KeyError, TypeError):
        pass                                # ще не завантажували
    alerts = source = None
    try:
        found, since = known(SITE, from_site)
        if day >= since:
            alerts, source = clip(found, day), NAMES[SITE]
    except SourceError as exc:
        notes.append(f"УВАГА, {NAMES[SITE]}: {exc}")
    if alerts is None:
        try:
            found, days, last = known(SPARE, from_spare)
            midnight = (dt.datetime.combine(day, dt.time()) + dt.timedelta(days=1)).astimezone(dt.timezone.utc)
            if day in days and last >= midnight.replace(tzinfo=None):
                alerts, source = clip(found, day), NAMES[SPARE]
            else:
                notes.append(f"УВАГА, {NAMES[SPARE]}: за {day:%d.%m.%Y} даних немає або вони неповні")
        except SourceError as exc:
            notes.append(f"УВАГА, {NAMES[SPARE]}: {exc}")
    if alerts is None:
        return None, notes
    notes.append(f"тривоги: {source}, район {AREA}")
    asked = LOADED[SITE if source == NAMES[SITE] else SPARE][0]
    if asked < dt.datetime.combine(day, dt.time()) + dt.timedelta(days=1, minutes=2):
        notes.append("УВАГА, доба ще не закінчилася, тривоги неповні: запустіть дату ще раз після 00:05")
    else:
        try:
            FOLDER.mkdir(parents=True, exist_ok=True)
            path.write_text(json.dumps({"source": source, "asked": f"{asked:%d.%m.%Y %H:%M}", "alerts": alerts},
                                       ensure_ascii=False), encoding="utf-8")
        except OSError as exc:
            notes.append(f"УВАГА, тривоги не збережено на ПК: {exc}")
    return alerts, notes


def clock(minute):
    return "триває" if minute is None else f"{minute // 60:02d}:{minute % 60:02d}"


def listed(alerts):
    return ", ".join(f"{clock(a)}-{clock(b)}" for a, b in alerts) or "немає"
