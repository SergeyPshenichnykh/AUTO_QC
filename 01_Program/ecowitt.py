# -*- coding: utf-8 -*-
"""Записи метеостанцій за добу з ecowitt.net через офіційний API (лише читання).

Потрібні два ключі з кабінету ecowitt.net: Application Key і API Key. Їх вписують у config.json,
поля ecowitt_application_key та ecowitt_api_key. Пароль від сайту програмі не потрібен.
Опис API: https://doc.ecowitt.net. Записи через 5 хвилин сайт зберігає 90 днів.
Відповіді зберігаються в 02_Field_Data\\05_Meteo\\<дата>; повну добу вдруге не завантажуємо.
"""
import datetime as dt
import json
import re
import time
import urllib.error
import urllib.parse
import urllib.request
from pathlib import Path

URL = "https://api.ecowitt.net/api/v3/device/"
FOLDER = Path(__file__).resolve().parent.parent / "02_Field_Data" / "05_Meteo"
KEYS = ("ecowitt_application_key", "ecowitt_api_key")
STATIONS = "ecowitt_stations"               # у config.json: які станції враховувати
# порожні ключі програма сама допише в config.json, щоб було куди їх вставити
DEFAULTS = {**dict.fromkeys(KEYS, ""),
            STATIONS: ["Bodacva", "Gaivchina", "Promisel", "Railway", "Station", "Vasylky", "Zavodcke"]}
UNITS = {"temp_unitid": 1, "wind_speed_unitid": 6, "rainfall_unitid": 12}      # °C, м/с, мм
# величина -> де вона у відповіді; другий варіант для станцій з п'єзодатчиком дощу
FIELDS = {"temperature": ("outdoor.temperature",), "speed": ("wind.wind_speed",), "gust": ("wind.wind_gust",),
          "rate": ("rainfall.rain_rate", "rainfall_piezo.rain_rate"),
          "rain": ("rainfall.daily", "rainfall_piezo.daily")}
SPOTS = "stations.json"                     # у FOLDER: координати станцій, які сайт віддав востаннє
GROUPS = "outdoor,wind,rainfall,rainfall_piezo"
PAUSE = 1.2                                 # сайт приймає не більше одного запиту за секунду
BUSY = {-1, 45001}                          # сайт зайнятий: варто повторити
RETRIES = (5, 15)                           # секунди перед повторними спробами
ERRORS = {40010: "неправильний Application Key", 40011: "неправильний API Key",
          40017: "немає Application Key", 40018: "немає API Key", 48001: "ключ не має доступу"}


class SiteError(Exception):
    """Сайт не віддав дані; текст готовий для звіту, ключів у ньому немає."""


def ask(what, keys, **values):
    """Поле data з відповіді сайту. Адресу запиту в помилках не показуємо: у ній ключі."""
    query = urllib.parse.urlencode({"application_key": keys[0], "api_key": keys[1], **values})
    for pause in (*RETRIES, None):
        time.sleep(PAUSE)
        try:
            with urllib.request.urlopen(f"{URL}{what}?{query}", timeout=30) as reply:
                answer = json.load(reply)
            code = int(answer.get("code", 0))
            if code == 0:
                return answer.get("data") or {}
            trouble = ERRORS.get(code, f"код {code}, {answer.get('msg')}")
            if code not in BUSY:
                raise SiteError(trouble)
        except urllib.error.HTTPError as exc:
            trouble = f"HTTP {exc.code}"
        except (OSError, ValueError, AttributeError) as exc:
            trouble = f"немає зв'язку ({getattr(exc, 'reason', None) or type(exc).__name__})"
        if pause:
            time.sleep(pause)
    raise SiteError(trouble)


def devices(keys):
    """[{name, mac, imei, ...}] усіх метеостанцій акаунта."""
    found, page = [], 1
    while True:
        data = ask("list", keys, limit=50, page=page)
        found += [d for d in data.get("list") or [] if d.get("type", 1) == 1]
        if page >= int(data.get("totalPage") or 1):
            return found
        page += 1


def plain(name):
    return " ".join(str(name).split()).casefold()


def spots(listed):
    """{назва станції: (широта, довгота)}: де станції стоять зараз за сайтом."""
    found = {plain(d.get("name")): (number(d.get("latitude")), number(d.get("longitude"))) for d in listed}
    return {name: at for name, at in found.items() if all(at)}


def last_spots():
    """({назва: (широта, довгота)}, коли отримано) з останнього вдалого запиту; ({}, "") якщо його не було."""
    try:
        kept = json.loads((FOLDER / SPOTS).read_text(encoding="utf-8"))
        return {name: tuple(at) for name, at in kept["places"].items()}, kept["asked"]
    except (OSError, ValueError, KeyError, AttributeError, TypeError):
        return {}, ""


def keep_spots(places):
    """Зберігає координати станцій на випадок, коли сайту не буде. Повертає рядки для звіту."""
    try:
        FOLDER.mkdir(parents=True, exist_ok=True)
        (FOLDER / SPOTS).write_text(json.dumps(
            {"asked": f"{dt.datetime.now():%d.%m.%Y %H:%M}", "places": places}, ensure_ascii=False),
            encoding="utf-8")
    except OSError as exc:
        return [f"УВАГА, координати станцій не збережено на ПК: {exc}"]
    return []


def positions(config):
    """({назва: (широта, довгота)} станцій з переліку, [рядки для звіту]) для карти.

    Координати із сайту; якщо він не відповів, то останні збережені.
    """
    keys = tuple(str(config.get(k) or "").strip() for k in KEYS)
    wanted = {plain(n): str(n) for n in config.get(STATIONS) or []}
    notes, places = [], {}
    if all(keys):
        try:
            listed = devices(keys)
            places = spots(listed)
            notes += keep_spots(places)
            wanted = wanted or {plain(d.get("name")): str(d.get("name")) for d in listed}
        except SiteError as exc:
            notes.append(f"УВАГА, ecowitt.net не відповів: {exc}")
    if not places:
        places, asked = last_spots()
        if places:
            notes.append(f"УВАГА, координати метеостанцій взято з останнього запиту до сайту, {asked}")
    names = wanted or {name: name.title() for name in places}
    if places and (lost := [name for key, name in names.items() if key not in places]):
        notes.append(f"УВАГА, на ecowitt.net немає координат метеостанцій: {', '.join(lost)}")
    return {name: places[key] for key, name in names.items() if key in places}, notes


def number(value):
    try:
        return float(value)
    except (TypeError, ValueError):         # немає значення: «-»
        return None


def records(data, day):
    """(хвилини від початку доби, {величина: [число або None]}) за місцевим часом цього ПК."""
    series = {}
    for key, places in FIELDS.items():
        for place in places:
            group, field = place.split(".")
            block = data.get(group) if isinstance(data, dict) else None
            values = ((block or {}).get(field) or {}).get("list") or {}
            if values:
                break
        series[key] = {}
        for stamp, value in values.items():
            when = dt.datetime.fromtimestamp(int(stamp))
            if when.date() == day:
                series[key][when.hour * 60 + when.minute] = number(value)
    minutes = sorted(set().union(*series.values()))
    return minutes, {key: [found.get(m) for m in minutes] for key, found in series.items()}


def saved(folder):
    """{назва станції: збережена відповідь}."""
    found = {}
    for path in sorted(folder.glob("ecowitt_*.json")):
        try:
            kept = json.loads(path.read_text(encoding="utf-8"))
            found[kept["name"]] = kept
        except (OSError, ValueError, KeyError):
            pass                            # пошкоджений файл завантажимо ще раз
    return found


def fetch(day, config):
    """([(назва, хвилини, величини)], {назва: (широта, довгота)}, [рядки для звіту]) за добу."""
    keys = tuple(str(config.get(k) or "").strip() for k in KEYS)
    wanted = {plain(n) for n in config.get(STATIONS) or []}
    folder, notes, places = FOLDER / day.isoformat(), [], {}
    kept = saved(folder)
    ready = {n for n, k in kept.items() if k.get("whole")}
    if not all(keys):
        notes.append("УВАГА, ecowitt.net не використано: у config.json немає ключів ecowitt_application_key "
                     "і ecowitt_api_key")
    else:                                   # перелік питаємо й тоді, коли доба вже є: станції переставляють
        try:
            listed = devices(keys)
            places = spots(listed)
            notes += keep_spots(places)
            chosen = [d for d in listed if not wanted or plain(d.get("name")) in wanted]
            if extra := [str(d.get("name")) for d in listed if d not in chosen]:
                notes.append(f"станції акаунта, яких немає в {STATIONS}, не враховано: {', '.join(extra)}")
            if lost := wanted - {plain(d.get("name")) for d in listed}:
                notes.append(f"УВАГА, на ecowitt.net немає станцій: {', '.join(sorted(lost))}")
            for device in chosen:
                name = str(device.get("name"))
                if name in ready:
                    continue
                where = {"mac": device["mac"]} if device.get("mac") else {"imei": device.get("imei")}
                try:
                    asked = dt.datetime.now()
                    data = ask("history", keys, **where, **UNITS, call_back=GROUPS, cycle_type="5min",
                               start_date=f"{day} 00:00:00", end_date=f"{day} 23:59:59")
                except SiteError as exc:
                    notes.append(f"УВАГА, ecowitt.net не віддав станцію {name}: {exc}")
                    continue
                if not records(data, day)[0]:
                    notes.append(f"УВАГА, на ecowitt.net немає записів станції {name} за {day:%d.%m.%Y}")
                    continue
                # добу вважаємо остаточною, якщо запитали щонайменше за годину після її кінця
                over = dt.datetime.combine(day, dt.time()) + dt.timedelta(days=1, hours=1)
                kept[name] = {"name": name, "asked": f"{asked:%Y-%m-%d %H:%M}", "whole": asked >= over,
                              "data": data}
                try:
                    folder.mkdir(parents=True, exist_ok=True)
                    safe = re.sub(r"[^\w-]", "_", name)
                    file = folder / f"ecowitt_{safe}.json"
                    file.write_text(json.dumps(kept[name], ensure_ascii=False), encoding="utf-8")
                except OSError as exc:
                    notes.append(f"УВАГА, записи станції {name} не збережено на ПК: {exc}")
        except SiteError as exc:
            notes.append(f"УВАГА, ecowitt.net не відповів: {exc}")
    if not places:
        places, asked = last_spots()
        notes.append(f"УВАГА, координати станцій взято з останнього запиту до сайту, {asked}" if places
                     else "УВАГА, координат станцій немає: сайт їх не віддав")
    return [(name, *records(k["data"], day)) for name, k in sorted(kept.items())
            if not wanted or plain(name) in wanted], places, notes
