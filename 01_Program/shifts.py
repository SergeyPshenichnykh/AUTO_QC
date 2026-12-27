# -*- coding: utf-8 -*-
"""Шапка дейліка за вахтою: партія, начальник, геофізик QC і супервайзер.

Вахти міняються кожні два тижні в середу. Дейлік за день перезмінки складають і здають уже
наступного ранку, тому в ньому стоїть нова вахта.
Прізвища лежать у tool/Шапка_дейліка.xlsx, їх править людина.
"""
import datetime as dt
import re
import zipfile
from xml.etree import ElementTree

import xlsx

FILE = "Шапка_дейліка.xlsx"
CHANGE = dt.date(2026, 12, 9)                   # середа, коли заступила СП1
PERIOD = 14                                     # днів між перезмінками
PARTY = "Партія"
# графа файлу -> клітинка на «Дейлік»
PLACES = {PARTY: "K6", "Начальник партії": "C7", "Геофізик QC": "C8", "Супервайзер": "C9"}


def party(day):
    """Номер партії, за якою йде дейлік цього дня."""
    return 1 if (day - CHANGE).days // PERIOD % 2 == 0 else 2


def header(path, day):
    """({клітинка: текст}, [зауваження]) для дати day."""
    ours = party(day)
    try:
        rows = next(iter(xlsx.read(path).values()))
    except FileNotFoundError:
        return {}, [f"УВАГА, шапку не змінено, має бути партія №{ours}: немає файлу {path}"]
    except (OSError, KeyError, StopIteration, zipfile.BadZipFile, ElementTree.ParseError) as exc:
        return {}, [f"УВАГА, шапку не змінено, має бути партія №{ours}: {path.name} не прочитано ({exc})"]
    places = {}
    for row in rows:
        if not places:
            named = {str(value).strip(): at for at, value in row.items()}
            places = {title: named[title] for title in PLACES} if PLACES.keys() <= named.keys() else {}
        elif (found := re.search(r"\d+", str(row.get(places[PARTY], "")))) and int(found[0]) == ours:
            names = {title: str(row.get(at, "")).strip() for title, at in places.items()}
            missing = [title.lower() for title, name in names.items() if not name]
            names[PARTY] = f"№{ours}"
            return ({PLACES[title]: name for title, name in names.items() if name},
                    [f"УВАГА, у файлі {path.name} для СП{ours} не вказано: {', '.join(missing)}"] if missing else [])
    return {}, [f"УВАГА, шапку не змінено: у файлі {path.name} "
                + (f"немає рядка СП{ours}" if places else f"немає граф: {', '.join(PLACES)}")]
