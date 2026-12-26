# -*- coding: utf-8 -*-
"""Файли зауважень для підрозділів: по одному .xlsx на топозагін, Quantum, сейсмостанцію, буріння і MESA.

Перший аркуш - короткий текст, готовий до відправки: висновок, що виправити, що уточнити.
Далі карти й повні списки точок. Карти щоденного звіту з 04_Maps вставляємо файлом як є; карти точок
із зауваженнями мають те саме оформлення, у них лише свої шари й номери точок.
Програма ці файли лише створює, надсилає їх QC.

Правила:
  1. «Зауважень немає» пишемо, лише коли все перевірено і нічого не знайдено.
  2. Зауваження, для якого тут немає окремого тексту, іде у файл словами звіту: нічого не губиться.
  3. Власні збої програми (карти, дейлік, копії, списки QC) підрозділам не показуємо.
"""
import datetime as dt
import re

import maps
import mesa
import receivers
import topo
import xlsx

FOLDER = "Зауваження"                     # у папці дня поруч зі звітом
# з цієї дати випавші ПП активні в проєкті MESA на прохання QC, помилкою це не вважається
DROPPED_ASKED = dt.date(2026, 12, 24)
SHOWN = 10                                # стільки точок називаємо в тексті, решта на аркуші
NAMED = 40                                # на карті підписуємо точки, якщо в групі їх не більше
CREWS = {"mesa": "Проєкт MESA", "topo": "Топозагін", "nodes": "Quantum", "station": "Сейсмостанція",
         "drilling": "Буріння"}
# власні справи програми й QC, а не підрозділу
OURS = re.compile(r"карт[аиу] |дейлік|копі[яїю] |спис(ок|ки) |немає списку|папку на сервері|не скопійовано"
                  r"|програма скопіювала|файли за цю дату|сервер прочитано|у sources|перевірку .* перервано"
                  r"|файли на ПК|рапорти Observer не прочитано|погоджений ПЗ|.*не всі папки на сервері")
LABEL = re.compile(r"\b(\d{3,4})/(\d{4})\b")
RED, AMBER, GREEN = "bad", "wait", "good"  # стилі рядка з висновком


class Letter:
    """Зміст одного файлу."""

    def __init__(self, crew, day):
        self.crew, self.day = crew, day
        self.fix, self.ask, self.note, self.gaps = [], [], [], []
        self.against = []                  # підсумок звірки денних файлів топозагону з ALL
        self.book, self.layers = {}, []    # аркуші; [(назва, English, колір, {номер: (x, y)})] для карти
        self.ready, self.numbered = [], False      # [(аркуш, що це, файл затвердженої карти)]; чи підписати на ній номери
        self.maps = []                     # аркуші з картами, які вдалося зробити
        self.codes, self.planned = {}, {}  # {номер ПЗ: код типу}; {номер: (x, y)} активних ПЗ проєкту
        self.empty = ""                    # чому перевіряти нічого

    def sheet(self, name, rows):
        """Додає аркуш і повертає посилання на нього для тексту."""
        name = capital(re.sub(r"[\[\]:*?/\\']", " ", name).strip())
        if len(name) > 31:                   # довші назви Excel не приймає
            name = name[:32].rpartition(" ")[0].rstrip(" ,") or name[:31]
        base, number = name, 2
        while name in self.book:
            name, number = f"{base[:28]} {number}", number + 1
        self.book[name] = rows
        return f"Список: аркуш «{name}»."

    def mark(self, name, english, color, places):
        """Точки зауваження на карту; ПП і ПЗ з однією назвою йдуть в один шар."""
        if places := {n: tuple(p[:2]) for n, p in places.items() if p}:
            same = next((layer for known, _, _, layer in self.layers if known == name), None)
            if same is None:
                self.layers.append((name, english, color, places))
            else:
                same.update(places)

    def shots(self, project):
        """Запам'ятовує типи й місця ПЗ проєкту MESA, щоб малювати їх як на карті розбивки."""
        for p in (project["whole"] or {}).get("S", ()):
            if p.active or p.number not in self.codes:
                self.codes[p.number] = p.code
            if p.active:
                self.planned[p.number] = p.x, p.y

    def group(self, number):
        """Група значка в maps.STYLES: R для ПП, E або S для ПЗ."""
        return maps.group_of("SPs", self.codes[number]) if number in self.codes else "R"

    def verdict(self):
        """(текст, стиль) висновку."""
        rest = " Перевірено не все, подробиці нижче." if self.gaps else ""
        if self.empty:
            return self.empty, RED
        if self.fix:
            return f"ПЕРЕВІРКУ НЕ ПРОЙДЕНО, потрібні виправлення: {len(self.fix)}.{rest}", RED
        if self.ask:
            return f"ПОМИЛОК НЕ ЗНАЙДЕНО, але є що уточнити: {len(self.ask)}.{rest}", AMBER
        if self.gaps:
            return "ПЕРЕВІРЕНО НЕ ВСЕ. У перевіреному зауважень немає.", AMBER
        return "ПЕРЕВІРКУ ПРОЙДЕНО, зауважень немає.", GREEN

    def lines(self):
        """Перший аркуш: [(текст, стиль, аркуш для посилання)]."""
        text, style = self.verdict()
        result = [(f"{self.crew}: результат перевірки QC за {self.day:%d.%m.%Y}", "title", ""),
                  (text, style, "")]
        for name, items in (("Звірка денних SPS/RPS з ALL", self.against), ("Що виправити", self.fix), ("Що уточнити", self.ask),
                            ("Не перевірено", self.gaps), ("До відома", self.note)):
            if items:
                result += [("", "text", ""), (name, "head", "")]
                result += [(f"{i}. {t}" if len(items) > 1 else t, "text", "") for i, t in enumerate(items, 1)]
        sheets = [(name if name.startswith("Карта") else f"Карта: {name}", name) for name in self.maps]
        sheets += [(f"{name}: {len(rows) - 1}", name) for name, rows in self.book.items()]
        if sheets:
            result += [("", "text", ""), ("Аркуші цього файлу", "head", "")]
            result += [(text, "link", name) for text, name in sheets]
        return result


def few(numbers):
    """Перші точки списку для тексту."""
    numbers = list(numbers)
    more = f" та ще {len(numbers) - SHOWN}" if len(numbers) > SHOWN else ""
    return ", ".join(map(mesa.label, numbers[:SHOWN])) + more


def number_of(label):
    line, station = label.split("/")
    return int(line) * 10000 + int(station)


def capital(text):
    return text[:1].upper() + text[1:]


def places(whole):
    """{номер: (x, y)} усіх пунктів проєкту; активний пункт має перевагу над неактивним."""
    return {p.number: (p.x, p.y) for p in sorted(whole or (), key=lambda p: bool(p.active))}


def groups(result):
    """Рядки таблиці звіту за зауваженнями: {зауваження: [(номер, подробиця)]}."""
    found = {}
    for title, label, detail in result["table"]:
        if LABEL.fullmatch(label):
            found.setdefault(title, []).append((number_of(label), detail))
    return found


def rows_of(items):
    return [("Лінія", "Пікет", "Подробиці"), *((*mesa.split(n), detail) for n, detail in items)]


def the_rest(letter, result, known, where):
    """Зауваження без окремого тексту: словами звіту, з аркушем і точками на карті."""
    listed, failed = groups(result), {*result["skipped"], *result["broken"]}     # failed: у «Не перевірено»
    for text in [t for _, t in result["critical"]] + result["remarks"]:
        title = next((t for t in sorted(listed, key=len, reverse=True) if text.startswith(f"{t}: ")), "")
        if text in failed or OURS.match(text) or any(re.match(pattern, text) for pattern in known):
            continue
        if not title:
            letter.fix.append(capital(text.rstrip(".")) + ".")
            continue
        items = listed[title]
        place = letter.sheet(title, rows_of(items))
        letter.fix.append(f"{capital(title)}: {len(items)}. {few(n for n, _ in items)}. {place}")
        letter.mark("Інші зауваження", "Other remarks", REST, {n: where.get(n) for n, _ in items})


def gaps_of(letter, result):
    lacks = result["skipped"] or ([] if result["done"] else ["програма не дійшла до цієї перевірки"])
    letter.gaps += dict.fromkeys(capital(t.rstrip(".")) + "." for t in lacks)


def nothing(letter, result, what, need):
    """True, якщо матеріалів за дату немає; тоді у файлі лише про це.

    what, need: чого немає і що викласти.
    """
    if result["chosen"] or result["local"]:
        return False
    letter.fix += [capital(text) + "." for text in result.get("astray", ())]
    unread = result["error"] or result["problems"]
    letter.empty = (f"НЕ ПЕРЕВІРЕНО: QC не зміг прочитати всю папку на сервері, {what} не знайдено." if unread
                    else f"МАТЕРІАЛІВ НЕМАЄ: {what} за {letter.day:%d.%m.%Y} на сервері не знайдено.")
    if not unread:
        letter.ask.append(f"Викладіть {need} за {letter.day:%d.%m.%Y} або напишіть, що за цей день матеріалів не буде.")
    return True


# ---------------------------------------------------------------- вигляд точок на карті

# кольори шарів; розміри, форма й обводка такі, як у добових пунктів на затверджених картах
BAD, WARN, ASK, OTHER, OFF = (255, 0, 0), (255, 125, 0), (0, 255, 255), maps.MAGENTA, maps.AGAIN
DROPPED = maps.STYLES["lost", "R"].fill   # випавші скрізь жовті
REST = maps.WHITE                         # зауваження без власного кольору, що це саме, видно в тексті


# ---------------------------------------------------------------- топозагін

def against_all(letter, block):
    """Перший розділ файлу: денні SPs/RPs проти ALL, з аркушем розбіжностей."""
    letter.against = [capital(t) + "." for t in block["info"]] or ["Не звірено, причина нижче."]
    rows = block.get("against") or [()]
    if rows[1:]:
        place = letter.sheet("Денні файли проти ALL", rows)
        for title, items in groups(block).items():
            letter.fix.append(f"{capital(title)}: {len(items)}. {few(n for n, _ in items)}. {place}")
        letter.mark("Денний файл і ALL різні", "Daily file differs from ALL", REST,
                    {r[1] * 10000 + r[2]: r[4:6] if r[4] is not None else r[8:10] for r in rows[1:]})
    elif block["done"]:
        letter.against.append("Розбіжностей немає" + (" у тому, що звірено." if block["skipped"] else "."))
    gaps_of(letter, block)


def topo_letter(day, r, project, limits):
    letter = Letter(CREWS["topo"], day)
    crew = r["Топозагін"]
    if nothing(letter, crew, "файлів топозагону", "файли"):
        return letter
    letter.ready = [(sheet, f"Карти прогресу розбивки {name}", crew.get("maps", {}).get(file)) for sheet, name, file in
                    (("Карта розбивки ПП", "ПП", "Topo_Progress_RP"), ("Карта розбивки ПЗ", "ПЗ", "Topo_Progress_SP"))]
    letter.shots(project)
    if topo.DAY_BLOCK in r:
        against_all(letter, r[topo.DAY_BLOCK])
    whole = project["whole"] or {}
    where = {**places(whole.get("R")), **places(whole.get("S"))}
    no_bias = any("Bias" in t and ("немає Bias" in t or "не прочитано" in t) for t in crew["skipped"])

    if rows := crew["remove"][1:]:
        place = letter.sheet("Видалити з постплота", crew["remove"])
        letter.fix.append(f"Видаліть з бази постплота випавші ПП: {len(rows)}. {few(r[2] for r in rows)}. "
                          f"{'Він випав' if len(rows) == 1 else 'Вони випали'} з проєкту, але досі є "
                          f"у ваших файлах. {place}")
        letter.mark("Видалити з постплота", "Remove from postplot", BAD, {r[2]: r[3:5] for r in rows})

    box, radius = limits["source_box"], limits["receiver_radius"]
    for name, rule in (
            ("ПЗ", f"±{box[0]} м уздовж лінії ПЗ і ±{box[1]} м упоперек"),
            ("ПП", f"{radius} м від проєктної точки")):
        head, *rows = crew["beyond"].get(name) or [()]
        if not rows:
            continue
        at = {title: i for i, title in enumerate(head)}
        spot = {r[0] * 10000 + r[1]: (r[at["X топо"]], r[at["Y топо"]]) for r in rows}
        if name == "ПЗ":
            letter.codes.update({r[0] * 10000 + r[1]: r[at["Код топо"]] for r in rows
                                 if r[0] * 10000 + r[1] not in letter.codes})
        why = {r[0] * 10000 + r[1]: r[at["Причина з Bias"]] for r in rows}
        place = letter.sheet(f"{name} поза допуском", [head, *rows])
        silent = [n for n, reason in why.items() if reason == "немає запису"]
        known = [n for n in why if n not in silent]
        fresh = sum(1 for r in rows if r[at["Розбито цього дня"]])
        today = f" З усіх {name} поза допуском цього дня розбито або зміщено: {fresh}." if fresh else ""
        if silent:
            letter.fix.append(f"{name} поза допуском, причини в Bias немає: {len(silent)}. {few(silent)}. "
                              f"Допуск: {rule}. Внесіть причину в Bias або розбийте точки ще раз "
                              f"у межах допуску.{today} {place}")
            letter.mark("Поза допуском, причини в Bias немає", "Off limits, no reason", WARN,
                        {n: spot[n] for n in silent})
        if known and no_bias:
            letter.ask.append(f"{name} поза допуском: {len(known)}. {few(known)}. Допуск: {rule}. "
                              f"Bias за цей день немає, тому причин не видно.{today} {place}")
        elif known:
            letter.ask.append(f"{name} поза допуском, причина в Bias є: {len(known)}. {few(known)}. "
                              f"Допуск: {rule}. Чи можна розбити їх у межах допуску?"
                              f"{'' if silent else today} {place}")
        letter.mark("Поза допуском" + ("" if no_bias else ", причина в Bias є"),
                    "Off limits" + ("" if no_bias else ", reason given"), OTHER, {n: spot[n] for n in known})

    for text in crew["remarks"]:
        if m := re.fullmatch(r"(П[ПЗ]) за день: у файлі (\d+), у Daily_report (\d+) нових \+ (\d+) повторних", text):
            letter.fix.append(f"Різна кількість {m[1]} за день: у вашому файлі {m[2]}, а в Daily_report "
                              f"{m[3]} нових і {m[4]} повторних. Виправте Daily_report або поясніть різницю.")
        elif m := re.fullmatch(r"(П[ПЗ]) за проєкт: у файлі ALL (\d+), у Daily_report (\d+)", text):
            letter.fix.append(f"Різна кількість {m[1]} за проєкт: у файлі ALL {m[2]}, а в Daily_report "
                              f"{m[3]}. Виправте Daily_report або поясніть різницю.")
    the_rest(letter, crew, (r"П[ПЗ] за (день|проєкт): у файлі", r"П[ПЗ] за межами допуску"),
             where)

    kind = r["ДЛЯ УТОЧНЕННЯ: тип джерела"]
    if items := [(n, d) for n, d in sum(groups(kind).values(), []) if "є запис про заміну" not in d]:
        place = letter.sheet("Тип джерела", rows_of(items))
        bias = "" if no_bias else " Запису про заміну в Bias немає."
        letter.ask.append(f"Тип джерела у ваших файлах інший, ніж у проєкті: {len(items)} ПЗ. "
                          f"{few(n for n, _ in items)}.{bias} Підтвердьте, який тип правильний, і внесіть "
                          f"заміну в Bias. {place}")
        letter.mark("Уточнити тип джерела", "Confirm source type", ASK, {n: where.get(n) for n, _ in items})

    disputed = r["ДЛЯ УТОЧНЕННЯ: ПП випавші в Bias, але живі у списку QC"]
    if items := sum(groups(disputed).values(), []):
        rows, sheets, staked = [("Лінія", "Пікет", "Аркуш Bias", "Причина", "Дата в Bias", "Є в постплоті")], {}, 0
        for n, detail in items:
            sheet, reason, date, there = re.fullmatch(
                r"аркуш «(.*?)»; причина: (.*?)(?:; дата ([\d.]+))?; (є в постплоті|у постплоті немає)", detail).groups()
            sheets[sheet] = sheets.get(sheet, 0) + 1
            staked += there.startswith("є")
            rows.append((*mesa.split(n), sheet, reason, date or "", "так" if there.startswith("є") else "ні"))
        place = letter.sheet("Випавші лише в Bias", rows)
        letter.ask.append(f"У Bias ці ПП записано як випавші, а у списку QC вони проєктні: {len(items)} ("
                          + ", ".join(f"аркуш «{s}» {c}" for s, c in sheets.items())
                          + f"). З них уже є в постплоті: {staked}. Напишіть, які з них випали остаточно, "
                            f"а які ще будуть розбиті. {place}")
        letter.mark("Випавші лише в Bias", "Dropped in Bias only", DROPPED, {n: where.get(n) for n, _ in items})
    letter.note += [f"Перевірено {m[1]}: за день {m[2]}, усього {m[3]}." for text in crew["info"]
                    if (m := re.fullmatch(r"перевірено (П[ПЗ]): за день (\d+), усього (\d+)", text))]
    gaps_of(letter, crew)
    letter.gaps += [f"{t}." for t in disputed["skipped"] if t.startswith("у Bias немає аркуша")]
    letter.gaps = list(dict.fromkeys(letter.gaps))    # спільні причини записано в обох блоках
    return letter


# ---------------------------------------------------------------- проєкт MESA

def dead_layer(letter, project, dropped, where):
    """Чи містить ексклюзивка Dead_R рівно випавші ПП."""
    name = receivers.LAYER
    try:
        old = receivers.read_exclusions(project["project"])[3]
    except (OSError, mesa.MesaError) as exc:
        letter.gaps.append(f"Ексклюзивка {name}: {exc}.")
        return
    now = {int(m[1]) * 10000 + int(m[2]) for o in old
           if (m := re.match(r"(\d+)(?:\.0)?[/\s]+(\d+)", o[3]))}
    active = {p.number for p in project["whole"]["R"] if p.active}
    lack, extra = sorted(set(dropped) - now), sorted((now - set(dropped)) & active)
    if not lack and not extra:
        letter.note.append(f"Ексклюзивка {name} відповідає списку випавших ПП.")
        return
    parts = [f"{text}: {len(found)} ({few(found)})" for text, found in
             (("бракує випавших ПП", lack), ("зайві живі ПП", extra)) if found]
    place = letter.sheet(f"Ексклюзивка {name}", [("Лінія", "Пікет", "Що зробити"),
        *((*mesa.split(n), f"додати в {name}, ПП випав") for n in lack),
        *((*mesa.split(n), f"прибрати з {name}, ПП живий") for n in extra)])
    letter.fix.append(f"Оновіть ексклюзивку {name}: {'; '.join(parts)}. {place}")
    letter.mark(f"Додати в {name}", f"Add to {name}", BAD, {n: where.get(n) for n in lack})
    letter.mark(f"Прибрати з {name}", f"Remove from {name}", WARN, {n: where.get(n) for n in extra})


def mesa_letter(day, r, project, limits):
    letter = Letter(CREWS["mesa"], day)
    if nothing(letter, project, "архіву проєкту MESA", "архів проєкту"):
        return letter
    gaps_of(letter, project)
    if not project["whole"]:
        letter.empty = "НЕ ПЕРЕВІРЕНО: проєкт MESA не вдалося прочитати, подробиці нижче."
        the_rest(letter, project, (), {})
        return letter
    letter.shots(project)
    where = {**places(project["whole"]["R"]), **places(project["whole"]["S"])}
    dropped = project["control"].get("випавші", ({},))[0]
    listed, crew = groups(project), r.get("Топозагін")
    if dropped:
        dead_layer(letter, project, dropped, where)

    extra = [n for n, _ in listed.get("ПП активні в проєкті, але їх немає у списку живих", ())]
    if ours := [n for n in extra if n in dropped]:
        if day >= DROPPED_ASKED:
            letter.note.append(f"Випавші ПП активні в проєкті: {len(ours)}. Їх увімкнено на прохання QC, "
                               "виправляти це не потрібно.")
        else:
            place = letter.sheet("Вимкнути випавші ПП", rows_of([(n, "випав") for n in ours]))
            letter.fix.append(f"Вимкніть випавші ПП, вони активні в проєкті: {len(ours)}. {few(ours)}. {place}")
            letter.mark("Вимкнути випавші", "Dropped, switch off", DROPPED, {n: where.get(n) for n in ours})
    if alien := [n for n in extra if n not in dropped]:
        place = letter.sheet("Зайві активні ПП", rows_of([(n, "немає у списках QC") for n in alien]))
        letter.fix.append(f"Активні ПП, яких немає у списках QC: {len(alien)}. {few(alien)}. {place}")
        letter.mark("Немає у списках QC", "Not in QC lists", OTHER, {n: where.get(n) for n in alien})
    if off := [n for n, _ in listed.get("ПП є у списку живих, але в проєкті не активні", ())]:
        place = letter.sheet("Не активні ПП", rows_of([(n, "проєктний, але не активний") for n in off]))
        letter.ask.append(f"Проєктні ПП у вашому проєкті не активні: {len(off)}. {few(off)}. У списку QC вони "
                          f"живі. Чому їх вимкнено? {place}")
        letter.mark("Проєктні, але не активні", "Planned, not active", OFF, {n: where.get(n) for n in off})

    # точки поза допуском: якщо в топозагону так само, питання до нього, а не до проєкту
    radius, far = limits["receiver_radius"], listed.get(f"ПП далі ніж {limits['receiver_radius']} м від ідеальних", ())
    theirs = {row[0] * 10000 + row[1] for row in (crew["beyond"].get("ПП") or [()])[1:]} if crew else set()
    if same := [n for n, _ in far if n in theirs]:
        letter.note.append(f"ПП далі {radius} м від проєктної точки: {len(same)}. Вони поза допуском і у файлах "
                           "топозагону, тому питання передано йому.")
    if mine := [(n, d) for n, d in far if n not in theirs]:
        place = letter.sheet("ПП поза допуском", rows_of(mine))
        letter.fix.append(f"ПП у проєкті далі {radius} м від проєктної точки: {len(mine)}. "
                          f"{few(n for n, _ in mine)}. У файлах топозагону такого відхилення немає. {place}")
        letter.mark("Поза допуском", "Off limits", OTHER, {n: where.get(n) for n, _ in mine})
    stale = "розбиті, за координатами топозагону в межах допуску"
    title = "ПЗ за межами допуску в проєкті MESA, не погоджені"
    if items := [(n, d.partition(";")[0]) for n, d in groups(crew).get(title, ()) if stale in d] if crew else ():
        place = letter.sheet("ПЗ поза допуском", rows_of(items))
        letter.fix.append(f"Оновіть координати ПЗ: {len(items)}. {few(n for n, _ in items)}. У проєкті "
                          f"{'він' if len(items) == 1 else 'вони'} поза допуском, а за координатами "
                          f"топозагону в межах допуску. {place}")
        letter.mark("Оновити координати", "Update coordinates", BAD, {n: where.get(n) for n, _ in items})
    the_rest(letter, project, (r"ПП далі ніж", r"ПП активні в проєкті", r"ПП є у списку живих"), where)

    if crew:
        for name in ("ПЗ", "ПП"):
            title = f"{name}, де координати топозагону відрізняються від проєкту MESA понад {topo.NOTICE} м"
            if items := groups(crew).get(title):
                place = letter.sheet(f"{name}, інші координати", rows_of(items))
                letter.ask.append(f"Координати {name} у проєкті відрізняються від файлів топозагону за "
                                  f"{day:%d.%m} понад {topo.NOTICE} м: {len(items)}, найбільше на {items[0][1]}. "
                                  f"Чи завантажено в проєкт останні координати топозагону? {place}")
                letter.mark("Координати відрізняються", "Coordinates differ", ASK,
                            {n: where.get(n) for n, _ in items})
        if items := [(n, d) for n, d in sum(groups(r["ДЛЯ УТОЧНЕННЯ: тип джерела"]).values(), [])
                     if "є запис про заміну" in d]:
            place = letter.sheet("Тип джерела", rows_of(items))
            letter.ask.append(f"Тип джерела в проєкті інший, ніж у топозагону, заміну записано в Bias: "
                              f"{len(items)} ПЗ. {few(n for n, _ in items)}. Чи треба змінити код у проєкті? {place}")
            letter.mark("Уточнити тип джерела", "Confirm source type", OTHER, {n: where.get(n) for n, _ in items})
    if not crew or not crew["done"]:
        letter.gaps.append("Координати й тип джерела проти файлів топозагону: їх за цей день немає або "
                           "вони не прочитані.")
    for text in project["info"]:
        if m := re.match(r"проти проєкту за (\d{4})-(\d\d)-(\d\d) (П[ПЗ]) (прибрано|додано): (\d+)", text):
            letter.note.append(f"Проти проєкту за {m[3]}.{m[2]} {m[5]} активних {m[4]}: {m[6]}.")
        elif m := re.match(r"погоджених ПЗ за межами допуску: (\d+)", text):
            letter.note.append(f"Погоджених ПЗ поза допуском: {m[1]}, зауваженням не вважаються.")
        elif m := re.fullmatch(r"звірено з ідеальними: ПЗ (\d+), ПП (\d+)", text):
            letter.note.append(f"Перевірено активних ПЗ: {m[1]}, ПП: {m[2]}.")
    return letter


# ---------------------------------------------------------------- Quantum

# клас стану ноди: (виправити чи уточнити, що зробити)
STATES = {"dead": ("fix", "Замініть ноди або геофони."),
          "record": ("fix", "Ноди не пишуть, перевірте або замініть їх."),
          "battery": ("fix", "Замініть ноди, заряду може не вистачити."),
          "tests": ("fix", "Перевірте встановлення, повторіть тести або замініть ноди."),
          "gps": ("fix", "Перевірте ноди і зчитайте статус ще раз."),
          "weak": ("ask", "Коли заплановано заміну?"),
          "noise": ("ask", "Перевірте встановлення нод і напишіть, де шум від техніки чи доріг.")}


def nodes_letter(day, r, project, limits):
    letter = Letter(CREWS["nodes"], day)
    crew = r["Quantum: стан вузлів"]
    if nothing(letter, crew, "файлу NodeStatus", "NodeStatus"):
        return letter
    letter.ready = [("Карта стану нод", "Карти стану нод", crew.get("maps", {}).get("Node_Status"))]
    letter.numbered = True
    control = project["control"]
    where = {n: p[:2] for kind in ("випавші", "живі") for n, p in control.get(kind, ({},))[0].items()}
    listed, books = groups(crew), dict(crew.get("errors") or {})
    known = []

    def add(title, text, sheet, shown, to, name=""):
        """Зауваження title: таблиця з books або зі звіту; shown: чи підписати точки на карті."""
        if not (items := listed.get(title)):
            return
        known.append(re.escape(title))
        place = letter.sheet(sheet, books.get(title.removeprefix("Нода з помилкою, ")[:31]) or rows_of(items))
        to.append(f"{text}: {len(items)}. {few(n for n, _ in items) + '. ' if len(items) <= NAMED else ''}"
                  f"{name} {place}".replace("  ", " "))
        if shown:
            letter.mark(text, "", None, {n: where.get(n) for n, _ in items})

    away = next((t for t in listed if re.match(r"Нода далі \d+ м від точки топо", t)), "")
    add("Нода на випавшому ПП", "Ноди на випавших ПП", "На випавших ПП", True, letter.fix,
        "Заберіть ноди або виправте номер ПП у файлі.")
    add(away, re.sub("^Нода", "Ноди", away) + "графів" if away else "", "Далеко від точки топо", True,
        letter.fix, "Перевірте, де насправді стоїть нода, і переставте її або виправте номер ПП.")
    for kind, (to, action) in STATES.items():
        name = maps.FAILS[kind][0]
        add(f"Нода з помилкою, {name}", name, name.replace("–", "-"), True, getattr(letter, to), action)
    head = "Не встановлено в активній"
    if rows := books.get(head):
        place = letter.sheet("Ноди не встановлено", rows)
        numbers = [row[0] * 10000 + row[1] for row in rows[1:]]
        late = sum(row[2] == "ні" for row in rows[1:])
        letter.ask.append(f"ПП в активній розстановці без нод: {len(numbers)}"
                          + (f", з них топографи ще не розбили {late}" if late else "")
                          + f". Коли там поставлять ноди або чому їх немає? {place}")
        letter.mark("Ноди не встановлено", "", None, {n: where.get(n) for n in numbers})
    # у звіті це «до відома», а відповісти може лише Quantum
    unsure = next((t for t in listed if t.startswith("ноди далі") and "GPS ще не визначився" in t), "")
    add(unsure, "Ноди далеко від точки топографів, але GPS ще не визначився", "Далеко, GPS не визначився", False,
        letter.ask, "Зчитайте їх ще раз: можливо, вони стоять не там.")
    add("неможлива дата Deployment time", "Неможлива дата Deployment time", "Неможлива дата", False, letter.ask,
        "Схоже на збій годинника ноди. Чи можна виправити дати у файлі?")
    the_rest(letter, crew, known, where)
    if m := next(filter(None, (re.fullmatch(r"перевірено (.+): нод (\d+)", t) for t in crew["info"])), None):
        letter.note.append(f"Перевірено файл {m[1]}, нод у ньому: {m[2]}.")
    letter.note.append("Якщо в ноди кілька несправностей, її записано один раз, за найважливішою.")
    gaps_of(letter, crew)
    return letter


# ---------------------------------------------------------------- сейсмостанція

def station_letter(day, r, project, limits):
    letter = Letter(CREWS["station"], day)
    crew = r["Сейсмостанція"]
    if nothing(letter, crew, "файлів сейсмостанції", "файли"):
        return letter
    letter.shots(project)
    where = places((project["whole"] or {}).get("S"))
    for text in crew["remarks"]:
        if text.startswith("відпрацьовані ПЗ, не активні в проєкті MESA"):
            numbers = [number_of(m[0]) for m in LABEL.finditer(text)]
            letter.ask.append(f"{capital(text.rstrip('.'))}. Перевірте, чи правильно записано номери ПЗ.")
            letter.mark("Відпрацьовані, не активні в проєкті", "Recorded, not active", OTHER, {n: where.get(n) for n in numbers})
    the_rest(letter, crew, (r"відпрацьовані ПЗ, не активні",), where)
    empty = any(t.startswith("рапорту Observer за цей день немає") for t in crew["info"])
    if empty:
        letter.ask.append(f"Рапорту Observer за {day:%d.%m.%Y} немає або в ньому немає робочих записів. "
                          "Підтвердьте, що цього дня не відпрацьовували, або викладіть рапорт.")
    letter.note += [capital(t.rstrip(".")) + "." for t in crew["info"]
                    if re.match(r"запис |ПЗ .* відпрацьовано повторно", t)]
    letter.note.append(f"Файлів отримано: {len(crew['chosen'] or crew['local'])}.")
    gaps_of(letter, crew)
    letter.gaps.append("Зміст решти файлів (журнал Recorder timing, тести приладів, метеодані): "
                       "отримано, але програма перевіряє лише рапорт Observer.")
    return letter


# ---------------------------------------------------------------- буріння

def shift_rows(shifts, drilled):
    """Список ПЗ з двома парами координат; drilled: чиї координати в перших графах."""
    return [("Лінія", "Пікет", "Пробурено", f"X {drilled}", f"Y {drilled}", "Дата цих координат",
             "X топо тепер", "Y топо тепер", "Дата нових координат", "Відстань, м"),
            *((*mesa.split(s.number), f"{s.day:%d.%m.%Y}", *s.before, f"{s.old:%d.%m.%Y}" if s.old else "невідома",
               *s.now, f"{s.new:%d.%m.%Y}", round(s.away, 1)) for s in shifts)]


def drilling_letter(day, r, project, limits):
    letter = Letter(CREWS["drilling"], day)
    crew = r["Буріння"]
    if nothing(letter, crew, "файлу буріння", "файл"):
        return letter
    letter.ready = [("Карта буріння", "Карти буріння", crew.get("maps", {}).get("Drilling_Progress"))]
    letter.shots(project)
    where = places((project["whole"] or {}).get("S"))
    stale, moved, absent, limit = crew.get("places") or ((), (), (), 0)
    for shift in (*stale, *moved):                       # без проєкту за день: свердловини є, отже ПЗ вибуховий
        letter.codes.setdefault(shift.number, "E1")

    def far(shifts):
        return ", ".join(f"{mesa.label(s.number)} на {s.away:.0f} м" for s in shifts[:SHOWN]) + (
            f" та ще {len(shifts) - SHOWN}" if len(shifts) > SHOWN else "")
    if stale:
        place = letter.sheet("Інші координати", shift_rows(stale, "у файлі буріння"))
        letter.fix.append(f"Координати у вашому файлі відрізняються від топозагону понад {limit} м: {len(stale)} ПЗ. "
                          f"{far(stale)}. Оновіть їх на аркуші Coordinates і напишіть, за якими "
                          f"координатами насправді пробурено ці ПЗ. {place}")
        letter.mark("Інші координати у файлі", "Different coordinates", BAD, {s.number: s.now for s in stale})
    if moved:
        place = letter.sheet("Перекоординовані", shift_rows(moved, "топо в день буріння"))
        letter.ask.append(f"Топозагін змінив координати вже пробурених ПЗ понад {limit} м: {len(moved)}. "
                          f"{far(moved)}. Де насправді свердловини: на старому місці чи на новому? {place}")
        letter.mark("Перекоординовано після буріння", "Re-surveyed after drilling", ASK,
                    {s.number: s.now for s in moved})
    listed, title = groups(crew), "пробурені ПЗ, які в проєкті MESA не вибухові"
    if items := listed.get(title):
        numbers = [n for n, _ in items]
        letter.ask.append(f"Пробурено ПЗ, які в проєкті MESA не вибухові: {len(items)}. {few(numbers)}. "
                          "Перевірте, чи правильно записано номери.")
        letter.mark("Не вибухові в проєкті", "Not explosive in project", OTHER, {n: where.get(n) for n in numbers})
    if absent:
        letter.ask.append(f"Пробурено ПЗ, яких немає у файлах топозагону: {len(absent)}. {few(absent)}. "
                          "Перевірте, чи правильно записано номери.")
    lacks = [text for _, text in crew["critical"] if text.startswith("немає файлу буріння за")]
    if lacks:
        letter.ask.append(f"{capital(lacks[0].partition(':')[0])}. Викладіть файл за {day:%d.%m.%Y}.")
    if drilled := crew.get("drilled"):
        holes = {n: (date, hole) for date in sorted(drilled.days) if date <= day
                 for n, hole in (drilled.days[date] or {}).items()}
        today = sum(date == day for date, _ in holes.values())
        if not today and not lacks:
            letter.ask.append(f"У файлі немає буріння за {day:%d.%m.%Y}. Підтвердьте, що цього дня не бурили.")
        letter.ask += [f"{capital(note)}. Поясніть, що вона означає." for note in drilled.notes]
        station = r.get("Сейсмостанція") or {}
        shot = station.get("shots") or {}
        rest = [(n, date, hole) for n, (date, hole) in holes.items() if not hole.full and n not in shot]
        if rest:
            sizes = {}
            for _, _, hole in rest:
                sizes[hole.size[0]] = sizes.get(hole.size[0], 0) + 1
            place = letter.sheet("Недобурені", [("Лінія", "Пікет", "Пробурено", "Тип", "Фактично"),
                                 *((*mesa.split(n), f"{date:%d.%m.%Y}", hole.group, hole.size[0])
                                   for n, date, hole in rest)])
            letter.note.append(f"Недобурені ПЗ, ще не відпрацьовані: {len(rest)} ("
                               + ", ".join(f"{size}: {count}" for size, count in sizes.items())
                               + "). Їх добурюватимуть під час відпрацювання, це не зауваження. " + place)
        letter.note.append(f"Перевірено файл {drilled.name} за {drilled.dated:%d.%m.%Y}: пробурено за день "
                           f"{today if drilled.dated >= day else 'невідомо'}, за проєкт {len(holes)}.")
    the_rest(letter, crew, ("немає файлу буріння за", title, "у файлі буріння інші координати",
                            "перекоординовані топозагоном після", "пробурені ПЗ, яких немає"), where)
    gaps_of(letter, crew)
    return letter


# ---------------------------------------------------------------- карти

def frame_of(zones, live, dropped):
    """Ті самі межі, що в карт нод і відпрацювання (maps.equipment_map)."""
    return maps.view([p[:2] for p in (*live.values(), *dropped.values())]
                     + [p for rings in zones.get("01_Contour", ()) for p in rings[0]])


def add_labels(path, layers, frame):
    """Підписує номери точок на готовій карті; решта малюнка лишається як була."""
    from PIL import Image, ImageDraw
    west, north, step = frame
    with Image.open(path) as image:
        image = image.convert("RGB")
    pen, face = ImageDraw.Draw(image), maps.font(24, bold=True)
    spots = {n: ((x - west) / step, (north - y) / step) for _, _, _, layer in layers if len(layer) <= NAMED
             for n, (x, y) in layer.items()}
    # на значках, під назвою, стрілкою і лінійкою масштабу підписів не ставимо
    taken = [(x - 10, y - 10, x + 10, y + 10) for x, y in spots.values()]
    taken += [(0, 0, 1700, 130), (maps.SIZE[0] - 125, 0, maps.SIZE[0], 175),
              (maps.SIZE[0] - 730, maps.SIZE[1] - 100, *maps.SIZE)]
    for number, (x, y) in spots.items():
        text = mesa.label(number)
        wide = face.getlength(text)
        for dx, dy in ((15, 0), (-15 - wide, 0), (-wide / 2, -27), (-wide / 2, 27), (15, 24), (15, -24),
                       (-15 - wide, 24), (-15 - wide, -24)):
            box = x + dx, y + dy - 13, x + dx + wide, y + dy + 13
            if (box[0] > 0 and box[2] < maps.SIZE[0] and box[1] > 0 and box[3] < maps.SIZE[1]
                    and not any(box[0] < b[2] and b[0] < box[2] and box[1] < b[3] and b[1] < box[3] for b in taken)):
                taken.append(box)
                pen.text((x + dx, y + dy), text, font=face, fill=maps.BLACK, anchor="lm",
                         stroke_width=3, stroke_fill=maps.WHITE)
                break                        # де місця немає, номер є на аркуші зі списком
    image.save(path, "JPEG", quality=maps.QUALITY, subsampling=0, dpi=(300, 300))


def draw(letter, kind, folder, live, dropped, target):
    """Карта точок із зауваженнями, ПП або ПЗ, в оформленні карт щоденного звіту.

    Малює та сама maps.draw_map: підкладка, межі, зони, значки проєктних пунктів, підписи ліній
    і легенда спільні. Свої тут лише шари із зауваженнями і номери точок.
    """
    base = maps.KINDS[kind]
    names = {"RPs": ("ПП", "Receiver Points"), "SPs": ("ПЗ", "Source Points")}[kind]
    groups_here = tuple(base.groups)

    def split(numbers):
        parts = {g: {} for g in groups_here}
        for n, point in numbers.items():
            parts[letter.group(n)][n] = point
        return parts

    planned = {n: p[:2] for n, p in live.items()} if kind == "RPs" else letter.planned
    rows = [(f"Проєктні {names[0]}", "Planned", "plan", None, split(planned))]
    for i, (name, english, color, layer) in enumerate(letter.layers):
        if inside := {n: p for n, p in layer.items() if (letter.group(n) == "R") == (kind == "RPs")}:
            rows.append((name, english, f"remark{i}", color, split(inside)))
    layers, table, styles = {}, [], dict(maps.STYLES)
    for name, english, state, color, parts in rows:
        counts = [len(part) for part in parts.values()]
        cells = [maps.grouped(n) for n in ((sum(counts), *counts) if len(counts) > 1 else counts)]
        table.append((name, english, state, cells if sum(counts) else ["–"] * len(cells)))
        for group, part in parts.items():
            layers[state, group] = part
            if color:
                like = "lost" if color == DROPPED and group == "R" else "day"
                styles[state, group] = maps.STYLES[like, group]._replace(fill=color)
    zones, _ = maps.read_zones(folder / "00_Zones")
    frame = frame_of(zones, live, dropped)
    saved = maps.KINDS, maps.STYLES, maps.STATES
    maps.KINDS = {**maps.KINDS, "REMARKS": base._replace(
        title=f"{letter.crew}: {names[0]} із зауваженнями / {names[1]} with QC Remarks")}
    maps.STYLES, maps.STATES = styles, tuple(row[2] for row in (rows[0], *reversed(rows[1:])))     # важливіші зверху
    try:
        maps.draw_map(maps.background(maps.basemap(folder), *frame), frame, "REMARKS", letter.day,
                      maps.Points(layers, table, []), zones, target)
    finally:
        maps.KINDS, maps.STYLES, maps.STATES = saved
    add_labels(target, [(name, "", None, {n: p for part in parts.values() for n, p in part.items()})
                        for name, _, _, _, parts in rows[1:]], frame)


def pictures(letter, folder, live, dropped, temporary):
    """[(аркуш, вміст .jpg, розмір)] для файлу і зауваження для журналу програми."""
    from PIL import Image
    found, notes = [], []

    def add(sheet, path):
        with Image.open(path) as image:
            found.append((sheet, path.read_bytes(), image.size))

    for sheet, what, path in letter.ready:               # затверджені карти: файл без жодних змін
        if path and path.is_file():
            add(sheet, path)
        else:
            letter.note.append(f"{what} за {letter.day:%d.%m.%Y} немає.")
            notes.append(f"немає карти «{sheet}»")
    try:
        if letter.numbered:                              # та сама карта, до якої додано номери точок
            path = letter.ready[0][2]
            if path and path.is_file() and letter.layers:
                temporary.write_bytes(path.read_bytes())
                zones, _ = maps.read_zones(folder / "00_Zones")
                add_labels(temporary, letter.layers, frame_of(zones, live, dropped))
                add("Карта з номерами", temporary)
        else:
            for kind, sheet in (("RPs", "ПП із зауваженнями"), ("SPs", "ПЗ із зауваженнями")):
                if any((letter.group(n) == "R") == (kind == "RPs") for *_, layer in letter.layers for n in layer):
                    draw(letter, kind, folder, live, dropped, temporary)
                    add(sheet, temporary)
    except (OSError, ValueError, KeyError, maps.MapError) as exc:
        letter.note.append("Карту з номерами проблемних точок не побудовано, точки є у списках.")
        notes.append(f"карту зауважень не побудовано: {exc}")
    return found, notes


# ---------------------------------------------------------------- запис

WRITERS = {"mesa": mesa_letter, "topo": topo_letter, "nodes": nodes_letter, "station": station_letter,
           "drilling": drilling_letter}


def letters(results, day):
    """Зміст усіх файлів: [Letter]. Підрозділ, якого немає в sources.json, пропускаємо."""
    named = {r["source"]["name"]: r for r in results}
    # назви джерел у sources.json можна змінити, тому шукаємо за видом перевірки
    for name, check in (("Топозагін", "topo"), ("Quantum: стан вузлів", "nodes"), ("Сейсмостанція", "station"),
                        ("Буріння", "drilling")):
        if found := next((r for r in results if r["source"]["check"] == check and "files" in r), None):
            named[name] = found
        else:
            named.pop(name, None)
    project = next((r for r in results if r["source"]["sps"]), None)
    here = {"mesa": project, "topo": named.get("Топозагін"), "nodes": named.get("Quantum: стан вузлів"),
            "station": named.get("Сейсмостанція"), "drilling": named.get("Буріння")}
    blank = {"done": True, "skipped": [], "table": []}
    for name in ("ДЛЯ УТОЧНЕННЯ: тип джерела", "ДЛЯ УТОЧНЕННЯ: ПП випавші в Bias, але живі у списку QC"):
        named.setdefault(name, blank)
    project = project or {"whole": None, "control": {}, "source": {"limits": {}}}
    limits = project["source"].get("limits") or {}
    return [WRITERS[kind](day, named, project, limits) for kind, result in here.items() if result]


def file_name(letter):
    return f"QC_{letter.day.isoformat()}_{letter.crew.replace(' ', '_')}.xlsx"


def save(letter, live, dropped, maps_folder, target):
    """Записує файл target. Повертає зауваження для журналу програми."""
    found, notes, temporary = [], [], target.with_name(f"{target.name}.jpg")
    target.parent.mkdir(parents=True, exist_ok=True)
    try:
        if maps.has_pillow():
            found, notes = pictures(letter, maps_folder, live or {}, dropped or {}, temporary)
        elif letter.ready or letter.layers:
            notes = ["файл без карт: не встановлено бібліотеку Pillow"]
        letter.maps = [sheet for sheet, _, _ in found]
        xlsx.write(target, letter.book, (("Зауваження", letter.lines()), found))
    finally:
        temporary.unlink(missing_ok=True)    # лише власний проміжний файл
    return [f"{letter.crew}: {text}" for text in notes]
