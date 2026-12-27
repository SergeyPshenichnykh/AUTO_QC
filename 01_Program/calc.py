# -*- coding: utf-8 -*-
"""Рахує формули дейліка і записує в клітинки готові числа.

Excel перераховує файл лише в режимі редагування. У захищеному перегляді, на телефоні й у
попередньому перегляді видно числа, збережені у файлі, тому вони мають бути правильні одразу.
Підтримано лише функції, які є в дейліку; формулу з іншою функцією лишаємо без змін і повідомляємо.
"""
import calendar
import datetime as dt
import math
import re
from xml.etree import ElementTree
from xml.sax.saxutils import escape

import xlsx

TOKEN = re.compile(r"""\s*(?:
    (?P<number>\d+\.?\d*(?:[eE][+-]?\d+)?) | (?P<text>"(?:[^"]|"")*") |
    (?P<ref>(?:(?:'[^']+'|[^\W\d]\w*)!)?(?:\#REF!|\$?[A-Z]{1,3}\$?\d+(?::\$?[A-Z]{1,3}\$?\d+)?)(?![\w(])) |
    (?P<name>[A-Z][A-Z0-9.]*)(?=\() | (?P<bool>TRUE|FALSE)\b | (?P<sign><=|>=|<>|[-+*/^&=<>(),%:]))""", re.X)
CELL = re.compile(r'<c r="([A-Z]+)(\d+)"([^>]*?)(?:/>|>(.*?)</c>)', re.S)
FORMULA = re.compile(r"<f\b[^>]*?(?:/>|>.*?</f>)", re.S)


class Wrong(Exception):
    """Помилка в клітинці: #REF!, #DIV/0! тощо."""


class Unknown(Exception):
    """Формула, якої програма рахувати не вміє."""


def number(value):
    if value is None:
        return 0
    if isinstance(value, str):
        try:
            return float(value)
        except ValueError:
            raise Wrong("#VALUE!")
    return value


def serial(day):
    return (day - dt.date(1899, 12, 30)).days


def as_day(value):
    return dt.date(1899, 12, 30) + dt.timedelta(days=int(number(value)))


class Area(list):
    """[[значення]] діапазону, який пам'ятає своє місце: потрібне для ROW та INDEX(...):INDEX(...)."""

    def __init__(self, rows, place):
        super().__init__(rows)
        self.place = place                      # (вкладка, перший стовпець, перший рядок)


def flat(values):
    for value in values:
        if isinstance(value, list):
            yield from flat(value)
        else:
            yield value


def rank(value):                                # порядок Excel: числа, текст, логічні
    if isinstance(value, bool):
        return 2, value
    return (1, value.lower()) if isinstance(value, str) else (0, value or 0)


class Book:
    def __init__(self, sheets, shared):
        """sheets: {вкладка: текст аркуша}; shared: текст sharedStrings.xml."""
        words = ["".join(t.text or "" for t in item.iter(xlsx.MAIN + "t"))
                 for item in ElementTree.fromstring(shared.encode("utf-8")).iter(xlsx.MAIN + "si")]
        self.values, self.formulas, self.busy, self.unknown, self.areas = {}, {}, set(), [], {}
        for sheet, text in sheets.items():
            masters = {}
            for cell in ElementTree.fromstring(text.encode("utf-8")).iter(xlsx.MAIN + "c"):
                letters, row = re.fullmatch(r"([A-Z]+)(\d+)", cell.get("r")).groups()
                at = sheet, xlsx.column(letters), int(row)
                formula, value, kind = cell.find(xlsx.MAIN + "f"), cell.find(xlsx.MAIN + "v"), cell.get("t")
                if formula is not None:
                    if formula.get("t") == "shared":
                        if formula.text:
                            masters[formula.get("si")] = formula.text, at
                        source, first = masters[formula.get("si")]
                        self.formulas[at] = source, at[1] - first[1], at[2] - first[2]
                    else:
                        self.formulas[at] = formula.text or "", 0, 0
                elif kind == "inlineStr":
                    self.values[at] = "".join(t.text or "" for t in cell.iter(xlsx.MAIN + "t"))
                elif value is not None and value.text is not None:
                    self.values[at] = (words[int(value.text)] if kind == "s" else value.text == "1" if kind == "b"
                                       else Wrong(value.text) if kind == "e" else value.text if kind == "str"
                                       else float(value.text))

    def value(self, at):
        """Значення клітинки; помилка в ній стає винятком Wrong."""
        if at in self.formulas and at not in self.values:
            if at in self.busy:
                raise Unknown("формули посилаються одна на одну")
            self.busy.add(at)
            source, right, down = self.formulas[at]
            try:
                found = Formula(self, at[0], source, right, down).result()
                self.values[at] = 0 if found is None else found
            except Wrong as exc:
                self.values[at] = exc
            finally:
                self.busy.discard(at)
        found = self.values.get(at)
        if isinstance(found, Wrong):
            raise found
        return found

    def block(self, sheet, ref, right=0, down=0):
        """[[значення]] діапазону; помилки лишаються на місці як об'єкти Wrong."""
        corners = []
        for fixed_c, letters, fixed_r, row in re.findall(r"(\$?)([A-Z]+)(\$?)(\d+)", ref):
            corners.append((xlsx.column(letters) + (0 if fixed_c else right), int(row) + (0 if fixed_r else down)))
        return self.area(sheet, *corners[0], *corners[-1])

    def area(self, sheet, c1, r1, c2, r2):
        """Діапазон за номерами стовпців і рядків; той самий діапазон удруге не збираємо."""
        key = sheet, c1, r1, c2, r2

        def one(at):
            try:
                return self.value(at)
            except Wrong as exc:
                return exc
        if key not in self.areas:
            self.areas[key] = Area([[one((sheet, c, r)) for c in range(c1, c2 + 1)]
                                    for r in range(r1, r2 + 1)], key[:3])
        return self.areas[key]

    def write(self, sheet, text):
        """Текст аркуша з порахованими значеннями у клітинках з формулами."""
        def fresh(match):
            formula = FORMULA.search(match[4] or "")
            if not formula:
                return match[0]
            at = sheet, xlsx.column(match[1]), int(match[2])
            try:
                value = self.value(at)
            except Wrong as exc:
                value = exc
            except (Unknown, TypeError, ValueError, IndexError, OverflowError) as exc:
                self.unknown.append(f"{sheet}!{match[1]}{match[2]} ({exc})")
                return match[0]
            kind, shown = (('t="b"', int(value)) if isinstance(value, bool) else
                           ('t="e"', value) if isinstance(value, Wrong) else
                           ('t="str"', escape(value)) if isinstance(value, str) else
                           ("", int(value) if value == int(value) else repr(float(value))))
            look = re.sub(r'\s+t="[^"]*"', "", match[3]).rstrip() + (f" {kind}" if kind else "")
            return f'<c r="{match[1]}{match[2]}"{look}>{formula[0]}<v>{shown}</v></c>'
        return CELL.sub(fresh, text)

    def chart(self, text):
        """Діаграма зі збереженими числами, узятими з порахованих клітинок."""
        def fresh(match):
            refs = re.findall(r"(?:'([^']+)'|(\w+))!(\$?[A-Z]+\$?\d+(?::\$?[A-Z]+\$?\d+)?)", match[2])
            if not refs or "#REF!" in match[2]:
                return match[0]
            try:
                values = list(flat([self.block(a or b, ref) for a, b, ref in refs]))
            except Unknown:
                return match[0]
            code = re.search(r"<c:formatCode>.*?</c:formatCode>", match[3], re.S)
            points = "".join(f'<c:pt idx="{i}"><c:v>{v:.15g}</c:v></c:pt>' for i, v in enumerate(values)
                             if isinstance(v, (int, float)))
            return (f'{match[1]}<c:numCache>{code[0] if code else ""}<c:ptCount val="{len(values)}"/>'
                    f"{points}</c:numCache></c:numRef>")
        return re.sub(r"(<c:numRef>\s*<c:f>([^<]*)</c:f>\s*)<c:numCache>(.*?)</c:numCache>\s*</c:numRef>",
                      fresh, text, flags=re.S)


class Formula:
    """Розбирає і рахує одну формулу. right, down: зсув спільної формули від її першої клітинки."""

    def __init__(self, book, sheet, source, right, down):
        self.book, self.sheet, self.right, self.down = book, sheet, right, down
        self.tokens, self.at, place = [], 0, 0
        source = source.strip()
        while place < len(source):
            found = TOKEN.match(source, place)
            if not found:
                raise Unknown(source)
            self.tokens.append((found.lastgroup, found[found.lastgroup]))
            place = found.end()

    def peek(self):
        return self.tokens[self.at] if self.at < len(self.tokens) else (None, None)

    def take(self, *signs):
        kind, text = self.peek()
        if kind == "sign" and text in signs:
            self.at += 1
            return text
        return None

    def result(self):
        value = self.scalar(self.compare()())
        if self.at < len(self.tokens):
            raise Unknown("залишок формули")
        return value

    # кожен розбір повертає функцію: так IF та IFERROR рахують лише потрібне
    def compare(self):
        left = self.join()
        while sign := self.take("=", "<>", "<", ">", "<=", ">="):
            left = self.pair(sign, left, self.join())
        return left

    def join(self):
        left = self.add()
        while sign := self.take("&"):
            left = self.pair(sign, left, self.add())
        return left

    def add(self):
        left = self.multiply()
        while sign := self.take("+", "-"):
            left = self.pair(sign, left, self.multiply())
        return left

    def multiply(self):
        left = self.power()
        while sign := self.take("*", "/"):
            left = self.pair(sign, left, self.power())
        return left

    def power(self):
        left = self.single()
        while sign := self.take("^"):
            left = self.pair(sign, left, self.single())
        return left

    def single(self):
        if sign := self.take("-", "+"):
            inner = self.single()
            return self.pair("-", lambda: 0, inner) if sign == "-" else inner
        kind, text = self.peek()
        self.at += 1
        if kind == "number":
            made = lambda: float(text)
        elif kind == "text":
            made = lambda: text[1:-1].replace('""', '"')
        elif kind == "bool":
            made = lambda: text == "TRUE"
        elif kind == "ref":
            made = lambda: self.refer(text)
        elif kind == "name":
            made = self.call(text)
        elif (kind, text) == ("sign", "("):
            made = self.compare()
            if not self.take(")"):
                raise Unknown("дужки")
        else:
            raise Unknown(str(text))
        if self.take(":"):
            made = self.between(made, self.single())
        while self.take("%"):
            made = (lambda inner: lambda: number(self.scalar(inner())) / 100)(made)
        return made

    def between(self, first, last):
        """Діапазон між двома знайденими клітинками: INDEX(...):INDEX(...)."""
        def work():
            ends = first(), last()
            if not all(isinstance(end, Area) for end in ends):
                raise Unknown("межі діапазону")
            (sheet, c1, r1), (other, c2, r2) = (end.place for end in ends)
            if sheet != other:
                raise Unknown("діапазон на двох вкладках")
            return self.book.area(sheet, min(c1, c2), min(r1, r2), max(c1, c2), max(r1, r2))
        return work

    def call(self, name):
        self.take("(")
        given = []
        if not self.take(")"):
            given.append(self.compare())
            while self.take(","):
                given.append(self.compare())
            if not self.take(")"):
                raise Unknown("дужки")
        work = getattr(self, "do_" + name.lower().replace(".", "_"), None)
        if not work:
            raise Unknown(name)
        return lambda: work(*given)

    def refer(self, text):
        if "#REF!" in text:
            raise Wrong("#REF!")
        sheet, _, ref = text.rpartition("!")
        return self.book.block(sheet.strip("'") or self.sheet, ref, self.right, self.down)

    @staticmethod
    def scalar(value):
        if isinstance(value, list):
            if len(value) != 1 or len(value[0]) != 1:
                raise Unknown("діапазон замість числа")
            value = value[0][0]
        if isinstance(value, Wrong):
            raise value
        return value

    def pair(self, sign, left, right):
        def one(a, b):
            if isinstance(a, Wrong) or isinstance(b, Wrong):
                raise a if isinstance(a, Wrong) else b
            if sign in ("=", "<>", "<", ">", "<=", ">="):
                a, b = (("" if x is None and isinstance(y, str) else x) for x, y in ((a, b), (b, a)))
                x, y = rank(a), rank(b)
                return {"=": x == y, "<>": x != y, "<": x < y, ">": x > y, "<=": x <= y, ">=": x >= y}[sign]
            if sign == "&":
                return "".join("" if v is None else f"{v:.15g}" if isinstance(v, (int, float)) else v for v in (a, b))
            a, b = number(a), number(b)
            if sign == "/" and not b:
                raise Wrong("#DIV/0!")
            return {"+": lambda: a + b, "-": lambda: a - b, "*": lambda: a * b,
                    "/": lambda: a / b, "^": lambda: a ** b}[sign]()

        def work():
            a, b = left(), right()
            wide = [v for v in (a, b) if isinstance(v, list) and (len(v) > 1 or len(v[0]) > 1)]
            if not wide:
                return one(self.scalar(a), self.scalar(b))
            if len({(len(v), len(v[0])) for v in wide}) > 1:
                raise Unknown("діапазони різного розміру")
            a, b = (v if any(v is w for w in wide) else [[self.scalar(v)] * len(wide[0][0])] * len(wide[0])
                    for v in (a, b))
            return [[one(x, y) for x, y in zip(*rows)] for rows in zip(a, b)]
        return work

    def numbers(self, given):
        for item in given:
            value = item()
            for v in flat([value]):
                if isinstance(v, Wrong):
                    raise v
                if isinstance(v, (int, float)) and not isinstance(v, bool):
                    yield v

    def do_sum(self, *given):
        return sum(self.numbers(given))

    def do_max(self, *given):
        return max(self.numbers(given), default=0)

    def do_min(self, *given):
        return min(self.numbers(given), default=0)

    def do_count(self, *given):
        return sum(isinstance(v, (int, float)) and not isinstance(v, bool) for g in given for v in flat([g()]))

    def do_if(self, test, yes, no=lambda: False):
        found = self.scalar(test())
        return self.scalar((yes if (found if isinstance(found, bool) else number(found)) else no)())

    def do_iferror(self, value, other):
        try:
            return self.scalar(value())
        except Wrong:
            return self.scalar(other())

    def do_match(self, wanted, where, way=lambda: 1.0):
        if self.scalar(way()) != 0:
            raise Unknown("MATCH без точного збігу")
        key = rank(self.scalar(wanted()))
        for at, value in enumerate(flat([where()]), 1):
            if value is not None and not isinstance(value, Wrong) and rank(value) == key:
                return at
        raise Wrong("#N/A")

    def do_index(self, where, row, column=lambda: 1.0):
        block, at, side = where(), int(number(self.scalar(row()))), int(number(self.scalar(column())))
        if at == 0:
            return block
        if at > len(block) or side > len(block[0]):
            raise Wrong("#REF!")
        if isinstance(block, Area):
            sheet, left, top = block.place
            return self.book.area(sheet, *[left + side - 1, top + at - 1] * 2)
        return self.scalar(block[at - 1][side - 1])

    def do_vlookup(self, wanted, where, column, near=lambda: True):
        if self.scalar(near()):
            raise Unknown("VLOOKUP без точного збігу")
        key, at = rank(self.scalar(wanted())), int(number(self.scalar(column())))
        for row in where():
            if row[0] is not None and not isinstance(row[0], Wrong) and rank(row[0]) == key:
                if at > len(row):
                    raise Wrong("#REF!")
                return self.scalar(row[at - 1])
        raise Wrong("#N/A")

    # ---- перевірки
    def truths(self, given):
        for value in flat([item() for item in given]):
            if isinstance(value, Wrong):
                raise value
            if value is not None:
                yield bool(number(value))

    def do_and(self, *given):
        return all([*self.truths(given)])

    def do_or(self, *given):
        return any([*self.truths(given)])

    def do_not(self, item):
        return not number(self.scalar(item()))

    def do_isnumber(self, item):
        try:
            found = self.scalar(item())
        except Wrong:
            return False
        return isinstance(found, (int, float)) and not isinstance(found, bool)

    def do_isblank(self, item):
        try:
            return self.scalar(item()) is None
        except Wrong:
            return False

    def do_counta(self, *given):
        return sum(v is not None for g in given for v in flat([g()]))

    # ---- суми за умовою
    @staticmethod
    def fits(rule):
        """Перевірка за умовою SUMIFS: число, текст або порівняння на зразок «<=46381»."""
        sign, rest = re.fullmatch(r"(<=|>=|<>|<|>|=)?(.*)", f"{rule:.15g}" if isinstance(rule, (int, float))
                                  else rule or "", re.S).groups()
        try:
            wanted = float(rest)
        except ValueError:
            if sign not in (None, "=", "<>") or set(rest) & set("*?~"):
                raise Unknown("умова SUMIFS")
            return lambda v: ((v or "").lower() == rest.lower() if isinstance(v, str) or v is None
                              else False) != (sign == "<>")

        def check(v):
            if not isinstance(v, (int, float)) or isinstance(v, bool):
                return sign == "<>"
            return {"<=": v <= wanted, ">=": v >= wanted, "<>": v != wanted, "<": v < wanted,
                    ">": v > wanted}.get(sign, v == wanted)
        return check

    def chosen(self, rules):
        """Для кожної клітинки діапазону: чи виконано всі умови."""
        kept = None
        for where, rule in zip(rules[::2], rules[1::2]):
            check = self.fits(self.scalar(rule()))
            found = [check(v) for v in flat([where()])]
            if kept is not None and len(found) != len(kept):
                raise Unknown("діапазони різного розміру")
            kept = found if kept is None else [a and b for a, b in zip(kept, found)]
        return kept

    def total(self, where, kept):
        cells = list(flat([where()]))
        if len(cells) != len(kept):
            raise Unknown("діапазони різного розміру")
        return sum(self.numbers([lambda: [v for v, good in zip(cells, kept) if good]]))

    def do_sumifs(self, where, *rules):
        return self.total(where, self.chosen(rules))

    def do_sumif(self, where, rule, what=None):
        return self.total(what or where, self.chosen((where, rule)))

    def do_countif(self, where, rule):
        return sum(self.chosen((where, rule)))

    def do_sumproduct(self, *given):
        columns = [list(flat([item()])) for item in given]
        if len({len(c) for c in columns}) > 1:
            raise Unknown("діапазони різного розміру")
        total = 0
        for row in zip(*columns):
            if bad := next((v for v in row if isinstance(v, Wrong)), None):
                raise bad
            total += math.prod(v if isinstance(v, (int, float)) and not isinstance(v, bool) else 0 for v in row)
        return total

    # ---- числа й дати
    def do_int(self, item):
        return math.floor(number(self.scalar(item())))

    def do_round(self, item, places):
        value, scale = number(self.scalar(item())), 10 ** int(number(self.scalar(places())))
        # половина завжди від нуля; 12 знаків прибирають похибку двійкового запису
        return math.copysign(math.floor(round(abs(value) * scale, 12) + 0.5) / scale, value)

    def do_row(self, item):
        area = item()
        if not isinstance(area, Area):
            raise Unknown("ROW без діапазону")
        return [[area.place[2] + i] for i in range(len(area))]

    def do_date(self, year, month, day):
        year, month, day = (int(number(self.scalar(v()))) for v in (year, month, day))
        year, month = year + (month - 1) // 12, (month - 1) % 12 + 1
        return serial(dt.date(year, month, 1)) + day - 1

    def do_year(self, item):
        return as_day(self.scalar(item())).year

    def do_month(self, item):
        return as_day(self.scalar(item())).month

    def do_day(self, item):
        return as_day(self.scalar(item())).day

    def do_eomonth(self, item, shift):
        day = as_day(self.scalar(item()))
        years, month = divmod(day.month - 1 + int(number(self.scalar(shift()))), 12)
        year = day.year + years
        return serial(dt.date(year, month + 1, calendar.monthrange(year, month + 1)[1]))

    # ---- текст
    def words(self, item):
        value = self.scalar(item())
        return "" if value is None else f"{value:.15g}" if isinstance(value, (int, float)) else value

    def do_text(self, item, look):
        code = self.words(look)
        if not re.fullmatch(r"(dd|mm|yyyy|[.\-/ ])+", code):
            raise Unknown(f"TEXT з форматом {code}")
        day = as_day(self.scalar(item()))
        return re.sub("yyyy|dd|mm", lambda m: {"yyyy": f"{day:%Y}", "dd": f"{day:%d}", "mm": f"{day:%m}"}[m[0]], code)

    def do_char(self, item):
        return chr(int(number(self.scalar(item()))))

    def do_substitute(self, text, old, new):
        return self.words(text).replace(self.words(old), self.words(new))

    def do_value(self, item):
        return float(number(self.scalar(item())))

    def do_find(self, wanted, text, start=lambda: 1.0):
        at = self.words(text).find(self.words(wanted), int(number(self.scalar(start()))) - 1)
        if at < 0:
            raise Wrong("#VALUE!")
        return at + 1

    def do_left(self, text, count=lambda: 1.0):
        count = int(number(self.scalar(count())))
        if count < 0:
            raise Wrong("#VALUE!")
        return self.words(text)[:count]

    def do_mid(self, text, start, count):
        start, count = (int(number(self.scalar(v()))) for v in (start, count))
        return self.words(text)[start - 1:start - 1 + count]
