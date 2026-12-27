# -*- coding: utf-8 -*-
"""Коротка інструкція по фільтрах MESA зі статистикою за день: одна сторінка .html.

Усі числа рахуються з готової копії проєкту, тож мають збігатися з тим, що покаже MESA.
"""
import datetime as dt
import html
import re
import struct
from collections import Counter
from xml.etree import ElementTree

import alternates
import mesa
import receivers

EMPTY = alternates.NOTHING
BAD, WORST = 3, max(receivers.STATES)     # від цього коду нода потребує уваги
# коди в проєкт вносять при веденні MESA, програма їх лише переносить; значення з таблиці QC за 25.12.2026
R_OUT = {1: "проєктні живі ПП", 2: "випавші за погодженим проєктом", 3: "глибока вода",
         4: "промислові об'єкти й залізниця", 5: "приватний сектор", 6: "сезонне затоплення"}
STYLE = """
@page{size:A4;margin:10mm}
body{font:12px/1.35 Arial,sans-serif;color:#1a1a1a;background:#fff;max-width:760px;margin:16px auto;padding:0 12px}
h1{font-size:18px;margin:0 0 4px}h2{font-size:14px;margin:12px 0 4px}p,ol{margin:4px 0}ol{padding-left:20px}
table{border-collapse:collapse;width:100%}th,td{border:1px solid #999;padding:1px 6px;text-align:left}
th{background:#d9e1f2}.n{text-align:right;white-space:nowrap}.key td{font-weight:bold;background:#fff2cc}
code{font:12px Consolas,monospace;white-space:nowrap}
@media print{body{margin:0;padding:0;max-width:none}*{print-color-adjust:exact;-webkit-print-color-adjust:exact}}
"""


def count(number):
    return f"{number:,}".replace(",", "\u00a0")


def table(head, rows):
    """rows: [(чи виділити, клітинки)]; числа вирівнюються праворуч."""
    def cell(tag, value):
        number = isinstance(value, int)
        return f'<{tag}{" class=n" if number else ""}>{count(value) if number else value}</{tag}>'
    return ("<table><tr>" + "".join(cell("th", v) for v in head) + "</tr>"
            + "".join(f'<tr{" class=key" if key else ""}>' + "".join(cell("td", v) for v in row) + "</tr>"
                      for key, row in rows) + "</table>")


def active_filters(project):
    """[(назва, вид умови, від, до)] увімкнених фільтрів ПП або None, якщо файл .xml не прочитано."""
    try:
        root = ElementTree.parse(project.with_suffix(".xml")).getroot()
        found = root.find("AttributeFilters/ReceiverAttributeFilters")
        return [(f.findtext("Description", "").strip(), int(f.findtext("Type")),
                 float(f.findtext("Min")), float(f.findtext("Max")))
                for f in (found.iter("Filter") if found is not None else ())
                if f.findtext("IsActive", "").strip() == "1"]
    except (OSError, ValueError, TypeError, ElementTree.ParseError):
        return None


def shown(condition):
    """Умова так, як її пише MESA у легенді."""
    name, kind, low, high = condition
    text = {1: f"= {low:g}", 2: f"≠ {low:g}", 3: f"від {low:g} до {high:g}"}.get(kind, "")
    return f"<code>{html.escape(name)} {text}</code>"


def page(project, day):
    """Текст інструкції для копії project."""
    suffix, extra, counter, length, *_ = alternates.PARTS["RPs"]
    rows = list(mesa.records(project, suffix, counter, length))
    live = [bool(r[33] & 1) for r in rows]
    data = alternates.Attributes(project.with_suffix(extra), len(rows))
    values = {name.decode("latin-1"): struct.unpack(f"<{len(rows)}i", column)
              for (name, kind), column in zip(data.plain, data.columns) if kind == alternates.WHOLE}
    today = f"Node_{day:%d%m%Y}"

    def line(name, low, high, about, key=False):
        """Рядок таблиці: скільки ПП проходить умову і скільки з них вимкнено."""
        found = [on for v, on in zip(values[name], live) if v != EMPTY and low <= v <= high]
        return key, (f"<code>{name}</code>", str(low), str(high), about, len(found), found.count(False))
    head = ("Атрибут", "Від", "До", "Що видно на карті", "ПП", "З них вимкнені")

    out = [f"<h1>Фільтри MESA за {day:%d.%m.%Y}</h1>",
           f"<p>Проєкт {html.escape(project.stem)}. Активних ПП {count(sum(live))}.</p>",
           "<h2>Як увімкнути</h2><ol><li>Меню <b>Attributes/Filtering</b>, фільтри приймачів "
           "(Receiver).</li>"]
    filters = active_filters(project)
    if filters is None:
        out.append("<li>Вимкніть усі фільтри ПП, які вже ввімкнено.</li>")
    elif filters:
        out.append("<li>Вимкніть фільтри ПП, які вже ввімкнено в проєкті: "
                   + ", ".join(map(shown, filters)) + ".</li>")
    out.append("<li>Додайте один фільтр: атрибут і значення «від» та «до» з таблиці. Де «від» і «до» "
               "однакові, задайте умову «=».</li></ol>")

    out.append(f"<h2>Стан нод за {day:%d.%m.%Y}</h2>")
    if today in values:
        states = [line(today, BAD, WORST, "нода потребує уваги, усі причини разом", True)]
        states += [line(today, code, code, html.escape(text[0].lower() + text[1:] if text[1:2].islower()
                                                       else text))
                   for code, text in sorted(receivers.STATES.items(), reverse=True)]
        out += [table(head, states), "<p>Якщо в ноди кілька проблем, записано одну, з найбільшим "
                f"пріоритетом. Історія кожної ноди: <code>NODE_HISTORY_{day:%d%m%Y}.xlsx</code> "
                "у папці копії.</p>"]
    else:
        out.append(f"<p><b>НЕ ВНЕСЕНО: немає придатного NodeStatus за {day:%d.%m.%Y}.</b></p>")

    out.append("<h2>Причини на ПП, атрибут <code>r_out</code></h2>")
    if "r_out" in values:
        found = sorted(set(values["r_out"]) - {EMPTY})
        out.append(table(head, [line("r_out", v, v, R_OUT.get(v, "<b>значення невідоме</b>, уточніть у тих, "
                                                              "хто його вніс")) for v in found]))
        notes = []
        only = {low for name, kind, low, _ in filters or () if name == "r_out" and kind == 1}
        if only:
            hidden = sum(on and v not in only for v, on in zip(values["r_out"], live))
            notes.append(f"Увімкнені в проєкті фільтри r_out ховають живих ПП: {count(hidden)}."
                         if hidden else "Увімкнені в проєкті фільтри r_out разом пропускають усі живі ПП.")
        notes.append("Вимкнені ПП MESA малює кольором Dead.")
        out.append(f"<p>{' '.join(notes)}</p>")
    else:
        out.append("<p>У проєкті за цю дату такого атрибута немає.</p>")

    if today in values:
        stamp, week, old = (int(f"{day - dt.timedelta(n):%Y%m%d}") for n in (0, 6, 7))
        wanted = [("Node_Dep_Date", stamp, stamp, "ноду встановлено або перевстановлено цього дня"),
                  ("Node_Dep_Date", week, stamp, "те саме за останні 7 днів"),
                  ("Node_Dep_Date", 0, 0, "неможлива дата встановлення, збій годинника ноди"),
                  ("Node_Pull_Date", stamp, stamp, "ноду зчитано цього дня"),
                  ("Node_Pull_Date", 20260901, old, "ноду не зчитували 7 днів і довше"),
                  ("Node_Battery", 0, 34, "батарея нижче 35%"),
                  ("Node_GPS", 2, 4, "GPS не визначився")]
        out += ["<h2>Інші корисні фільтри</h2>",
                table(head, [line(*w) for w in wanted if w[0] in values])]
        past = sorted((dt.datetime.strptime(n[5:], "%d%m%Y").date(), n) for n in values
                      if re.fullmatch(r"Node_\d{8}", n))
        days = [(f"{d:%d.%m}", *(Counter(values[n])[c] for c in (1, 2)),
                 sum(BAD <= v <= WORST for v in values[n])) for d, n in past]
        if len(days) > 1:
            body = [(False, (name, *(row[at] for row in days))) for at, name in
                    ((1, "справні, 1"), (2, "шум, 2"), (3, f"увага, {BAD}–{WORST}"))]
            out += ["<h2>Порівняння за днями, атрибути <code>Node_ДДММРРРР</code></h2>",
                    '<div style="font-size:10px">', table(("Код", *(row[0] for row in days)), body), "</div>"]
    return (f'<!DOCTYPE html>\n<html lang="uk"><head><meta charset="utf-8"><title>Фільтри MESA '
            f"{day:%d.%m.%Y}</title><style>{STYLE}</style></head><body>\n" + "\n".join(out)
            + "\n</body></html>\n")
