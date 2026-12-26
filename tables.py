# -*- coding: utf-8 -*-
"""Затверджена форма таблиць дейліка: підписи, графи й формули готового файлу як у зразку.

Шаблон у папці tool не змінюється: форма наводиться лише в копії, яку складає daily.py. Файл,
у якому форма вже така, не чіпаємо. Тут же дані за дні, яких немає у шаблоні (daily_history.json).
"""
import json
import re
from pathlib import Path
from xml.sax.saxutils import escape

import form
import mesa

HISTORY = Path(__file__).resolve().parent / "daily_history.json"
READY = "Проєкт / Project:"                     # A5 у затвердженій формі
AREA = 267                                      # площа проєкту, км²
COMMENT = "E17"
ALERTS = [f"{c}{r}" for r in range(111, 128) for c in "CEJ"]
# напис, за яким упізнаємо стару форму: інакше клітинки могли зсунутися
OLD = {"A5": "Проект", "I7": "Днів на проекті", "A24": "Загальна", "H96": "Всього втрачено",
       "A107": "Повітряні тривоги", "A128": "Тривалість тривог"}
TEXTS = {
    "A5": READY, "D6": "м. Заводське, Миргородський район, Україна",
    "I7": "Днів реєстрації / Recording days", "H11": "Приліпко В.А.",
    "I22": "≈ km²", "J22": "Заплановано ПЗ / Planned SP",
    "A24": "Записано за добу / Recorded today", "A26": "Зареєстровано за проєкт / Recorded to date",
    "A28": "Умовно забраковані / Брак / Provisionally rejected / Rejected",
    "A30": "Прийнято за добу / Accepted today", "A32": "Прийнято за проєкт / Accepted to date",
    "A34": "Файли Quantum / Quantum files", "A35": "Прийнято та залишок / Accepted and remaining",
    "D36": "План ПЗ/день / Target", "G36": "Факт ПЗ/день / Actual",
    "D38": None, "D42": None, "D46": None, "G46": None,
    "D40": "План ПЗ / Planned SP", "G40": "Прийнято / Accepted SP",
    "H96": "Всього Втрачено та Пошкоджено / Total Lost & Damaged", "H97": "Всього втрачено / Total Lost",
    "J96": None, "J97": None, "A99": "План за проєктом / Project plan",
    "A107": "Повітряні тривоги / Air raid alerts (map.ukrainealarm.com)",
    "A128": "Сума інтервалів / Total duration", "J87": 100}
FIRST_SHOT = "INDEX({0}!C5:C697,MATCH(TRUE,INDEX({0}!K5:K697>0,0),0))"     # перший день реєстрації
FORMULAS = {
    "L7": f"IFERROR(MAX(J4-{FIRST_SHOT}+1,0),0)",
    "D26": "{0}!H4", "F26": "{0}!I4+{0}!J4", "G26": "D26+F26", "L31": "{0}!BE2-G32",
    "F28": "{0}!M4+{0}!N4", "F32": "{0}!P4+{0}!Q4", "D34": "D32", "F34": "F32",
    "G38": "IF(L7>0,G32/L7,0)", "K85": "{0}!Y4", "K96": "J94+K94-L94", "K97": "J94-L94",
    "G128": 'IF(SUM(G111:I127)=0,"",SUM(G111:I127))', "A47": "G128",
    **{f"I{r}": f"({AREA}/{{0}}!BE2)*G{r}" for r in (26, 28, 30, 32)}, "I34": None,
    **{f"G{r}": f'IF(E{r}="","",E{r}-C{r})' for r in range(111, 117)}}
HOLES = {"E105": "AH", "H105": "AI"}            # пробурено за проєкт E1 і E2
MERGES = {"H96:I97": ("H96:J96", "H97:J97"), "J96:L97": ("K96:L96", "K97:L97"),
          "J87:L88": ("J87:J88", "K87:L88")}
HEIGHTS = {96: 27.75, 97: 15}


def cell(text, address, body, style=None):
    """Замінює весь вміст клітинки. body: None, число, текст або ("f", формула)."""
    found = re.search(rf'<c r="{address}"([^>]*?)(?:/>|>.*?</c>)', text, re.S)
    if not found:
        raise mesa.MesaError(f"змінилася форма дейліка: немає клітинки {address}")
    look = re.sub(r'\s+t="[^"]*"', "", found[1]).rstrip()
    if style is not None:
        look = re.sub(r'\bs="\d+"', f's="{style}"', look)
    inside = ("/>" if body is None else f"><f>{escape(body[1])}</f></c>" if isinstance(body, tuple) else
              f' t="inlineStr"><is><t>{escape(body)}</t></is></c>' if isinstance(body, str) else f"><v>{body}</v></c>")
    return text[:found.start()] + f'<c r="{address}"{look}{inside}' + text[found.end():]


def style_of(text, address):
    return re.search(rf'<c r="{address}"[^>]*?\bs="(\d+)"', text)[1]


def boxed(styles):
    """Номер стилю: ціле число або текст з рамкою, по центру, з переносом, без заливки; або None."""
    formats = re.search(r"<cellXfs.*?</cellXfs>", styles, re.S)[0]
    wanted = ('numFmtId="0"', 'fontId="5"', 'fillId="0"', 'borderId="3"', 'horizontal="center"', 'wrapText="1"')
    return next((i for i, x in enumerate(re.findall(r"<xf [^>]*?/>|<xf .*?</xf>", formats, re.S))
                 if all(w in x for w in wanted)), None)


def is_ready(sheet, shared):
    return form.cell_texts(sheet, shared).get("A5") == READY


def approved(sheet, shared, styles, input_name):
    """Аркуш «Дейлік» у затвердженій формі."""
    texts = form.cell_texts(sheet, shared)
    if other := [a for a, start in OLD.items() if not texts.get(a, "").startswith(start)]:
        raise mesa.MesaError(f"незнайома форма таблиць у клітинках {', '.join(other)}")
    frame = boxed(styles) or style_of(sheet, "H96")
    for address in [f"{c}{r}" for r in (96, 97) for c in "HIJKL"] + ["J87", "J88"]:
        sheet = cell(sheet, address, None, frame)
    for address, value in TEXTS.items():
        sheet = cell(sheet, address, value, style_of(sheet, "G36") if address == "D36" else None)
    for address, value in FORMULAS.items():
        sheet = cell(sheet, address, value and ("f", value.format(input_name)))
    for old, fresh in MERGES.items():
        sheet, done = re.subn(rf'<mergeCell ref="{old}"\s*/>', "".join(f'<mergeCell ref="{m}"/>' for m in fresh), sheet)
        if not done:
            raise mesa.MesaError(f"змінилася форма дейліка: немає об'єднання {old}")
    sheet = re.sub(r'<mergeCells count="\d+"', f'<mergeCells count="{sheet.count("<mergeCell ")}"', sheet)
    sheet = sheet.replace('sqref="J96:L97"', 'sqref="K96:L97"')
    for row, tall in HEIGHTS.items():
        head = re.search(rf'<row r="{row}"[^>]*>', sheet)[0]
        fresh = re.sub(r'\s(ht|customHeight)="[^"]*"', "", head)
        sheet = sheet.replace(head, f'{fresh[:-1]} ht="{tall}" customHeight="1">', 1)
    return sheet


def approved_input(data):
    """«Заповнювати»: підпис переїздів без зайвого рядка, інакше на «Дейлік» він обрізаний."""
    return cell(data, "AO2", "Переїзди віб./ Vib. relocations")


def charts(book):
    """{шлях: текст} кругової діаграми: прийняті ПЗ і залишок, у затверджених кольорах."""
    found = {}
    for name in book.namelist():
        if re.fullmatch(r"xl/charts/chart\d+\.xml", name):
            text = book.read(name).decode("utf-8")
            if "<c:pieChart>" in text and "$G$26," in text:
                text = text.replace("$G$26,", "$G$32,")
                at = text.find('<c:idx val="1"')
                found[name] = text[:at] + re.sub(r'<a:schemeClr val="accent2"\s*/>', '<a:srgbClr val="FFA594"/>',
                                                 text[at:], count=1)
    return found


def drilled_total(sheet, input_name, counted, known):
    """Пробурено за проєкт: формула, а якщо поділ на E1 і E2 інший, ніж у файлі буріння, числа з файлу."""
    for address, column in HOLES.items():
        same = known is None or known == counted
        sheet = cell(sheet, address, ("f", f"{input_name}!{column}4") if same else known[column])
    return sheet


def history():
    """{дата РРРР-ММ-ДД: {графа: значення}} з дейліків, складених до програми; {} якщо файлу немає."""
    try:
        return json.loads(HISTORY.read_text(encoding="utf-8"))
    except FileNotFoundError:
        return {}
    except ValueError as exc:
        raise mesa.MesaError(f"пошкоджено файл {HISTORY.name}: {exc}")
