# -*- coding: utf-8 -*-
"""Читання і запис простих таблиць .xlsx лише засобами Python (додаткові бібліотеки не потрібні)."""
import datetime as dt
import re
import zipfile
from xml.etree import ElementTree
from xml.sax.saxutils import escape

MAIN = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
LINK = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"


def column(reference):
    """'AB12' -> 27 (від нуля)."""
    number = 0
    for letter in re.match(r"[A-Z]+", reference)[0]:
        number = number * 26 + ord(letter) - 64
    return number - 1


def as_date(value):
    """Дата Excel (число) або текст ДД.ММ.РРРР -> date, інакше None."""
    if isinstance(value, float) and 30000 < value < 80000:
        return dt.date(1899, 12, 30) + dt.timedelta(days=int(value))
    try:
        return dt.datetime.strptime(str(value).strip(), "%d.%m.%Y").date()
    except ValueError:
        return None


def read(path):
    """{назва аркуша: [{номер стовпця: значення}]}; числа стають float."""
    with zipfile.ZipFile(path) as z:
        texts = []
        if "xl/sharedStrings.xml" in z.namelist():
            for item in ElementTree.fromstring(z.read("xl/sharedStrings.xml")):
                texts.append("".join(t.text or "" for t in item.iter(MAIN + "t")))
        targets = {r.get("Id"): r.get("Target") for r in
                   ElementTree.fromstring(z.read("xl/_rels/workbook.xml.rels"))}
        book = {}
        for sheet in ElementTree.fromstring(z.read("xl/workbook.xml")).iter(MAIN + "sheet"):
            target = targets[sheet.get(LINK)]
            name = target.lstrip("/") if target.startswith("/") else "xl/" + target
            if "worksheets/" not in name:
                continue
            rows = []
            for row in ElementTree.fromstring(z.read(name)).iter(MAIN + "row"):
                cells = {}
                for at, cell in enumerate(row.iter(MAIN + "c")):
                    kind, value = cell.get("t"), cell.find(MAIN + "v")
                    if kind == "inlineStr":
                        data = "".join(t.text or "" for t in cell.iter(MAIN + "t"))
                    elif value is None or value.text is None:
                        continue
                    elif kind == "s":
                        data = texts[int(value.text)]
                    elif kind in (None, "n"):
                        data = float(value.text)
                    else:
                        data = value.text
                    cells[column(cell.get("r")) if cell.get("r") else at] = data
                if cells:
                    rows.append(cells)
            book[sheet.get("name")] = rows
        return book


# ---------------------------------------------------------------- запис

STYLES = """<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<numFmts count="2"><numFmt numFmtId="164" formatCode="0.00"/>
<numFmt numFmtId="165" formatCode="dd.mm.yyyy"/></numFmts>
<fonts count="2"><font><sz val="11"/><name val="Calibri"/></font>
<font><b/><sz val="11"/><name val="Calibri"/></font></fonts>
<fills count="3"><fill><patternFill patternType="none"/></fill>
<fill><patternFill patternType="gray125"/></fill>
<fill><patternFill patternType="solid"><fgColor rgb="FFD9E1F2"/></patternFill></fill></fills>
<borders count="1"><border/></borders>
<cellStyleXfs count="1"><xf/></cellStyleXfs>
<cellXfs count="5"><xf xfId="0"/>
<xf xfId="0" fontId="1" fillId="2" applyFont="1" applyFill="1" applyAlignment="1">
<alignment horizontal="center" vertical="center" wrapText="1"/></xf>
<xf xfId="0" numFmtId="164" applyNumberFormat="1"/>
<xf xfId="0" numFmtId="165" applyNumberFormat="1"/>
<xf xfId="0" applyAlignment="1"><alignment horizontal="center"/></xf></cellXfs>
<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>"""
HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
SPACE = MAIN.strip("{}")
OFFICE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PACKAGE = "http://schemas.openxmlformats.org/package/2006/"


def letters(number):
    """27 (від нуля) -> 'AB'."""
    text = ""
    number += 1
    while number:
        number, rest = divmod(number - 1, 26)
        text = chr(65 + rest) + text
    return text


def cell(row, at, value, style):
    place = f'r="{letters(at)}{row}"'
    if value is None or value == "":
        return ""
    if isinstance(value, dt.date):
        return f'<c {place} s="3"><v>{(value - dt.date(1899, 12, 30)).days}</v></c>'
    if isinstance(value, float):
        return f'<c {place} s="2"><v>{value!r}</v></c>'
    if isinstance(value, int):
        return f'<c {place}><v>{value}</v></c>'
    return f'<c {place} s="{style}" t="inlineStr"><is><t>{escape(str(value))}</t></is></c>'


def sheet_xml(rows):
    """Аркуш: перший рядок - шапка, закріплена і з фільтром."""
    last = f"{letters(len(rows[0]) - 1)}{len(rows)}"
    widths = "".join(
        f'<col min="{i}" max="{i}" width="{min(40, max([12] + [len(str(v)) + 2 for v in column[1:]]))}"'
        ' customWidth="1"/>' for i, column in enumerate(zip(*rows), 1))
    body = "".join(
        f'<row r="{n}"' + (' ht="45" customHeight="1"' if n == 1 else "") + ">"
        + "".join(cell(n, at, value, 1 if n == 1 else 4) for at, value in enumerate(row)) + "</row>"
        for n, row in enumerate(rows, 1))
    return (f'{HEAD}<worksheet xmlns="{SPACE}"><sheetViews><sheetView workbookViewId="0">'
            '<pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView>'
            f'</sheetViews><cols>{widths}</cols><sheetData>{body}</sheetData>'
            f'<autoFilter ref="A1:{last}"/></worksheet>')


def write(path, book):
    """book: {назва аркуша: [шапка, рядок, ...]}; рядки однакової довжини."""
    kind = "application/vnd.openxmlformats-officedocument.spreadsheetml."
    count = range(1, len(book) + 1)
    parts = {
        "[Content_Types].xml": f'<Types xmlns="{PACKAGE}content-types">'
            '<Default Extension="rels" ContentType='
            '"application/vnd.openxmlformats-package.relationships+xml"/>'
            '<Default Extension="xml" ContentType="application/xml"/>'
            f'<Override PartName="/xl/workbook.xml" ContentType="{kind}sheet.main+xml"/>'
            f'<Override PartName="/xl/styles.xml" ContentType="{kind}styles+xml"/>'
            + "".join(f'<Override PartName="/xl/worksheets/sheet{i}.xml" '
                      f'ContentType="{kind}worksheet+xml"/>' for i in count) + "</Types>",
        "_rels/.rels": f'<Relationships xmlns="{PACKAGE}relationships"><Relationship Id="rId1" '
            f'Type="{OFFICE}/officeDocument" Target="xl/workbook.xml"/></Relationships>',
        "xl/workbook.xml": f'<workbook xmlns="{SPACE}" xmlns:r="{OFFICE}"><sheets>'
            + "".join(f'<sheet name="{escape(name)}" sheetId="{i}" r:id="rId{i}"/>'
                      for i, name in enumerate(book, 1)) + "</sheets></workbook>",
        "xl/_rels/workbook.xml.rels": f'<Relationships xmlns="{PACKAGE}relationships">'
            + "".join(f'<Relationship Id="rId{i}" Type="{OFFICE}/worksheet" '
                      f'Target="worksheets/sheet{i}.xml"/>' for i in count)
            + f'<Relationship Id="rId{len(book) + 1}" Type="{OFFICE}/styles" Target="styles.xml"/>'
            "</Relationships>",
        "xl/styles.xml": STYLES,
    }
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for name, text in parts.items():
            z.writestr(name, HEAD + text)
        for i, rows in enumerate(book.values(), 1):
            z.writestr(f"xl/worksheets/sheet{i}.xml", sheet_xml(rows))
