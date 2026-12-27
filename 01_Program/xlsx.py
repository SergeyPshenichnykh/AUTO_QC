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
<fonts count="5"><font><sz val="11"/><name val="Calibri"/></font>
<font><b/><sz val="11"/><name val="Calibri"/></font>
<font><b/><sz val="16"/><name val="Calibri"/></font>
<font><b/><sz val="12"/><name val="Calibri"/></font>
<font><u/><sz val="11"/><color rgb="FF0563C1"/><name val="Calibri"/></font></fonts>
<fills count="6"><fill><patternFill patternType="none"/></fill>
<fill><patternFill patternType="gray125"/></fill>
<fill><patternFill patternType="solid"><fgColor rgb="FFD9E1F2"/></patternFill></fill>
<fill><patternFill patternType="solid"><fgColor rgb="FFF8CBAD"/></patternFill></fill>
<fill><patternFill patternType="solid"><fgColor rgb="FFFFE699"/></patternFill></fill>
<fill><patternFill patternType="solid"><fgColor rgb="FFC6E0B4"/></patternFill></fill></fills>
<borders count="1"><border/></borders>
<cellStyleXfs count="1"><xf/></cellStyleXfs>
<cellXfs count="12"><xf xfId="0"/>
<xf xfId="0" fontId="1" fillId="2" applyFont="1" applyFill="1" applyAlignment="1">
<alignment horizontal="center" vertical="center" wrapText="1"/></xf>
<xf xfId="0" numFmtId="164" applyNumberFormat="1"/>
<xf xfId="0" numFmtId="165" applyNumberFormat="1"/>
<xf xfId="0" applyAlignment="1"><alignment horizontal="center"/></xf>
<xf xfId="0" fontId="0" applyFont="1" applyAlignment="1"><alignment vertical="top" wrapText="1"/></xf>
<xf xfId="0" fontId="2" applyFont="1" applyAlignment="1"><alignment vertical="center" wrapText="1"/></xf>
<xf xfId="0" fontId="3" fillId="2" applyFont="1" applyFill="1"/>
<xf xfId="0" fontId="4" applyFont="1"/>
<xf xfId="0" fontId="3" fillId="3" applyFont="1" applyFill="1" applyAlignment="1"><alignment vertical="center" wrapText="1"/></xf>
<xf xfId="0" fontId="3" fillId="4" applyFont="1" applyFill="1" applyAlignment="1"><alignment vertical="center" wrapText="1"/></xf>
<xf xfId="0" fontId="3" fillId="5" applyFont="1" applyFill="1" applyAlignment="1"><alignment vertical="center" wrapText="1"/></xf></cellXfs>
<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>"""
# стилі рядків аркуша з текстом: (номер у cellXfs, знаків у рядку, висота рядка)
LINES = {"text": (5, 102, 15.5), "title": (6, 62, 24), "head": (7, 85, 19), "link": (8, 95, 15.5),
         "bad": (9, 80, 19), "wait": (10, 80, 19), "good": (11, 80, 19)}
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


def text_xml(lines):
    """Аркуш з текстом в одному стовпці: [(текст, стиль з LINES, аркуш для посилання або '')]."""
    body, links = [], []
    for n, (text, name, sheet) in enumerate(lines, 1):
        style, most, height = LINES[name]
        rows = used = 1                      # Excel переносить цілими словами
        for word in text.split():
            used += len(word) + 1
            if used > most:
                rows, used = rows + 1, len(word) + 1
        gap = 5 if name in ("text", "bad", "wait", "good") and text else 0
        body.append(f'<row r="{n}" ht="{rows * height + gap}" customHeight="1">'
                    f'<c r="A{n}" s="{style}" t="inlineStr"><is><t>{escape(text)}</t></is></c></row>')
        if sheet:
            quoted = sheet.replace("'", "''")
            place = escape(f"'{quoted}'!A1", {'"': "&quot;"})
            links.append(f'<hyperlink ref="A{n}" location="{place}"/>')
    return (f'{HEAD}<worksheet xmlns="{SPACE}"><sheetPr><pageSetUpPr fitToPage="1"/></sheetPr>'
            '<sheetViews><sheetView showGridLines="0" workbookViewId="0"/></sheetViews>'
            f'<cols><col min="1" max="1" width="98" customWidth="1"/></cols><sheetData>{"".join(body)}</sheetData>'
            + (f'<hyperlinks>{"".join(links)}</hyperlinks>' if links else "")
            + '<pageMargins left="0.4" right="0.4" top="0.5" bottom="0.5" header="0.3" footer="0.3"/>'
            '<pageSetup paperSize="9" fitToWidth="1" fitToHeight="0"/></worksheet>')


def picture_xml(size):
    """(аркуш, креслення) для одного зображення .jpg розміром size пікселів."""
    wide = 1300                              # пікселів на екрані; саме зображення більше
    box = f'cx="{wide * 9525}" cy="{round(wide * size[1] / size[0]) * 9525}"'
    sheet = (f'{HEAD}<worksheet xmlns="{SPACE}" xmlns:r="{OFFICE}"><sheetPr><pageSetUpPr fitToPage="1"/></sheetPr>'
             '<sheetViews><sheetView showGridLines="0" workbookViewId="0"/></sheetViews><sheetData/>'
             '<pageSetup paperSize="9" orientation="landscape"/><drawing r:id="rId1"/></worksheet>')
    main = "http://schemas.openxmlformats.org/drawingml/2006/"
    drawing = (f'{HEAD}<xdr:wsDr xmlns:xdr="{main}spreadsheetDrawing" xmlns:a="{main}main" xmlns:r="{OFFICE}">'
               '<xdr:oneCellAnchor><xdr:from><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>0</xdr:row>'
               f'<xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:ext {box}/><xdr:pic><xdr:nvPicPr>'
               '<xdr:cNvPr id="2" name="map"/><xdr:cNvPicPr><a:picLocks noChangeAspect="1"/></xdr:cNvPicPr></xdr:nvPicPr>'
               '<xdr:blipFill><a:blip r:embed="rId1"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill>'
               f'<xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext {box}/></a:xfrm><a:prstGeom prst="rect"><a:avLst/>'
               '</a:prstGeom></xdr:spPr></xdr:pic><xdr:clientData/></xdr:oneCellAnchor></xdr:wsDr>')
    return sheet, drawing


def write(path, book, front=(None, ())):
    """book: {назва аркуша: [шапка, рядок, ...]}; рядки однакової довжини.

    front: аркуші перед таблицями, (назва, рядки для text_xml) і [(назва, вміст .jpg, розмір)].
    """
    text, pictures = front
    sheets = [*((text[0], text_xml(text[1])) for _ in range(bool(text))),
              *((name, picture_xml(size)[0]) for name, _, size in pictures),
              *((name, sheet_xml(rows)) for name, rows in book.items())]
    book = dict(sheets)
    kind = "application/vnd.openxmlformats-officedocument.spreadsheetml."
    count = range(1, len(book) + 1)
    parts = {
        "[Content_Types].xml": f'<Types xmlns="{PACKAGE}content-types">'
            '<Default Extension="rels" ContentType='
            '"application/vnd.openxmlformats-package.relationships+xml"/>'
            '<Default Extension="xml" ContentType="application/xml"/>'
            + ('<Default Extension="jpg" ContentType="image/jpeg"/>' if pictures else "")
            + "".join(f'<Override PartName="/xl/drawings/drawing{i}.xml" ContentType="application/'
                      'vnd.openxmlformats-officedocument.drawing+xml"/>' for i in range(1, len(pictures) + 1)) +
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
        for i, sheet in enumerate(book.values(), 1):
            z.writestr(f"xl/worksheets/sheet{i}.xml", sheet)
        for i, (_, content, size) in enumerate(pictures, 1):         # аркуші з картами одразу після тексту
            for name, kind, target in ((f"worksheets/_rels/sheet{i + bool(text)}", "drawing", f"../drawings/drawing{i}.xml"),
                                       (f"drawings/_rels/drawing{i}", "image", f"../media/map{i}.jpg")):
                z.writestr(f"xl/{name}.xml.rels", f'{HEAD}<Relationships xmlns="{PACKAGE}relationships">'
                           f'<Relationship Id="rId1" Type="{OFFICE}/{kind}" Target="{target}"/></Relationships>')
            z.writestr(f"xl/drawings/drawing{i}.xml", picture_xml(size)[1])
            z.writestr(f"xl/media/map{i}.jpg", content, zipfile.ZIP_STORED)
