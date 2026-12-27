# -*- coding: utf-8 -*-
"""PDF дейліка: лише вкладка «Дейлік», поруч з Excel і під тією самою назвою.

PDF робить Excel, встановлений на ПК, а якщо його немає, то LibreOffice. Excel відкриває файл лише для
читання в окремому вікні, якого не видно, тож відкритий у вас дейлік не чіпає.
Час зміни PDF дорівнює часу зміни Excel, з якого його зроблено: так видно, чи PDF застарів.
"""
import base64
import ctypes
import datetime as dt
import os
import re
import shutil
import subprocess
import sys
import tempfile
import zipfile
from pathlib import Path

SHEET = "Дейлік"
A4 = 595.32, 841.92                             # пунктів
WAIT = 240                                      # секунд на один файл
LIBRE = (r"LibreOffice\program\soffice.exe", r"LibreOffice\program\soffice.com")

# шляхи йдуть через змінні середовища, щоб лапки й кирилиця в них нічого не зламали
EXCEL = """
$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [Text.Encoding]::UTF8
[Threading.Thread]::CurrentThread.CurrentCulture = 'en-US'
try { $xl = New-Object -ComObject Excel.Application } catch { [Console]::WriteLine('NOEXCEL ' + $_.Exception.Message); exit 3 }
$book = $null
try {
  [Console]::WriteLine('HWND ' + $xl.Hwnd)
  $xl.Visible = $false
  $xl.DisplayAlerts = $false
  $xl.AutomationSecurity = 3
  $book = $xl.Workbooks.Open($env:AUTO_QC_XLSX, 0, $true)
  $xl.Calculate()
  $sheet = $book.Worksheets.Item($env:AUTO_QC_SHEET)
  if ($env:AUTO_QC_AREA) { $sheet.PageSetup.PrintArea = $env:AUTO_QC_AREA }
  $sheet.ExportAsFixedFormat(0, $env:AUTO_QC_PDF, 0, $false, $false)
  [Console]::WriteLine('DONE')
} catch {
  [Console]::WriteLine('FAILED ' + $_.Exception.Message)
} finally {
  if ($book) { try { $book.Close($false) } catch {} }
  try { $xl.Quit() } catch {}
  [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($xl)
}
"""


class PdfError(Exception):
    pass


def target_of(book):
    return book.with_suffix(".pdf")


def is_old(book):
    """Чи немає PDF або він зроблений з іншого стану Excel."""
    target = target_of(book)
    return not target.is_file() or abs(target.stat().st_mtime - book.stat().st_mtime) > 2


def end_excel(text):
    """Закриває лише той Excel, який запустили ми і який не відповів."""
    found = re.search(r"HWND (\d+)", text or "")
    if found:
        pid = ctypes.c_ulong()
        ctypes.windll.user32.GetWindowThreadProcessId(ctypes.c_void_p(int(found[1])), ctypes.byref(pid))
        if pid.value:
            subprocess.run(["taskkill", "/F", "/PID", str(pid.value)], capture_output=True)


def print_area(book):
    """Область друку вкладки з файлу, на зразок $A$1:$L$448: Excel 2019 сам її з файлу не бере."""
    with zipfile.ZipFile(book) as z:
        text = z.read("xl/workbook.xml").decode("utf-8")
    found = re.search(rf"""_xlnm\.Print_Area"[^>]*>'?{SHEET}'?!(\$[A-Z]+\$\d+:\$[A-Z]+\$\d+)<""", text)
    return found[1] if found else ""


def to_a4(path):
    """Зменшує сторінки до A4: Excel з деякими принтерами робить їх більшими, у масштабі аркуша.

    Дописує в кінець файлу нові описи сторінок, самі сторінки не змінює. Незнайомий файл лишає як є.
    """
    data = path.read_bytes()
    start, tail = re.findall(rb"startxref\s+(\d+)", data), re.findall(rb"trailer\s*<<(.*?)>>\s*startxref", data, re.S)
    if not start or not tail:
        return False
    size = max(int(n) for n in re.findall(rb"/Size\s+(\d+)", tail[-1]) or [b"0"])
    pages, fresh = {}, []
    for number, body in re.findall(rb"[\r\n](\d+) 0 obj\s*(<<\s*/Type\s*/Page\b(?!s).*?>>)\s*endobj", data, re.S):
        box = re.search(rb"/MediaBox\s*\[\s*0\s+0\s+([\d.]+)\s+([\d.]+)\s*\]", body)
        inside = re.search(rb"/Contents\s+(\d+ 0 R)", body)
        if not box or not inside:
            return False
        width, height = float(box[1]), float(box[2])
        scale = min(A4[0] / width, A4[1] / height)
        if scale < 0.99:
            pages[int(number)] = body, box, inside, scale
    if not size or not pages:
        return False
    for number, (body, box, inside, scale) in pages.items():
        before = f"q {scale:.6f} 0 0 {scale:.6f} 0 0 cm".encode()
        for stream in (before, b"Q"):
            fresh.append((size, b"<</Length %d>>\nstream\n%s\nendstream" % (len(stream), stream)))
            size += 1
        body = body.replace(box[0], f"/MediaBox[0 0 {float(box[1]) * scale:.2f} {float(box[2]) * scale:.2f}]".encode())
        body = body.replace(inside[0], b"/Contents[%d 0 R %s %d 0 R]" % (size - 2, inside[1], size - 1))
        fresh.append((number, body))
    out, places = bytearray(data if data.endswith(b"\n") else data + b"\n"), {}
    for number, body in fresh:
        places[number] = len(out)
        out += b"%d 0 obj\n%s\nendobj\n" % (number, body)
    table = len(out)
    out += b"xref\n"
    for number in sorted(places):
        out += b"%d 1\n%010d 00000 n\r\n" % (number, places[number])
    keep = re.sub(rb"/(?:Size|Prev|XRefStm)\s+\d+", b"", tail[-1])
    out += b"trailer\n<<%s/Size %d/Prev %s>>\nstartxref\n%d\n%%%%EOF\n" % (keep, size, start[-1], table)
    path.write_bytes(out)
    return True


def by_excel(book, fresh):
    """PDF через Excel. Повертає '' або причину, чому не вийшло."""
    if sys.platform != "win32":
        return "Excel є лише у Windows"
    code = base64.b64encode(EXCEL.encode("utf-16-le")).decode("ascii")
    paths = {"AUTO_QC_XLSX": str(book), "AUTO_QC_PDF": str(fresh), "AUTO_QC_SHEET": SHEET,
             "AUTO_QC_AREA": print_area(book)}
    try:
        work = subprocess.Popen(
            ["powershell.exe", "-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass", "-EncodedCommand", code],
            stdin=subprocess.DEVNULL, stdout=subprocess.PIPE, stderr=subprocess.DEVNULL,
            env={**os.environ, **paths}, creationflags=0x08000000)      # без вікна
    except OSError as exc:
        return f"не запустився PowerShell ({exc})"
    try:
        text = work.communicate(timeout=WAIT)[0].decode("utf-8", "replace")
    except subprocess.TimeoutExpired:
        work.kill()
        end_excel(work.communicate()[0].decode("utf-8", "replace"))
        return f"Excel не відповів за {WAIT} с"
    except BaseException:                       # Ctrl+C: прихований Excel не лишаємо
        work.kill()
        end_excel(work.communicate()[0].decode("utf-8", "replace"))
        raise
    if "NOEXCEL" in text:
        return "на ПК немає Excel"
    failed = re.search(r"FAILED (.*)", text)
    return "" if "DONE" in text else f"Excel: {failed[1].strip() if failed else 'невідома помилка'}"


def libre():
    """Шлях до LibreOffice або None."""
    if found := shutil.which("soffice"):
        return found
    roots = (os.environ.get(name) for name in ("ProgramFiles", "ProgramFiles(x86)", "ProgramW6432"))
    return next((str(p) for root in roots if root for name in LIBRE if (p := Path(root) / name).is_file()), None)


def by_libre(book, fresh):
    """PDF через LibreOffice: у копії приховано решту вкладок, бо він друкує всю книгу."""
    office = libre()
    if not office:
        return "на ПК немає LibreOffice"
    folder = fresh.parent
    copy = folder / "daily.xlsx"

    def hide(sheet):
        plain = re.sub(r'\s+state="[^"]*"', "", sheet[0])
        return plain if f'name="{SHEET}"' in plain else plain.replace("<sheet ", '<sheet state="hidden" ', 1)
    with zipfile.ZipFile(book) as old, zipfile.ZipFile(copy, "w") as new:
        for item in old.infolist():
            body = old.read(item)
            if item.filename == "xl/workbook.xml":
                body = re.sub(r"<sheet [^>]*>", hide, body.decode("utf-8"))
                body = re.sub(r'<definedName name="_xlnm.Print_Area" localSheetId="[1-9]\d*"[^>]*>.*?</definedName>', "",
                              body).encode("utf-8")
            new.writestr(item.filename, body, zipfile.ZIP_DEFLATED)
    try:
        subprocess.run([office, f"-env:UserInstallation={(folder / 'profile').as_uri()}", "--headless",
                        "--convert-to", "pdf", "--outdir", str(folder), str(copy)],
                       capture_output=True, timeout=WAIT)
    except (OSError, subprocess.TimeoutExpired) as exc:
        return f"LibreOffice: {exc}"
    made = copy.with_suffix(".pdf")
    if not made.is_file():
        return "LibreOffice не створив файл"
    if made != fresh:
        os.replace(made, fresh)
    return ""


def make(book, set_aside, stamp):
    """Робить PDF з книги. Повертає (шлях, [зауваження]); PdfError, якщо не вийшло."""
    target, notes = target_of(book), []
    made_from = book.stat()
    folder = Path(tempfile.mkdtemp(prefix="auto_qc_")).resolve()
    try:
        fresh = folder / "report.pdf"
        reasons = []
        for way in (by_excel, by_libre):
            reason = way(book, fresh)
            if not reason and fresh.is_file() and fresh.read_bytes()[:5] == b"%PDF-":
                break
            reasons.append(reason or "файл не створено")
        else:
            raise PdfError("; ".join(reasons))
        to_a4(fresh)
        if way is by_libre:
            notes.append(f"УВАГА, PDF зроблено в LibreOffice ({reasons[0]}): перевірте вигляд сторінок")
        part = target.with_name(target.name + ".part")
        try:
            shutil.copyfile(fresh, part)
            os.utime(part, (made_from.st_atime, made_from.st_mtime))
            if target.exists():
                set_aside(target, stamp)
            os.replace(part, target)
        except PermissionError:
            raise PdfError(f"немає доступу до {target.name}. Закрийте його в програмі перегляду")
        finally:
            part.unlink(missing_ok=True)
    finally:
        shutil.rmtree(folder, ignore_errors=True)
    if book.with_name("~$" + book.name).exists():
        notes.append("УВАГА, дейлік зараз відкритий в Excel: у PDF лише те, що вже збережено")
    return target, notes


def update(book, set_aside, stamp):
    """[рядки для звіту]: PDF, якщо його немає або Excel відтоді змінився."""
    if not is_old(book):
        return [f"PDF уже актуальний: {target_of(book)}"]
    old = target_of(book).is_file()
    try:
        target, notes = make(book, set_aside, stamp)
        return [f"PDF: {target}", *notes]
    except (PdfError, OSError, zipfile.BadZipFile) as exc:
        return [f"ПОМИЛКА, PDF не {'оновлено, поруч лежить попередній' if old else 'створено'}: {exc}",
                "Дейлік в Excel готовий. PDF можна зробити вручну: вкладка «Дейлік», Файл, Експорт"]


def refresh(folder, set_aside, day=None):
    """Оновлює PDF після ручних правок. day: лише ця дата, інакше всі застарілі й найновіший дейлік."""
    books = sorted(p for p in folder.glob("20??-??-??/*.xlsx")
                   if not p.name.startswith("~$") and p.stem.endswith(p.parent.name.replace("-", "")))
    if day:
        chosen = [p for p in books if p.parent.name == day.isoformat()]
        if not chosen:
            return [f"немає дейліка за {day:%d.%m.%Y}"]
    else:
        chosen = [p for p in books if (target_of(p).is_file() or p == books[-1]) and is_old(p)]
        if not chosen:
            return ["Усі PDF відповідають своїм Excel" if books else f"немає дейліків у {folder}"]
    stamp, lines = f"{dt.datetime.now():%Y%m%d_%H%M%S}", []
    for book in chosen:
        print(f"  роблю PDF: {book.name}")
        lines += update(book, set_aside, stamp)
    return lines
