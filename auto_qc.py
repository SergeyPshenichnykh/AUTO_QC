# -*- coding: utf-8 -*-
"""AUTO_QC: копіювання польових даних з FTPS-сервера на ПК за вказану дату,
за діапазон дат або за всі дати, за які є дані.

Сервер використовується ЛИШЕ ДЛЯ ЧИТАННЯ: програма фізично не може надіслати
команду, якої немає в READ_ONLY_COMMANDS (запис, видалення, перейменування,
створення папок туди не входять).

Потрібен Python 3.9+; додаткові бібліотеки не потрібні.
"""
import csv
import ctypes
import datetime as dt
import filecmp
import ftplib
import getpass
import html
import hashlib
import json
import os
import re
import shutil
import socket
import ssl
import subprocess
import sys
import time
import zipfile
from collections import Counter
from pathlib import Path
from xml.etree import ElementTree

import alternates
import daily
import maps
import mesa
import nodes
import topo
import xlsx

BASE = Path(__file__).resolve().parent
CONFIG_FILE = BASE / "config.json"       # підключення
SOURCES_FILE = BASE / "sources.json"     # які папки сервера куди копіювати
REPORTS = BASE / "Logs"                    # звіти про роботу програми, по папці на дату
MAPS = BASE.parent / "04_Maps"            # підкладка і карти, по папці на дату
TRASH = BASE / "Temp_Deleted"            # замінені файли, по папці на день перенесення
KEEP_DAYS = 10                           # стільки днів вони там зберігаються
KEEP_XPS = 5                             # стільки останніх днів з файлами X лишаються завжди
ASK_ABOVE = 20 * 1024 ** 3               # більший обсяг копіюється лише після згоди
MIN_FREE = 3 * 1024 ** 3                 # якщо місця менше, запуск за кількома датами зупиняється
LIST_MINUTES = 30                        # стільки хвилин такий запуск не перечитує папки сервера
RECONNECT_MINUTES = (1, 5, 10)           # паузи перед новими спробами, коли сервер недоступний
DEFAULTS = {
    "host": "ftp.example.com",
    "port": 21,
    "user": "user",
    "tls_mode": "auto",          # auto / explicit / implicit
    "cert_sha256": "",           # заповнюється, якщо ви підтвердили сертифікат
}

READ_ONLY_COMMANDS = {
    "USER", "PASS", "AUTH", "PBSZ", "PROT", "TYPE", "PASV", "EPSV",
    "CWD", "PWD", "MLSD", "LIST", "RETR", "NOOP", "QUIT",
}
MAX_DEPTH = 20
RETRIES = 3
NETWORK_ERRORS = (OSError, EOFError, ftplib.Error)


class UserError(Exception):
    """Помилка з готовим поясненням для користувача."""


# ---------------------------------------------------------------- пароль

class Credential(ctypes.Structure):
    """Структура CREDENTIALW з Windows API."""
    _fields_ = [
        ("Flags", ctypes.c_uint32), ("Type", ctypes.c_uint32),
        ("TargetName", ctypes.c_wchar_p), ("Comment", ctypes.c_wchar_p),
        ("LastWritten", ctypes.c_uint32 * 2),
        ("CredentialBlobSize", ctypes.c_uint32),
        ("CredentialBlob", ctypes.c_void_p),
        ("Persist", ctypes.c_uint32), ("AttributeCount", ctypes.c_uint32),
        ("Attributes", ctypes.c_void_p),
        ("TargetAlias", ctypes.c_wchar_p), ("UserName", ctypes.c_wchar_p),
    ]


CRED_GENERIC, CRED_PERSIST_LOCAL_MACHINE = 1, 2


def credential_api():
    """Диспетчер облікових даних Windows; None на інших системах."""
    if sys.platform != "win32":
        return None
    api = ctypes.WinDLL("advapi32", use_last_error=True)
    api.CredReadW.argtypes = [ctypes.c_wchar_p, ctypes.c_uint32, ctypes.c_uint32,
                              ctypes.POINTER(ctypes.POINTER(Credential))]
    api.CredReadW.restype = ctypes.c_int
    api.CredWriteW.argtypes = [ctypes.POINTER(Credential), ctypes.c_uint32]
    api.CredWriteW.restype = ctypes.c_int
    api.CredFree.argtypes = [ctypes.c_void_p]
    api.CredFree.restype = None
    return api


def credential_name(cfg):
    return f"AUTO_QC:{cfg['user']}@{cfg['host']}:{cfg['port']}"


def load_password(cfg):
    api = credential_api()
    found = ctypes.POINTER(Credential)()
    if not api or not api.CredReadW(credential_name(cfg), CRED_GENERIC, 0,
                                    ctypes.byref(found)):
        return None
    try:
        item = found.contents
        raw = ctypes.string_at(item.CredentialBlob, item.CredentialBlobSize)
        return raw.decode("utf-16-le") or None
    finally:
        api.CredFree(found)


def store_password(cfg, password):
    """Повертає True, якщо Windows зберегла пароль."""
    api = credential_api()
    if not api:
        return False
    raw = password.encode("utf-16-le")
    blob = ctypes.create_string_buffer(raw, len(raw))
    item = Credential(Type=CRED_GENERIC, TargetName=credential_name(cfg),
                      CredentialBlobSize=len(raw),
                      CredentialBlob=ctypes.cast(blob, ctypes.c_void_p),
                      Persist=CRED_PERSIST_LOCAL_MACHINE, UserName=cfg["user"])
    return bool(api.CredWriteW(ctypes.byref(item), 0))


# ---------------------------------------------------------------- FTPS

class ReadOnlyFTPS(ftplib.FTP_TLS):
    """FTPS-клієнт, який пропускає лише команди читання."""

    def __init__(self, implicit, context, pin):
        # latin-1 передає байти імен без змін; для показу їх декодує show()
        super().__init__(context=context, timeout=30, encoding="latin-1")
        self.implicit = implicit
        self.pin = pin

    def putcmd(self, line):
        command = line.split(" ", 1)[0].upper()
        if command not in READ_ONLY_COMMANDS:
            raise PermissionError(f"Команду {command} заборонено: лише читання")
        super().putcmd(line)

    def connect(self, host, port):
        self.host, self.port = host, port
        self.sock = socket.create_connection((host, port), self.timeout)
        self.af = self.sock.family
        if self.implicit:
            self.sock = self.context.wrap_socket(self.sock, server_hostname=host)
        self.file = self.sock.makefile("r", encoding=self.encoding)
        self.welcome = self.getresp()
        if not self.implicit:
            self.auth()
        return self.welcome

    def fingerprint(self, sock=None):
        cert = (sock or self.sock).getpeercert(binary_form=True)
        return hashlib.sha256(cert).hexdigest() if cert else ""

    def ntransfercmd(self, cmd, rest=None):
        conn, size = ftplib.FTP.ntransfercmd(self, cmd, rest)
        try:
            # Багато серверів вимагають ту саму TLS-сесію для каналу даних
            conn = self.context.wrap_socket(
                conn, server_hostname=self.host, session=self.sock.session)
            if self.pin and self.fingerprint(conn) != self.pin:
                raise ssl.SSLError("інший сертифікат у каналі даних")
        except BaseException:
            conn.close()
            raise
        return conn, size

    def read(self, cmd, sink):
        """Виконує команду читання й передає отримані байти у sink."""
        with self.transfercmd(cmd) as conn:
            while chunk := conn.recv(262144):
                sink(chunk)
        self.voidresp()


def make_context(verify):
    context = ssl.create_default_context()
    # TLS 1.2: надійне повторне використання сесії в каналі даних
    context.maximum_version = ssl.TLSVersion.TLSv1_2
    if not verify:
        context.check_hostname = False
        context.verify_mode = ssl.CERT_NONE
    return context


class Server:
    def __init__(self, cfg):
        self.cfg = cfg
        self.password = None
        self.ftp = None
        self.use_mlsd = True
        self.keep_lists = False          # запуск за кількома датами: не перечитувати папки щоразу
        self.lists = {}

    def _open(self, implicit, verify):
        pin = "" if verify else self.cfg["cert_sha256"]
        ftp = ReadOnlyFTPS(implicit, make_context(verify), pin)
        try:
            ftp.connect(self.cfg["host"], int(self.cfg["port"]))
        except BaseException:
            ftp.close()
            raise
        return ftp

    def _secure(self, implicit):
        """Захищене з'єднання з перевіреним або підтвердженим сертифікатом."""
        if not self.cfg["cert_sha256"]:
            try:
                return self._open(implicit, verify=True)
            except ssl.SSLCertVerificationError as exc:
                reason = exc.verify_message
        ftp = self._open(implicit, verify=False)
        found = ftp.fingerprint()
        known = self.cfg["cert_sha256"]
        if known and found == known:
            return ftp
        try:
            if known:
                raise UserError(
                    "УВАГА: сертифікат сервера змінився. Пароль не надіслано.\n"
                    f"  був:  {known}\n  став: {found}\n"
                    "Уточніть в адміністратора. Якщо зміна справжня, зітріть "
                    "значення cert_sha256 у config.json.")
            print("\nWindows не може підтвердити сертифікат сервера "
                  f"({reason}).\nВідбиток SHA-256:\n  {found}")
            print("Звірте його з адміністратором сервера. "
                  "Пароль ще не надіслано.")
            if not yes("Довіряти цьому сертифікату надалі?"):
                raise UserError("Підключення скасовано.")
        except UserError:
            ftp.close()
            raise
        self.cfg["cert_sha256"] = ftp.pin = found
        save_config(self.cfg)
        return ftp

    def connect(self, ask_again=False):
        self.close()
        mode = self.cfg["tls_mode"]
        attempts = {"explicit": [False], "implicit": [True]}.get(mode, [False, True])
        errors = []
        for implicit in attempts:
            try:
                ftp = self._secure(implicit)
                break
            except NETWORK_ERRORS as exc:
                errors.append(f"{'implicit' if implicit else 'explicit'}: {exc}")
        else:
            raise UserError("Не вдалося встановити захищене з'єднання:\n  "
                            + "\n  ".join(errors))
        self.cfg["tls_mode"] = "implicit" if ftp.implicit else "explicit"
        typed = False
        if self.password is None and not ask_again:
            # пароль з config.json має перевагу над сховищем Windows
            self.password = str(self.cfg.get("pass") or "") or load_password(self.cfg)
            saved = self.password is not None
        else:
            saved = False
        if self.password is None:
            if UNATTENDED:
                ftp.close()
                raise UserError("Сервер не прийняв пароль. Запустіть програму ще раз і введіть його.")
            typed = True
            self.password = getpass.getpass(
                f"Пароль для {self.cfg['user']} (символи не показуються): ")
        try:
            ftp.login(self.cfg["user"], self.password, secure=False)
            ftp.prot_p()
            ftp.voidcmd("TYPE I")
        except ftplib.error_perm as exc:
            ftp.close()
            self.password = None
            if saved and self.cfg.get("pass"):
                raise UserError("Сервер не прийняв пароль із config.json (поле pass): "
                                + show(str(exc)))
            if saved:
                print(f"Збережений пароль не підійшов: {show(str(exc))}")
                self.connect(ask_again=True)
                return
            raise UserError(f"Сервер відмовив у вході: {show(str(exc))}")
        except BaseException:
            ftp.close()
            raise
        self.ftp = ftp
        if typed and yes("Запам'ятати пароль у сховищі Windows на цьому ПК?"):
            print("Пароль збережено." if store_password(self.cfg, self.password)
                  else "Windows не зберегла пароль. Його треба буде вводити щоразу.")

    def close(self):
        if self.ftp:
            try:
                self.ftp.quit()
            except NETWORK_ERRORS:
                self.ftp.close()
            self.ftp = None

    def retry(self, action):
        """Повторює дію з новим підключенням, якщо зв'язок обірвався."""
        for attempt in range(1, RETRIES + 1):
            try:
                if self.ftp is None:
                    self.connect()
                return action()
            except ftplib.error_perm:
                raise                      # відмова сервера, повтор не допоможе
            except NETWORK_ERRORS:
                if self.ftp:
                    self.ftp.close()
                    self.ftp = None
                if attempt == RETRIES:
                    raise

    def list_dir(self, path):
        def run():
            self.ftp.cwd(path)
            raw = bytearray()
            if self.use_mlsd:
                try:
                    self.ftp.read("MLSD", raw.extend)
                    return parse_mlsd(raw.decode("latin-1"))
                except ftplib.error_perm as exc:
                    if str(exc)[:3] not in ("500", "501", "502", "504"):
                        raise
                    self.use_mlsd = False
            self.ftp.read("LIST", raw.extend)
            return parse_list(raw.decode("latin-1"))
        return self.retry(run)

    def walk(self, root):
        """(files, problems) для всього дерева; за потреби з нещодавно прочитаного списку."""
        made, files, problems = self.lists.get(root, (None, [], []))
        if not self.keep_lists or made is None or time.monotonic() - made > LIST_MINUTES * 60:
            files, problems = self.read_tree(root)
            self.lists[root] = time.monotonic(), files, problems
        return [dict(f) for f in files], list(problems)

    def read_tree(self, root):
        files, problems = [], []
        stack = [(root, 0)]
        folders = 0
        while stack:
            path, depth = stack.pop()
            try:
                entries = self.list_dir(path)
            except NETWORK_ERRORS as exc:
                if path == root:
                    raise UserError(f"Не вдалося відкрити {show(root)}: {show(str(exc))}")
                problems.append((path, str(exc)))
                continue
            folders += 1
            for kind, name, size, modified in entries:
                if kind == "dir" and name.startswith("@"):
                    continue             # службові папки NAS: кошик, знімки
                full = path.rstrip("/") + "/" + name
                if kind == "file":
                    files.append({"path": full, "size": size, "modified": modified})
                elif kind == "dir" and depth < MAX_DEPTH:
                    stack.append((full, depth + 1))
                else:
                    problems.append((full, "пропущено (посилання, невідомий тип "
                                           "або завелика вкладеність)"))
            print(f"\r  папок: {folders}, файлів: {len(files)}   ", end="", flush=True)
        print()
        files.sort(key=lambda f: f["path"])
        return files, problems

    def download(self, item, target):
        """Копіює файл через .part і звіряє розмір."""
        part = target.with_name(target.name + ".part")

        def run():
            with open(part, "wb") as out:
                self.ftp.read("RETR " + item["path"], out.write)
            got = part.stat().st_size
            if item["size"] is not None and got != item["size"]:
                raise EOFError(f"отримано {got} байт замість {item['size']}")
        try:
            self.retry(run)
            os.replace(part, target)
        finally:
            part.unlink(missing_ok=True)
        if item["modified"]:
            stamp = item["modified"].timestamp()
            os.utime(target, (stamp, stamp))


# ---------------------------------------------------------------- розбір списків

def parse_mlsd(text):
    entries = []
    for line in text.split("\n"):
        facts, sep, name = line.rstrip("\r").partition(" ")
        if not sep or not name:
            continue
        fact = {k.lower(): v for k, _, v in
                (part.partition("=") for part in facts.split(";") if part)}
        kind = fact.get("type", "").lower()
        if kind in ("cdir", "pdir") or name in (".", ".."):
            continue
        modified = None
        try:
            modified = dt.datetime.strptime(
                fact.get("modify", "")[:14], "%Y%m%d%H%M%S"
            ).replace(tzinfo=dt.timezone.utc)
        except ValueError:
            pass
        size = int(fact["size"]) if fact.get("size", "").isdigit() else None
        entries.append((kind, name, size, modified))
    return entries


UNIX_LINE = re.compile(
    r"^([-dl])\S{9,}\s+\d+\s+\S+\s+\S+\s+(\d+)\s+\S+\s+\d+\s+[\d:]+ (.+)$")
DOS_LINE = re.compile(
    r"^\d\d-\d\d-\d{2,4}\s+\d\d:\d\d(?:[AP]M)?\s+(<DIR>|\d+)\s+(.+)$", re.I)


def parse_list(text):
    """Запасний варіант для серверів без MLSD (час зміни не визначається)."""
    entries = []
    for line in text.split("\n"):
        line = line.rstrip("\r")
        if not line or line.startswith("total "):
            continue
        if m := UNIX_LINE.match(line):
            kind = {"d": "dir", "-": "file", "l": "link"}[m[1]]
            name, size = m[3], int(m[2])
        elif m := DOS_LINE.match(line):
            kind = "dir" if m[1].upper() == "<DIR>" else "file"
            name, size = m[2], int(m[1]) if m[1].isdigit() else None
        else:
            raise ftplib.error_proto("незрозумілий рядок списку: " + line)
        if name not in (".", ".."):
            entries.append((kind, name, size, None))
    return entries


# ---------------------------------------------------------------- допоміжне

def show(wire):
    """Ім'я з сервера у читабельному вигляді (UTF-8 або Windows-1251)."""
    try:
        raw = wire.encode("latin-1")
    except UnicodeEncodeError:
        return wire
    try:
        return raw.decode("utf-8")
    except UnicodeDecodeError:
        return raw.decode("cp1251", "replace")


UNATTENDED = False                       # запуск за кількома датами: запитань не ставимо
COLORS = False                           # чи вміє вікно програми показувати кольори
LOG = []      # рядки, які потраплять у звіт


def is_critical(line):
    """Рядок звіту, який у вікні та в .html показуємо жирним червоним."""
    return bool(re.match(r"\s*(КРИТИЧН|ПОМИЛКА|НЕ СКОПІЙОВАНО|\[НЕМАЄ\]|\[ПОМИЛКА\]"
                         r"|(П[ПЗ]: )?НЕМАЄ )", line)
                or re.search(r": КРИТИЧНИХ ПОМИЛОК \d", line))


def colors_on():
    """Вмикає кольори у вікні Windows; якщо не вдалося, текст лишається звичайним."""
    if not sys.stdout.isatty():
        return False
    if os.name != "nt":
        return True
    try:
        kernel = ctypes.WinDLL("kernel32")
        kernel.GetStdHandle.restype = ctypes.c_void_p
        window, mode = ctypes.c_void_p(kernel.GetStdHandle(-11)), ctypes.c_ulong()
        return bool(kernel.GetConsoleMode(window, ctypes.byref(mode))
                    and kernel.SetConsoleMode(window, mode.value | 0x0004))
    except (OSError, AttributeError):
        return False


def show_lines(text):
    """Друкує у вікно; критичні рядки жирним червоним, якщо вікно це вміє."""
    for line in str(text).split("\n"):
        print(f"\x1b[1;91m{line}\x1b[0m" if COLORS and is_critical(line) else line)


def say(text=""):
    show_lines(text)
    LOG.extend(str(text).split("\n"))


def yes(question):
    if UNATTENDED:
        say(f"  Запитання без відповіді, вважаємо «ні»: {question}")
        return False
    return input(f"{question} [т/н]: ").strip().lower() in ("т", "так", "y", "yes")


def human(size):
    size = float(size or 0)
    for unit in ("Б", "КБ", "МБ", "ГБ"):
        if size < 1024:
            return f"{size:.0f} {unit}" if unit == "Б" else f"{size:.1f} {unit}"
        size /= 1024
    return f"{size:.1f} ТБ"


def parse_date(text):
    for fmt in ("%d.%m.%Y", "%Y-%m-%d", "%d.%m.%y"):
        try:
            return dt.datetime.strptime(text.strip(), fmt).date()
        except ValueError:
            pass
    return None


# допуски ТЗ: ПЗ ± уздовж і ± упоперек лінії ПЗ, ПП: радіус, метри;
# node_radius: найбільша відстань ноди за GPS від точки топографів;
# active_cover: ПЗ можна відпрацювати, якщо ноди є на стількох % ПП його розстановки;
# battery_low: заряд ноди, %, з якого й нижче батарея розряджена
LIMITS = {"source_box": [20, 180], "receiver_radius": 30, "node_radius": 30, "active_cover": 98.5,
          "battery_low": 25}

MONTHS = [                               # початки назв: укр. | рос. | англ.
    "січ|янв|jan", "лют|фев|feb", "бер|мар|mar", "кві|апр|apr", "тра|май|мая|may",
    "чер|июн|jun", "лип|июл|jul", "сер|авг|aug", "вер|сен|sep", "жов|окт|oct",
    "лис|ноя|nov", "гру|дек|dec"]


def date_forms(y, yy, m, d, m1, d1, month, short):
    """Відомі написання дати; m1 і d1 можуть бути без нуля попереду.

    short додає написання без року: 17.12, 17 грудня, December_17.
    """
    s = r"[-_., ]{1,2}"
    word = rf"(?:{month})[^\W\d_]*"
    start, end = r"(?<!\d)(?<!\d[-_.,])(?<![vV])", r"(?!\d)"
    full = [
        rf"(?<!\d){y}{m}{d}{end}",                       # 20261217
        rf"(?<!\d){y}{s}{m1}{s}{d1}{end}",               # 2026-12-17, 2026_12_17
        rf"(?<!\d){d}{m}{y}{end}",                       # 17122026
        rf"(?<!\d){d1}{s}{m1}{s}(?:{y}|{yy}){end}",      # 17.12.2026, 17_12_26, 1.12.26
        rf"(?<!\d)(?:{d}{m}{yy}|{yy}{m}{d}){end}",       # 171226, 261217
    ]
    brief = [
        rf"{start}{d}[-_.]{m}(?![-_.]?\d)",              # 17.12, 17_12
        rf"(?<!\d){d1}[-_. ]*{word}",                    # 17 грудня, 17_December, 17dec
        rf"(?<![^\W\d_]){word}[-_. ]*{d1}{end}",         # December_17
        rf"(?<![^\W\d_]){word}[^/]*/{d1}(?![\d.])",     # 01_December/17
    ]
    return re.compile("|".join(full + brief if short else full), re.I)


def date_pattern(day, short=True):
    y, yy, m, d = day.strftime("%Y %y %m %d").split()
    return date_forms(y, yy, m, d, f"0?{day.month}", f"0?{day.day}",
                      MONTHS[day.month - 1], short)


def any_date(day, short=True):
    """Будь-яка дата; короткий рік: поточний або попередній."""
    m, d = r"(?:0[1-9]|1[0-2])", r"(?:0[1-9]|[12]\d|3[01])"
    return date_forms(r"20\d\d", f"(?:{day:%y}|{(day.year - 1) % 100:02d})", m, d,
                      r"(?:0?[1-9]|1[0-2])", r"(?:0?[1-9]|[12]\d|3[01])", "|".join(MONTHS), short)


def date_matcher(day):
    """Чи належить шлях до дати day.

    Вирішує повна дата папки; якщо її немає, повна дата в назві файлу;
    коротка дата (18_12) враховується, лише коли повних немає.
    """
    dated, full, brief = any_date(day, False), date_pattern(day, False), date_pattern(day)

    def matches(name):
        folder = name.rpartition("/")[0]
        for part in (folder, name):
            if dated.search(part):
                return bool(full.search(part))
        return bool(brief.search(name))
    return matches


# «01_December» - це номер папки місяця, а не перше грудня
MONTH_FOLDER = re.compile(rf"(?:(?<=/)|^)(?:0\d|1[0-2])[-_. ]+(?=(?:{'|'.join(MONTHS)})[^\W\d_]*/)",
                          re.I)


def date_name(root, path):
    """Шлях для пошуку дати, без номерів папок місяців."""
    return MONTH_FOLDER.sub("", show(relative_to(root, path)))


def modified_on(item, day):
    return bool(item["modified"]) and item["modified"].astimezone().date() == day


def local_path(root, relative):
    """Безпечний для Windows шлях усередині root."""
    parts = []
    for part in show(relative).split("/"):
        part = re.sub(r'[<>:"\\|?*\x00-\x1f]', "_", part).rstrip(". ")
        if re.fullmatch(r"(con|prn|aux|nul|com\d|lpt\d)(\..*)?", part, re.I):
            part = "_" + part
        if part:
            parts.append(part)
    return root.joinpath(*(parts or ["_"]))


def relative_to(root, path):
    return path[len(root.rstrip("/")) + 1:]


def extension(path):
    return os.path.splitext(show(path))[1].lower() or "(без розширення)"


def write_csv(path, header, rows):
    with open(path, "w", newline="", encoding="utf-8-sig") as f:
        writer = csv.writer(f, delimiter=";")
        writer.writerow(header)
        writer.writerows(rows)


def load_config():
    cfg = dict(DEFAULTS)
    if CONFIG_FILE.exists():
        try:
            cfg.update(json.loads(CONFIG_FILE.read_text(encoding="utf-8-sig")))
        except ValueError as exc:
            raise UserError(
                f"Помилка у файлі config.json: {exc}\nТекст має бути в лапках, "
                "а після кожного рядка, крім останнього, потрібна кома.")
    return cfg


def save_config(cfg):
    CONFIG_FILE.write_text(
        json.dumps(cfg, ensure_ascii=False, indent=2), encoding="utf-8")


# ---------------------------------------------------------------- тимчасова папка

def set_aside(path, stamp):
    """Переносить файл або папку в TRASH замість видалення."""
    try:
        inside = path.relative_to(BASE.parent)
    except ValueError:                       # папка даних поза AUTO_QC
        inside = Path(*path.parts[1:])
    target = TRASH / dt.date.today().isoformat() / stamp / inside
    target.parent.mkdir(parents=True, exist_ok=True)
    if target.exists():
        raise OSError(f"у тимчасовій папці вже є {target}")
    shutil.move(str(path), str(target))
    say(f"  перенесено в {TRASH.name}: {inside}")


def clean_trash():
    """Видаляє лише з TRASH і лише те, що перенесено понад KEEP_DAYS днів тому.

    Відлік іде від дати в назві папки, тобто від дня перенесення.
    """
    if TRASH.is_symlink() or not TRASH.is_dir():
        return
    for folder in sorted(TRASH.iterdir()):
        try:
            moved = dt.datetime.strptime(folder.name, "%Y-%m-%d").date()
        except ValueError:
            continue                         # не наша папка, не чіпаємо
        if (dt.date.today() - moved).days <= KEEP_DAYS or folder.is_symlink() or not folder.is_dir():
            continue
        names = [str(f.relative_to(folder)) for f in folder.rglob("*") if f.is_file()]
        try:
            shutil.rmtree(folder)
        except OSError as exc:
            say(f"  не вдалося очистити {folder}: {exc}")
            continue
        say(f"  очищено {TRASH.name}\\{folder.name}: файлів {len(names)}, "
            f"перенесені понад {KEEP_DAYS} днів тому")
        LOG.extend(f"    {name}" for name in names)


def clean_xps(source):
    """Видаляє файли X, створені програмою понад KEEP_DAYS днів тому.

    Останні KEEP_XPS днів, за які є такі файли, лишаються завжди. Своїм вважається
    лише файл, поруч з архівом якого лежить розпакований проєкт з тією самою назвою:
    його можна створити знову. Решта файлів, зокрема ручні експорти, не чіпаються.
    """
    days = {}
    for folder in source["sps"].glob("20??-??-??"):
        for unpacked in (source["out"] / folder.name).rglob("*_unpacked"):
            archive = unpacked.with_name(unpacked.name[:-len("_unpacked")])
            if not archive.is_file():
                continue
            made = folder / archive.relative_to(source["out"] / folder.name).with_suffix("")
            for project in unpacked.rglob("*.mesa"):
                path = made / f"{project.stem}.xps"
                if path.is_file() and not path.is_symlink():
                    days.setdefault(folder.name, set()).add(path)
    now = dt.datetime.now().timestamp()
    for day in sorted(days, reverse=True)[KEEP_XPS:]:
        for path in sorted(days[day]):
            try:
                if now - path.stat().st_mtime <= KEEP_DAYS * 86400:
                    continue
                size = path.stat().st_size
                path.unlink()
                say(f"  видалено файл X ({human(size)}): {path.relative_to(source['sps'])}")
            except OSError as exc:
                say(f"  не вдалося видалити {path}: {exc}")


# ---------------------------------------------------------------- архіви та SPS

ARCHIVES = {".zip", ".7z", ".rar"}
SPS_FILE = re.compile(r"\.(sps|rps|xps|[srx]\d\d)$", re.I)


def unzip(archive, folder):
    with zipfile.ZipFile(archive) as z:
        items = [i for i in z.infolist() if not i.is_dir()]
        need, free = sum(i.file_size for i in items), shutil.disk_usage(folder).free
        if need > free:
            raise OSError(f"бракує місця на диску: треба {human(need)}, є {human(free)}")
        for item in items:
            name = item.filename
            if not item.flag_bits & 0x800:   # старі архіви: імена в кодуванні DOS
                try:
                    name = name.encode("cp437").decode("cp866")
                except UnicodeError:
                    pass
            target = local_path(folder, name.encode("utf-8").decode("latin-1"))
            if target.exists():
                raise OSError(f"в архіві два файли з однаковим ім'ям: {name}")
            target.parent.mkdir(parents=True, exist_ok=True)
            with z.open(item) as src, open(target, "wb") as out:
                shutil.copyfileobj(src, out, 1 << 20)
            try:
                stamp = dt.datetime(*item.date_time).timestamp()
                os.utime(target, (stamp, stamp))
            except (ValueError, OverflowError, OSError):
                pass                         # в архіві немає правильного часу


def extract_with_tool(archive, folder):
    """7z і rar: 7-Zip або WinRAR, якщо встановлені, інакше tar із Windows."""
    dirs = [os.environ.get(v, "") for v in ("ProgramW6432", "ProgramFiles", "ProgramFiles(x86)")]

    def find(name, sub):
        places = [shutil.which(name)] + [os.path.join(d, sub, name + ".exe") for d in dirs if d]
        return next((p for p in places if p and os.path.isfile(p)), None)

    if tool := find("7z", "7-Zip"):
        cmd = [tool, "x", "-y", "-p-", f"-o{folder}", str(archive)]
    elif archive.suffix.lower() == ".rar" and (tool := find("UnRAR", "WinRAR")):
        cmd = [tool, "x", "-y", "-p-", str(archive), str(folder) + os.sep]
    elif tool := shutil.which("tar"):
        cmd = [tool, "-xf", str(archive), "-C", str(folder)]
    else:
        raise OSError("немає програми для цього архіву, встановіть 7-Zip")
    done = subprocess.run(cmd, stdin=subprocess.DEVNULL, capture_output=True)
    if done.returncode:
        text = (done.stderr or done.stdout).decode("utf-8", "replace").strip()
        raise OSError(f"{os.path.basename(tool)}: {text[-300:]} (може допомогти 7-Zip)")


def unpack(archive, unchanged, stamp):
    """Розпаковує архів у папку поруч; сам архів не змінюється."""
    folder = archive.with_name(archive.name + "_unpacked")
    if folder.exists():
        if unchanged:
            return folder
        set_aside(folder, stamp)
    part = folder.with_name(f"{folder.name}.part_{stamp}")
    part.mkdir()
    try:
        (unzip if archive.suffix.lower() == ".zip" else extract_with_tool)(archive, part)
        os.replace(part, folder)
    except BaseException:
        shutil.rmtree(part, ignore_errors=True)
        raise
    return folder


def replace_file(fresh, target, stamp):
    """Ставить новий файл на місце старого; старий, якщо інший, іде в TRASH."""
    if target.exists():
        if filecmp.cmp(fresh, target, shallow=False):
            fresh.unlink()                   # щойно створена однакова копія
            return
        set_aside(target, stamp)
    target.parent.mkdir(parents=True, exist_ok=True)
    os.replace(fresh, target)


def ready_sps(archive, folder, target_folder, stamp):
    """Готові SPS з архіву, якщо в ньому немає проєкту."""
    count = 0
    for path in sorted(p for p in folder.rglob("*") if p.is_file() and SPS_FILE.search(p.name)):
        target = target_folder / path.relative_to(folder)
        target.parent.mkdir(parents=True, exist_ok=True)
        fresh = target.with_name(target.name + ".new")
        shutil.copy2(path, fresh)
        replace_file(fresh, target, stamp)
        count += 1
    return count


def agreed_sources(sps_root):
    """Погоджені ПЗ за межами допуску: найновіший файл SPS_за_межами_допусків*.sps."""
    found = sorted(sps_root.rglob("SPS_за_межами_допусків*.sps"), key=lambda p: p.stat().st_mtime)
    if not found:
        return set(), None
    return set(mesa.read_points(found[-1], "S")[0]), found[-1]


def control_receivers(folder):
    """Списки ПП, від яких іде контроль: {'живі': (точки, назва файлу), 'випавші': ...}."""
    result = {}
    for kind in ("живі", "випавші"):
        found = [p for p in folder.glob("*.rps") if kind in p.name.lower()] if folder else []
        if found:
            path = max(found, key=lambda p: p.stat().st_mtime)
            result[kind] = (mesa.read_points(path, "R")[0], path.name)
    return result


def load_control(result):
    """Читає основні списки ПП; якщо їх немає, про це має бути видно у звіті."""
    folder = result["source"]["control"]
    if not folder:
        return
    try:
        result["control"] = control_receivers(folder)
        missing = [k for k in ("живі", "випавші") if k not in result["control"]]
        problem = f"немає файлу .rps зі словом «{'» та «'.join(missing)}»" if missing else ""
        for kind, (points, name) in result["control"].items():
            fixed = result["source"]["counts"].get(kind)
            if fixed and len(points) != fixed:   # список змінився без рішення QC
                text = f"список «{kind}» {name}: ПП {len(points)}, а зафіксовано {fixed}"
                say(f"  УВАГА, {text}")
                result["critical"].append((1, text))
    except (OSError, ValueError, mesa.MesaError) as exc:
        problem = str(exc)
    if problem:
        say(f"  УВАГА, контроль ПП за списками неповний: {folder}: {problem}")
        result["critical"].append((0, f"списки ПП від QC: {problem}"))
        result["skipped"].append(f"ПП проти списків живих і випавших: {problem}")


def check_receivers(paths, control, result):
    """Активні ПП проєкту MESA проти основного списку живих і випавших."""
    if "живі" not in control:
        return
    live, name = control["живі"]
    active = mesa.read_points(paths["R"], "R")[0]
    dropped = control.get("випавші", ({}, ""))[0]
    if not active.keys() ^ live.keys():
        result["info"].append(f"активні ПП проєкту збігаються зі списком живих: {len(live)} ({name})")
    for text, numbers in (
            ("ПП є у списку живих, але в проєкті не активні", live.keys() - active.keys()),
            ("ПП активні в проєкті, але їх немає у списку живих", active.keys() - live.keys())):
        if numbers:
            rows = [(text, mesa.label(n), "у списку випавших" if n in dropped else "")
                    for n in sorted(numbers)]
            shown = ", ".join(r[1] for r in rows[:10])
            more = f" та ще {len(rows) - 10}, повний список у CSV" if len(rows) > 10 else ""
            result["remarks"].append(f"{text}: {len(rows)}. {shown}{more}")
            result["table"] += rows


def earlier_sps(sps_root, day):
    """S і R попереднього проєкту: (дата, {тип: шлях}) або None."""
    for folder in sorted(sps_root.glob("20??-??-??"), reverse=True):
        if folder.name >= day.isoformat():
            continue
        for path in sorted(folder.glob("*/*.sps")):
            if path.with_suffix(".rps").exists():
                return folder.name, {"S": path, "R": path.with_suffix(".rps")}
    return None


def check_project(paths, whole, day, result):
    """Звірка SPS проєкту з ідеальними; результат іде в блок підрозділу."""
    source = result["source"]
    if not source["ideal"]:
        return
    print("  звіряю з ідеальними S/R/X (до хвилини)...")
    agreed, agreed_file = agreed_sources(source["sps"])
    notes, info, table, result["out"], critical = mesa.check(
        paths, whole, source["ideal"], agreed, source["limits"])
    result["critical"] += [(1, text) for text in critical]
    if agreed_file:
        info.append(f"список погоджених ПЗ: {agreed_file.relative_to(source['sps'])}")
    else:
        result["critical"].append((0, "немає списку погоджених ПЗ (SPS_за_межами_допусків*.sps)"))
    if before := earlier_sps(source["sps"], day):
        changed = mesa.changes(paths, before[1])
        if not any(numbers for _, numbers in changed):
            info.append(f"проти проєкту за {before[0]} активних точок не прибрано й не додано")
        for text, numbers in changed:
            if numbers:
                shown = ", ".join(map(mesa.label, numbers[:10]))
                more = f" та ще {len(numbers) - 10}, повний список у CSV" if len(numbers) > 10 else ""
                info.append(f"проти проєкту за {before[0]} {text}: {len(numbers)}. {shown}{more}")
                table += [(f"{text} проти {before[0]}", mesa.label(n), "") for n in numbers]
    else:
        info.append("прибрані точки ще немає з чим порівняти: немає SPS за попередні дні")
    result["remarks"] += notes
    result["info"] += info
    result["table"] += table
    differ = len(result["remarks"])
    check_receivers(paths, result["control"], result)
    result["done"] = True
    say(f"  звірено з ідеальними, зауважень: {len(notes) + len(result['remarks']) - differ}"
        + (f", критичних помилок нумерації: {len(critical)}" if critical else ""))


def export_project(project, folder, day, stamp, result):
    """Створює S/R/X з проєкту так, як це робить експорт MESA, і звіряє їх."""
    fresh = folder / f"_new_{stamp}"
    try:
        made, whole, info, problem = mesa.export(project, fresh)
        paths = {}
        for kind, path in made.items():
            paths[kind] = folder / path.name
            replace_file(path, paths[kind], stamp)
    finally:
        shutil.rmtree(fresh, ignore_errors=True)      # лише власна тимчасова папка
    for old in folder.glob(f"{project.stem}_auto.?01"):
        set_aside(old, stamp)                # файли попередньої версії програми
    say(f"    {', '.join(p.name for p in paths.values())}: {info}")
    if problem:
        result["critical"].append((1, f"файл X (.xps) не створено: {problem}"))
        result["skipped"].append("відстріл: немає файлу X")
    result.update(paths=paths, whole=whole, project=project)
    check_project(paths, whole, day, result)


def earlier_topo(root, day):
    """Попередні дані топозагону на ПК: (дата, папка) або None."""
    for folder in sorted(root.glob("20??-??-??"), reverse=True):
        try:
            date = dt.date.fromisoformat(folder.name)
        except ValueError:
            continue
        if date < day and ("RPs", "all") in topo.find_files(folder)[0]:
            return date, folder
    return None


def topo_copy(project, staked, day, stamp):
    """Копія проєкту MESA, у якій топодані внесено через альтернативні координати."""
    source, original = project["source"], project["project"]
    if not source["topo_copy"]:
        return
    if not original or not staked:
        say("\nКОПІЯ ПРОЄКТУ MESA З ТОПОДАНИМИ")
        say("  ПОМИЛКА, не створено: " + ("немає придатних файлів RPs_ALL і SPs_ALL топозагону" if original
                                 else no_project(project)))
        return
    folder = source["topo_copy"] / day.isoformat() / f"{original.stem}_TOPO"
    fresh = folder.with_name(f"{folder.name}.part_{stamp}")
    say("\nКОПІЯ ПРОЄКТУ MESA З ТОПОДАНИМИ")
    try:
        mark = alternates.fingerprint(original, staked)
        if alternates.is_current(folder, mark):
            say(f"  проєкт і топодані не змінилися, копія вже є: {folder}")
            return
        folder.parent.mkdir(parents=True, exist_ok=True)
        notes = alternates.create(original, staked, fresh, f"{day:%d%m%Y}", mark)
        if folder.exists():
            set_aside(folder, stamp)
        os.replace(fresh, folder)
        for note in notes:
            say(f"  {note}")
        say(f"  Папка: {folder}")
    except (OSError, ValueError, OverflowError, mesa.MesaError) as exc:
        say(f"  ПОМИЛКА, копію не створено: {exc}")
        project["critical"].append((1, f"копію проєкту MESA з топоданими не створено: {exc}"))
    finally:
        shutil.rmtree(fresh, ignore_errors=True)      # лише власна недороблена папка


def own_block(name):
    """Порожній блок журналу, який не належить жодній папці сервера."""
    return {"source": {"name": name, "ideal": None, "check": "topo", "sps": None},
            "chosen": [], "error": "", "problems": [], "remarks": [], "info": [], "table": [],
            "done": False, "skipped": [], "broken": [], "critical": []}


def not_checked(result, reason, rank=None):
    """Причина, через яку дані всього джерела не перевірено або перевірено не за всіма файлами.

    rank: 0 - немає файлу, 1 - інша критична помилка, None - критичну помилку вже записано.
    """
    result["skipped"].append(reason)
    result["broken"].append(reason)
    if rank is not None:
        result["critical"].append((rank, reason))


def no_project(project):
    """Чому немає з чим звіряти: проєкту MESA за дату не отримано."""
    return project["broken"][0] if project["broken"] else "SPS з проєкту MESA не отримано"


def remove_block(rows, name, no_bias):
    """Окремий блок журналу: випавші ПП, які треба прибрати з постплота топозагону."""
    block = own_block("ВИДАЛИТИ З ПОСТПЛОТА ТОПОЗАГОНУ: випавші ПП")
    title = "ПП випав з проєкту, видалити з бази постплота"
    for line, point, _, _, _, _, files, _, _, note, _ in rows[1:]:
        detail = f"є в {files}" + ("" if no_bias else f"; у Bias: {note}")
        block["remarks"].append(f"{line}/{point}: {detail}")
        block["table"].append((title, f"{line}/{point}", detail))
    if rows:
        block["info"].append(f"усього ПП на видалення: {len(rows) - 1}, навіть якщо їх уже розбито. "
                             f"Список випавших: {name}")
    return block


def disputed_block(lost, live):
    """Окремий блок журналу: у Bias ПП випали, а в основному списку живі."""
    block = own_block("ДЛЯ УТОЧНЕННЯ: ПП випавші в Bias, але живі у списку QC")
    title = "ПП випавший у Bias, але живий у списку QC"
    groups, sheets = {}, Counter()
    for number, sheet, reason, date, staked in lost:
        if number not in live:
            continue
        sheets[sheet] += 1
        groups.setdefault((sheet, reason.lower()), (reason, []))[1].append(mesa.label(number))
        block["table"].append((title, mesa.label(number), f"аркуш «{sheet}»; причина: {reason}"
                               + (f"; дата {date:%d.%m.%Y}" if date else "")
                               + ("; є в постплоті" if staked else "; у постплоті немає")))
    order = sorted(groups.items(), key=lambda g: ("тимчасово" in g[0][0].lower(), -len(g[1][1])))
    for (sheet, _), (reason, labels) in order:
        block["remarks"].append(f"аркуш «{sheet}», {reason}: {len(labels)}. {', '.join(labels)}")
    if sheets:
        block["info"].append("усього: " + ", ".join(f"«{s}» {n}" for s, n in sheets.items())
                             + ". У розрахунках ці ПП лишаються живими. "
                               "Дати й подробиці в CSV")
    return block


def retyped_block(retyped, no_bias):
    """Окремий блок журналу: тип джерела за топоданими інший, ніж у проєкті."""
    names = {"V1": "V1, вібро", "E1": "E1, вибух", "S": "S, вібро", "E": "E, вибух"}
    title = "Тип джерела за топоданими інший, ніж у проєкті"
    block = own_block("ДЛЯ УТОЧНЕННЯ: тип джерела")
    for number, ours, theirs, noted, date in sorted(retyped, key=lambda r: (r[3], r[0])):
        bias = ("" if no_bias else
                f"; у Bias є запис про заміну{f' від {date:%d.%m.%Y}' if date else ''}" if noted
                else "; у Bias запису про заміну НЕМАЄ")
        detail = f"у проєкті {names.get(ours, ours)}; у топозагону {names.get(theirs, theirs)}{bias}"
        block["remarks"].append(f"{mesa.label(number)}: {detail}")
        block["table"].append((title, mesa.label(number), detail))
    if retyped:
        without = "" if no_bias else (", з них без запису в Bias: "
                                      f"{sum(not r[3] for r in retyped)}")
        block["info"].append(f"усього таких ПЗ: {len(retyped)}{without}. Програма код у проєкті та SPS не змінює")
    return block


def check_topo(results, day, stamp):
    """Перевіряє топозагін і розподіляє ПЗ за межами допуску з проєкту MESA."""
    project = next((r for r in results if r["source"]["sps"]), None)
    crew = next((r for r in results if r["source"]["check"] == "topo"), None)
    if not project or not project["source"]["ideal"]:
        if crew:
            not_checked(crew, "у sources.json не вказано папку ідеальних SPS", 1)
        return
    office = own_block("QC та планування")
    dropped, dropped_file = project["control"].get("випавші", ({}, ""))
    staked, retyped, lost, points, no_bias, no_lost = {}, [], [], None, "", ""
    far = set()
    if crew and crew["broken"] and not topo.find_files(crew["source"]["out"] / day.isoformat())[0]:
        say(f"\nПЕРЕВІРКА ТОПОЗАГОНУ\n  не виконано: {crew['broken'][0]}")
    elif crew and crew["chosen"]:
        say("\nПЕРЕВІРКА ТОПОЗАГОНУ")
        try:
            points = project["paths"] and {
                k: (mesa.read_points(project["paths"][k], k)[0], project["whole"][k]) for k in "SR"}
            folder = crew["source"]["out"]
            found, retyped, staked = topo.check(
                folder / day.isoformat(), earlier_topo(folder, day), day, project["source"]["ideal"],
                points, agreed_sources(project["source"]["sps"])[0], set(dropped),
                project["source"]["limits"])
            crew["beyond"], crew["remove"], lost = found.beyond, found.remove, found.lost
            crew["remarks"] += found.notes
            crew["info"] += found.info
            crew["table"] += found.table
            crew["skipped"] += found.skipped
            crew["done"], no_bias, no_lost = found.done, found.no_bias, found.no_lost
            far = found.far.get("SPs", set())
            crew["critical"] += found.critical
            say(f"  зауважень: {len(found.notes)}, критичних помилок: {len(found.critical)}")
            if found.skipped:
                say(f"  не перевірено: {'; '.join(found.skipped)}")
            if retyped:
                say(f"  для уточнення, інший тип джерела: {len(retyped)} ПЗ")
        except (OSError, ValueError, mesa.MesaError) as exc:
            say(f"  ПОМИЛКА: {exc}")
            not_checked(crew, f"перевірку даних топозагону перервано ({exc})", 1)
    title = "ПЗ за межами допуску в проєкті MESA, не погоджені"
    groups, already = {}, 0
    for number, detail in project["out"]:
        if "SPs" not in staked:
            target, who = project, "адресата не визначено, немає SPs_ALL топозагону"
        elif number not in staked["SPs"]:
            target, who = office, "топографи їх ще не розбили"
        elif number in far:                  # уже є в зауваженні за координатами топозагону
            already += 1
            continue
        else:
            target, who = crew, "розбиті, за координатами топозагону в межах допуску"
        groups.setdefault(who, (target, []))[1].append((mesa.label(number), detail))
    places = [f"«{crew['source']['name']}» {already}"] if already else []
    for who, (target, items) in groups.items():
        shown = "; ".join(f"{label} ({detail})" for label, detail in items[:10])
        rest = f" та ще {len(items) - 10}, повний список у CSV" if len(items) > 10 else ""
        target["remarks"].append(f"{title}, {who}: {len(items)}. {shown}{rest}")
        target["table"] += [(title, label, f"{detail}; {who}") for label, detail in items]
        if target is not project:
            places.append(f"«{target['source']['name']}» {len(items)}"
                          + (", лише за координатами MESA" if target is crew else ""))
    if places:
        project["info"].append(f"{title}: {len(project['out'])}. Перелік у блоках: {'; '.join(places)}")
    office["done"], office["skipped"] = project["done"], list(project["broken"])
    if project["done"]:
        office["info"].append("перевірено, чи всі ПЗ проєкту MESA в межах допуску")
        if project["out"] and "SPs" not in staked:
            office["skipped"].append("чи розбиті топографами ПЗ за межами допуску: немає придатного файлу SPs_ALL")
    results.insert(results.index(project) + 1, office)
    if crew:
        no_shots = "" if "SPs" in staked else "немає придатного файлу SPs_ALL топозагону"
        no_points = "" if "RPs" in staked else "немає придатного файлу RPs_ALL топозагону"
        blocks = [
            # (блок, без чого перевірка неможлива, без чого вона неповна)
            (retyped_block(retyped, no_bias), "" if points else no_project(project),
             (no_shots, no_bias and f"{no_bias}: чи записано там заміну типу")),
            (remove_block(crew["remove"], dropped_file, no_bias),
             "" if dropped_file else "немає списку випавших ПП від QC", (no_points, no_bias and f"{no_bias}: причини випадання")),
            (disputed_block(lost, project["control"].get("живі", ({}, ""))[0]),
             no_lost or ("" if "живі" in project["control"] else "немає списку живих ПП від QC"), ())]
        for block, needed, partly in blocks:
            block["done"] = crew["done"] and not needed
            block["skipped"] = list(crew["broken"])
            if crew["done"]:
                block["skipped"] += filter(None, (needed, *partly))
            elif not crew["broken"]:
                block["skipped"].append("немає файлів з пунктами топозагону")
        at = results.index(crew) + 1
        results[at:at] = [block for block, _, _ in blocks]
    topo_copy(project, staked, day, stamp)


def check_nodes(results, day, stamp):
    """Перевіряє, де стоять ноди за файлом NodeStatus: випавші, проєктні й вибиті ПП."""
    crew = next((r for r in results if r["source"]["check"] == "nodes"), None)
    if not crew or not crew["chosen"]:
        return
    say("\nПЕРЕВІРКА QUANTUM")
    limits = crew["source"]["limits"]
    control = next((r["control"] for r in results if r["source"]["sps"]), {})
    live, dropped = (control[k][0] if k in control else None for k in ("живі", "випавші"))
    survey = next((r for r in results if r["source"]["check"] == "topo" and "files" in r), None)
    try:
        staked, no_staked = None, f"немає даних топозагону за {day:%d.%m.%Y}"
        if survey:
            staked, no_staked = nodes.staked_points(survey["source"]["out"] / day.isoformat(), day)
            no_staked = "; ".join(filter(None, (no_staked, *survey["broken"])))
        found, placed = nodes.check(crew["source"]["out"] / day.isoformat(), day, live, dropped,
                               staked, no_staked, limits["node_radius"], limits["battery_low"])
    except (OSError, ValueError, mesa.MesaError) as exc:
        say(f"  ПОМИЛКА: {exc}")
        not_checked(crew, f"перевірку даних Quantum перервано ({exc})", 1)
        return
    crew["remarks"] += found.notes
    crew["info"] += found.info
    crew["table"] += found.table
    crew["skipped"] += found.skipped
    crew["critical"] += found.critical
    crew["done"] = found.done
    say(f"  зауважень: {len(found.notes)}, критичних помилок: {len(found.critical)}")
    if found.skipped:
        say(f"  не перевірено: {'; '.join(found.skipped)}")
    spread = placed and live and node_spread(crew, results, placed, live, day)
    placing = {n.point for group, _, items in found.classes if group == nodes.PLACING
               for n, _ in items or ()}
    if placed:
        crew["classes"] = ((nodes.spread_lines(spread, placed, placing, limits["active_cover"],
                                               limits["battery_low"]) if spread else []) + nodes.class_lines(found))
        crew["errors"] = nodes.error_book(found, staked, spread)
    node_map(crew, placed, live, dropped, staked, placing, spread and spread.points, day, stamp)


def node_spread(crew, results, placed, live, day):
    """Активна розстановка за проєктом MESA цього дня; None і запис у звіт, якщо її немає."""
    project = next((r for r in results if r["source"]["sps"]), None)
    try:
        if not project or not project["project"]:
            raise mesa.MesaError(f"немає проєкту MESA за {day:%d.%m.%Y}")
        spread = nodes.active_spread(project["project"], project["whole"], live,
                                     {n.point for n in placed}, crew["source"]["limits"]["active_cover"])
        if not spread.shots:
            raise mesa.MesaError("жодного ПЗ ще не можна відпрацювати: ноди не покривають розстановку")
        return spread
    except (OSError, ValueError, mesa.MesaError) as exc:
        say(f"  активну розстановку не визначено: {exc}")
        crew["skipped"].append(f"активна розстановка і відсотки: {exc}")
        return None


def node_map(crew, placed, live, dropped, staked, placing, active, day, stamp):
    """Карта стану нод: 04_Maps\\<дата>\\Node_Status_<дата>.jpg."""
    say("\nКАРТА СТАНУ НОД")
    if not placed:                           # про сам файл критична помилка вже є
        say(f"  ПОМИЛКА, не побудовано: немає придатного NodeStatus за {day:%d.%m.%Y}")
        return
    target = MAPS / day.isoformat() / f"Node_Status_{day.isoformat()}.jpg"
    fresh = target.with_name(f"{target.name}.part_{stamp}")
    try:
        if live is None or dropped is None:
            raise maps.MapError("немає списків живих і випавших ПП від QC")
        low = crew["source"]["limits"]["battery_low"]
        for note in maps.node_map([(n.point, nodes.fail_class(n, low)) for n in placed], live,
                                  dropped, staked, placing, active, MAPS, day, fresh):
            say(f"  {note}")
        replace_file(fresh, target, stamp)
        say(f"  Карта: {target}")
    except (OSError, ValueError, KeyError, maps.MapError, mesa.MesaError) as exc:
        say(f"  ПОМИЛКА, карту не побудовано: {exc}")
        crew["critical"].append((1, f"карту стану нод не побудовано: {exc}"))
    finally:
        fresh.unlink(missing_ok=True)        # лише власний недороблений файл


def daily_report(results, day, stamp):
    """Щоденний звіт: дані топозагону у вкладці «Заповнювати»."""
    crew = next((r for r in results if r["source"]["check"] == "topo" and r["chosen"]), None)
    if not crew:
        say(f"\nЩОДЕННИЙ ЗВІТ\n  ПОМИЛКА, не створено: немає даних топозагону за {day:%d.%m.%Y}")
        return
    say("\nЩОДЕННИЙ ЗВІТ")
    try:
        for note in daily.fill(crew["source"]["out"] / day.isoformat(), day, stamp, set_aside)[1]:
            say(f"  {note}")
    except PermissionError as exc:
        say(f"  ПОМИЛКА, дейлік не оновлено: немає доступу до {exc.filename}. "
            "Закрийте його в Excel і запустіть дату ще раз")
        crew["critical"].append((1, f"дейлік не оновлено: немає доступу до {exc.filename}"))
    except (OSError, KeyError, ValueError, AttributeError, ElementTree.ParseError,
            zipfile.BadZipFile, mesa.MesaError) as exc:
        say(f"  ПОМИЛКА, дейлік не створено: {exc}")
        crew["critical"].append((1, f"дейлік не створено: {exc}"))


def survey_map(results, day, stamp):
    """Карти прогресу топозйомки (ПП і ПЗ) для щоденного звіту: 04_Maps\\<дата>."""
    project = next((r for r in results if r["source"]["sps"]), None)
    crew = next((r for r in results if r["source"]["check"] == "topo" and r["chosen"]), None)
    if not crew or not project or not project["source"]["ideal"]:
        say("\nКАРТИ ПРОГРЕСУ ТОПОЗЙОМКИ\n  ПОМИЛКА, не побудовано: "
            + ("у sources.json не вказано папку ідеальних SPS" if crew
               else f"немає даних топозагону за {day:%d.%m.%Y}"))
        return
    targets = {kind: MAPS / day.isoformat() / f"Topo_Progress_{name}_{day.isoformat()}.jpg"
               for kind, name in (("RPs", "RP"), ("SPs", "SP"))}
    fresh = {kind: path.with_name(f"{path.name}.part_{stamp}") for kind, path in targets.items()}
    root = crew["source"]["out"]
    say("\nКАРТИ ПРОГРЕСУ ТОПОЗЙОМКИ")
    try:
        before = earlier_topo(root, day)
        notes = maps.survey(root / day.isoformat(), before and before[1], project["paths"],
                            project["source"]["ideal"], MAPS, day, fresh)
        for note in notes:
            say(f"  {note}")
        for kind, path in targets.items():
            replace_file(fresh[kind], path, stamp)
            say(f"  Карта: {path}")
    except (OSError, ValueError, KeyError, maps.MapError, mesa.MesaError) as exc:
        say(f"  ПОМИЛКА, карти не побудовано: {exc}")
        crew["critical"].append((1, f"карти прогресу топозйомки не побудовано: {exc}"))
    finally:
        for path in fresh.values():
            path.unlink(missing_ok=True)     # лише власні недороблені файли


def collect_sps(archives, day_folder, day, stamp, result):
    """Розпаковує архіви MESA, створює з проєктів SPS і перевіряє їх."""
    sps_folder = result["source"]["sps"] / day.isoformat()
    sps_folder.mkdir(parents=True, exist_ok=True)
    say("\nАРХІВИ MESA ТА SPS")
    if not archives:
        say("  серед скопійованих файлів немає архівів zip, 7z чи rar")
        not_checked(result, f"немає архіву проєкту MESA за {day:%d.%m.%Y}")
    for archive, unchanged in archives:
        try:
            say(f"  розпаковую {archive.name}...")
            folder = unpack(archive, unchanged, stamp)
        except (OSError, RuntimeError, NotImplementedError, EOFError,
                zipfile.BadZipFile, zipfile.zlib.error) as exc:
            say(f"  ПОМИЛКА, архів не розпаковано: {exc}")
            result["critical"].append((0, f"{archive.name}: архів пошкоджений, не розпаковується ({exc})"))
            not_checked(result, f"проєкт MESA за {day:%d.%m.%Y}: архів {archive.name} не розпаковано")
            continue
        say(f"  розпаковано: {folder}")
        target = sps_folder / archive.relative_to(day_folder).with_suffix("")
        projects = sorted(folder.rglob("*.mesa"))
        for project in projects:
            say(f"  створюю SPS з проєкту {project.name}:")
            try:
                export_project(project, target, day, stamp, result)
            except (OSError, ValueError, KeyError, IndexError, mesa.MesaError) as exc:
                say(f"  ПОМИЛКА: {exc}")
                not_checked(result, f"проєкт MESA за {day:%d.%m.%Y}: {project.name} "
                                    f"не прочитано або SPS не створено чи не звірено ({exc})", 1)
        if not projects:
            count = ready_sps(archive, folder, target, stamp)
            say(f"  проєкту в архіві немає, готових SPS скопійовано: {count}")
            result["critical"].append((0, f"{archive.name}: в архіві немає проєкту MESA (.mesa)"))
            not_checked(result, f"проєкт MESA за {day:%d.%m.%Y}: в архіві {archive.name} немає .mesa")
        say(f"  Папка SPS: {target}")


# ---------------------------------------------------------------- дії

def load_sources():
    """Список джерел: назва, папка на сервері, папка на ПК."""
    try:
        items = json.loads(SOURCES_FILE.read_text(encoding="utf-8-sig"))
        return [{
            "name": item["name"],
            "remote_dir": item["remote_dir"],
            "root": ("/" + item["remote_dir"].strip("/")).encode("utf-8").decode("latin-1"),
            "out": (BASE / item["local_dir"]).resolve(),   # повний шлях замінює BASE
            # є sps_dir: розпакувати архіви й зібрати з них SPS у цю папку
            "sps": (BASE / item["sps_dir"]).resolve() if item.get("sps_dir") else None,
            # папка з ідеальними S/R/X і допуски для звірки проєкту
            "ideal": (BASE / item["ideal_dir"]).resolve() if item.get("ideal_dir") else None,
            # основні списки ПП: живі й випавші
            "control": ((BASE / item["control_dir"]).resolve()
                        if item.get("control_dir") else None),
            # зафіксована кількість ПП у цих списках: {"живі": ..., "випавші": ...}
            "counts": item.get("control_counts", {}),
            # сюди кладеться копія проєкту з координатами топозагону
            "topo_copy": ((BASE / item["topo_copy_dir"]).resolve()
                          if item.get("topo_copy_dir") else None),
            "check": item.get("check", ""),      # "topo": файли топозагону, "nodes": NodeStatus
            "limits": {**LIMITS, **item.get("limits", {})},
        } for item in items]
    except FileNotFoundError:
        raise UserError(f"Немає файлу {SOURCES_FILE}")
    except (ValueError, KeyError, TypeError, AttributeError) as exc:
        raise UserError(f"Помилка у файлі sources.json: {exc!r}")


def scan(server, source, day):
    """Перелічує папку на сервері й відбирає файли за дату."""
    root = source["root"]
    found = {"source": source, "chosen": [], "by_time": 0,
             "problems": [], "error": "", "near": [], "files": [], "remarks": [],
             "info": [], "table": [], "paths": None, "whole": None,
             "beyond": {}, "remove": [], "control": {}, "project": None, "out": [],
             "done": False, "skipped": [], "broken": [], "critical": []}
    print(f"\nПереглядаю: {source['name']}")
    try:
        files, found["problems"] = server.walk(root)
    except (UserError, *NETWORK_ERRORS) as exc:
        found["error"] = show(str(exc))
        found["broken"].append(f"папку «{source['name']}» на сервері не прочитано")
        found["critical"].append((0, f"папку на сервері не прочитано: {found['error']}"))
        return found
    found["files"] = files
    try:
        save_structure(source, files, found["problems"])
    except OSError as exc:
        print(f"  Список файлів не збережено: {exc}")
    wanted, dated = date_matcher(day), any_date(day)
    for item in files:
        name = date_name(root, item["path"])
        if wanted(name):
            item["why"] = "дата в назві"
        elif not modified_on(item, day):
            continue
        elif dated.search(name):
            continue                         # змінено цього дня, але в назві інша дата
        else:
            item["why"] = "час зміни на сервері"
            found["by_time"] += 1
        found["chosen"].append(item)
    if not found["chosen"]:
        names = [date_name(root, f["path"]) for f in files]
        for shift in (-3, -2, -1, 1, 2, 3):
            near = day + dt.timedelta(days=shift)
            if any(map(date_matcher(near), names)):
                found["near"].append(f"{near:%d.%m}")
    upload_remarks(found, day)
    if found["problems"]:
        found["skipped"].append(f"частина папки на сервері: не прочитано шляхів {len(found['problems'])}")
    if not found["chosen"]:
        what = ("проєкту MESA" if source["sps"] else
                "даних топозагону" if source["check"] == "topo" else "даних")
        not_checked(found, f"немає {what} за {day:%d.%m.%Y}")
    found["done"] = bool(found["chosen"]) and not checks_content(source)
    return found


def misplaced(day):
    """Повертає перевірку: чи збігається дата в назві файлу з датою його папки."""
    dated, full = any_date(day, False), date_pattern(day, False)
    this_day = date_matcher(day)
    near = [(d, date_pattern(d)) for d in
            (day + dt.timedelta(days=n) for n in (-3, -2, -1, 1, 2, 3))]

    def looks(text, date):
        # «Dec 20» - точно дата, а «18_12» може бути й часом 18:12
        return (f"дата {date:%d.%m}" if re.search(r"[^\W\d_]", text)
                else f"«{text}»: схоже на дату {date:%d.%m}, якщо це не час")

    def check(name):
        folder, _, file = name.rpartition("/")
        exact = dated.search(file)
        if folder and this_day(folder):
            if exact and not full.search(file):
                return f"лежить у папці за {day:%d.%m}, але в назві інша дата: {exact[0]}"
            for other, pattern in near:
                if not exact and (hit := pattern.search(file)):
                    return f"лежить у папці за {day:%d.%m}, а в назві {looks(hit[0], other)}"
        elif dated.search(folder) and full.search(file):
            # коротке «18_12» у чужій папці не згадуємо: воно буде у звіті за її дату
            return (f"у назві повна дата {day:%d.%m.%Y}, але файл лежить у папці за інший день. "
                    f"Не скопійовано: дані беруться лише з папки за {day:%d.%m}")
        return ""
    return check


def upload_remarks(result, day):
    """Зауваження до завантаження: наявність, дати в назвах, порожні файли."""
    r, notes = result, result["remarks"]
    root = r["source"]["root"]
    if not r["chosen"]:
        what = ("проєкту MESA" if r["source"]["sps"] else
                "даних топозагону" if r["source"]["check"] == "topo" else "файлів")
        effect = ("; без нього не звірено номери, координати й тип джерела, на карті ПЗ немає "
                  "проєктних пунктів і залишку" if r["source"]["sps"] else "")
        r["critical"].append((0, f"немає {what} за {day:%d.%m.%Y}, нічого не завантажено{effect}"
                              + (f"; є сусідні дати: {', '.join(r['near'])}" if r["near"] else "")))
    elif r["source"]["sps"] and not any(extension(f["path"]) in ARCHIVES for f in r["chosen"]):
        r["critical"].append((0, f"немає архіву проєкту MESA за {day:%d.%m.%Y} (zip, 7z або rar)"))
    check = misplaced(day)
    for item in r["files"]:
        if problem := check(date_name(root, item["path"])):
            notes.append(f"{show(relative_to(root, item['path']))}: {problem}")
    for item in r["chosen"]:
        name = show(relative_to(root, item["path"]))
        if item["size"] == 0:
            r["critical"].append((0, f"{name}: порожній файл"))
        if item["why"] != "дата в назві":
            notes.append(f"{name}: немає дати в назві файлу чи папки")


def checks_content(source):
    """Чи перевіряє програма зміст даних підрозділу, а не лише їх наявність."""
    return bool(source["ideal"] or source["check"])


def critical_block(results):
    """Перший блок звіту: критичні помилки всіх підрозділів, спершу відсутні файли."""
    found = [((rank, not text.startswith("немає")), f"  КРИТИЧНО: {r['source']['name']}: {text}")
             for r in results for rank, text in r["critical"]]
    if not found:
        return []
    return [f"КРИТИЧНІ ПОМИЛКИ: {len(found)}",
            *(text for _, text in sorted(found, key=lambda item: item[0])), ""]


def as_html(title, lines):
    """Той самий звіт для браузера: критичні рядки жирним червоним."""
    body = []
    for line in lines:
        kind = ("critical" if is_critical(line) else
                "title" if line.startswith("--- ") or re.match(r"[А-ЯІЇЄҐ][А-ЯІЇЄҐ ]{5}", line) else "")
        body.append(f'<div{f" class={chr(34)}{kind}{chr(34)}" if kind else ""}>'
                    f"{html.escape(line) or '&nbsp;'}</div>")
    return ('<!DOCTYPE html>\n<html lang="uk"><head><meta charset="utf-8">'
            f"<title>{html.escape(title)}</title><style>"
            "body{font:15px/1.5 Consolas,monospace;color:#1a1a1a;background:#fff;"
            "max-width:1200px;margin:24px auto;padding:0 20px}"
            "div{white-space:pre-wrap;overflow-wrap:anywhere}"
            ".title{font-weight:bold}.critical{font-weight:bold;color:#d00000}"
            "</style></head><body>\n" + "\n".join(body) + "\n</body></html>\n")


def state(result):
    """Чи відбулася перевірка і чим закінчилась: один рядок для підсумку."""
    if result["critical"]:
        return f"КРИТИЧНИХ ПОМИЛОК {len(result['critical'])}, {outcome(result)}"
    return outcome(result)


def outcome(result):
    count = len(result["remarks"])
    notes = f"зауважень: {count}" if count else "зауважень немає"
    if result["error"] or not result["done"]:
        return "НЕ ПЕРЕВІРЕНО" + (f", {notes}" if count else "")
    if result["skipped"]:
        return f"ПЕРЕВІРЕНО ЧАСТКОВО, {notes}"
    if not checks_content(result["source"]):
        return f"перевірено лише завантаження, {notes}"
    return notes if count else ("інших зауважень немає" if result["critical"]
                              else "усе ок, зауважень немає")


def remark_blocks(results):
    """Окремий блок для кожного підрозділу.

    «Усе ок» пишемо, лише коли перевірку виконано (done) і нічого не пропущено (skipped).
    """
    incomplete = sum(bool(r["error"] or r["skipped"] or not r["done"]) for r in results)
    lines = ["ПІДСУМОК ПЕРЕВІРОК: " + (f"ПЕРЕВІРЕНО НЕ ВСЕ (неповних або невиконаних {incomplete} "
                                       f"з {len(results)}, причини нижче)" if incomplete
                                       else "усі передбачені перевірки виконано")]
    lines += [f"  {r['source']['name']}: {state(r)}" for r in results]
    lines += ["", "ЗАУВАЖЕННЯ ПО ПІДРОЗДІЛАХ",
              "(зміст даних перевіряється для проєкту MESA, топозагону і Quantum)"]
    for r in results:
        lines += ["", f"--- {r['source']['name']} ---"]
        lines += [f"  КРИТИЧНО: {text}" for _, text in sorted(r["critical"], key=lambda c: c[0])]
        if r["error"]:
            lines.append(f"  НЕ ПЕРЕВІРЕНО: {r['error']}")
            continue
        lines += [f"  {text}" for text in r.get("classes", ())]
        content = checks_content(r["source"])
        skipped = r["skipped"] or ([] if r["done"] else ["програма не дійшла до цієї перевірки"])
        lines += [f"  {i}. {text}" for i, text in enumerate(r["remarks"], 1)]
        lines += [f"  НЕ ПЕРЕВІРЕНО: {text}" for text in dict.fromkeys(skipped)]
        if r["done"] and not r["remarks"]:
            lines.append("  У тому, що перевірено, інших зауважень немає." if r["critical"]
                         else "  У тому, що перевірено, зауважень немає." if skipped
                         else "  Усе ок, зауважень немає." if content
                         else "  До завантаження зауважень немає.")
        if r["done"] and not content:
            lines.append("  Перевірено лише завантаження, зміст даних ще не перевіряється.")
        lines += [f"  До відома: {text}" for text in r["info"]]
    return lines + [""]


def save_structure(source, files, problems):
    rows = [(show(f["path"]), "" if f["size"] is None else f["size"],
             f["modified"].astimezone().strftime("%Y-%m-%d %H:%M") if f["modified"] else "")
            for f in files]
    rows += [(show(p), "", "НЕ ПРОЧИТАНО: " + show(r)) for p, r in problems]
    source["out"].mkdir(parents=True, exist_ok=True)
    write_csv(source["out"] / "structure.csv", ("шлях", "розмір, байт", "змінено"), rows)


def total_size(files):
    return sum(f["size"] or 0 for f in files)


def taken_from(result, day):
    """Папки сервера, з яких узято файли (до рівня з датою в назві)."""
    root, matches, places = result["source"]["root"], date_matcher(day), []
    for item in result["chosen"]:
        parts = show(relative_to(root, item["path"])).split("/")[:-1]
        depth = next((i for i in range(1, len(parts) + 1)
                      if matches(MONTH_FOLDER.sub("", "/".join(parts[:i]) + "/"))), len(parts))
        place = "/".join(parts[:depth]) or "(головна папка)"
        if place not in places:
            places.append(place)
    return places


def summary(results, day):
    """Перше у звіті: що за цю дату є, а чого немає."""
    missing = [r for r in results if not r["chosen"] and not r["error"]]
    unread = [r for r in results if r["error"] or r["problems"]]
    if not missing and not unread:
        say(f"ПІДСУМОК ЗА {day:%d.%m.%Y}: дані є в усіх папках ({len(results)} з {len(results)})")
    else:
        have = sum(bool(r["chosen"]) for r in results)
        say(f"ПІДСУМОК ЗА {day:%d.%m.%Y}: ЗНАЙДЕНО НЕ ВСЕ (дані є в {have} з {len(results)} папок)")
    for r in results:
        files, name = r["chosen"], r["source"]["name"]
        if r["error"]:
            say(f"  [ПОМИЛКА] {name}: папку не перевірено. {r['error']}")
        elif files:
            say(f"  [Є]       {name}: файлів {len(files)}, {human(total_size(files))}")
            places = taken_from(r, day)
            say(f"            з папки: {', '.join(places[:5])}"
                + (f" та ще {len(places) - 5}" if len(places) > 5 else ""))
        elif r["problems"]:
            say(f"  [?]       {name}: не знайдено, але папку прочитано не повністю")
        else:
            say(f"  [НЕМАЄ]   {name}: за цю дату нічого немає")
        if r["near"]:
            say(f"            є сусідні дати: {', '.join(r['near'])}")
        if r["by_time"]:
            say(f"            з них без дати в назві, взято за часом зміни: {r['by_time']}")
        if r["source"]["sps"] and files and not any(extension(f["path"]) in ARCHIVES for f in files):
            say("            УВАГА: архіву проєкту серед них немає")
        if r["problems"]:
            say(f"            не прочитано вкладених шляхів: {len(r['problems'])}")
            for path, reason in r["problems"][:5]:
                say(f"              {show(path)}: {show(reason)}")


def difference(target, item):
    """Чим копія на ПК відрізняється від файлу на сервері за розміром і часом."""
    old, parts = target.stat(), []
    if item["size"] is not None and item["size"] != old.st_size:
        parts.append(f"розмір {old.st_size} -> {item['size']} байт")
    if item["modified"] and abs(old.st_mtime - item["modified"].timestamp()) >= 3:
        before = dt.datetime.fromtimestamp(old.st_mtime)
        parts.append(f"час зміни {before:%d.%m.%Y %H:%M:%S} -> "
                     f"{item['modified'].astimezone():%d.%m.%Y %H:%M:%S}")
    return ", ".join(parts)


def damaged(path, source):
    """Чому .xlsx або .zip не відкривається; '' якщо файл цілий."""
    suffix = path.suffix.lower()
    if suffix not in (".xlsx", ".zip") or source["sps"] or not path.stat().st_size:
        return ""                            # архів MESA перевіряється під час розпакування
    if source["check"] and suffix == ".xlsx":
        return ""                            # ці файли читає перевірка топозагону чи Quantum
    try:
        with zipfile.ZipFile(path) as file:
            broken = file.testzip()
        return f"зіпсовано {broken}" if broken else ""
    except (OSError, RuntimeError, NotImplementedError, EOFError,
            zipfile.BadZipFile, zipfile.zlib.error) as exc:
        return str(exc)


def copy_files(server, result, day, stamp, rows):
    """Копіює відібрані файли однієї папки; повертає кількість помилок."""
    source, chosen = result["source"], result["chosen"]
    folder = source["out"] / day.isoformat()
    folder.mkdir(parents=True, exist_ok=True)
    count, used, archives, changed, bad = Counter(), set(), [], [], []
    print(f"\nКопіюю: {source['name']}")
    for i, item in enumerate(chosen, 1):
        rel = relative_to(source["root"], item["path"])
        target = local_path(folder, rel)
        note = ""
        try:
            if str(target).lower() in used:
                raise OSError("на ПК уже є файл з таким самим ім'ям (збіг імен)")
            used.add(str(target).lower())
            target.parent.mkdir(parents=True, exist_ok=True)
            previous = target.exists()
            what = difference(target, item) if previous else ""
            if previous and not what and item["size"] is not None and item["modified"]:
                status = "вже є"
            else:
                fresh = target.with_name(target.name + ".new") if previous else target
                server.download(item, fresh)
                status = "скопійовано"
                if previous and filecmp.cmp(fresh, target, shallow=False):
                    os.replace(fresh, target)        # той самий вміст, інший лише час
                    status, note = "вже є", "вміст той самий" + (f", інший {what}" if what else "")
                elif previous:           # старий файл не затираємо
                    set_aside(target, stamp)
                    os.replace(fresh, target)
                    status = "оновлено"
                    note = f"{what or 'змінився вміст'}; попередній у {TRASH.name}"
                    changed.append(f"{show(rel)} ({what or 'змінився вміст'})")
                if item["size"] is None:
                    note = (note + "; розмір на сервері невідомий, не звірено").lstrip("; ")
            if damage := damaged(target, source):
                bad.append(show(rel))
                LOG.append(f"  ПОМИЛКА, файл пошкоджений: {show(rel)} ({damage})")
            if source["sps"] and target.suffix.lower() in ARCHIVES:
                archives.append((target, status == "вже є"))
        except NETWORK_ERRORS as exc:
            status, note = "ПОМИЛКА", show(str(exc))
            LOG.append(f"  ПОМИЛКА: {show(rel)}: {note}")
            result["info"].append(f"{show(rel)}: програма не змогла скопіювати ({note})")
        count[status] += 1
        print(f"  [{i}/{len(chosen)}] {status}: {show(rel)} {note}")
        rows.append((source["name"], show(rel), "" if item["size"] is None else item["size"],
                     item["why"], status, note))
    if bad:
        result["critical"].append((0, f"пошкоджені файли, не відкриваються: {len(bad)}. {'; '.join(bad[:10])}"
                                   + (f" та ще {len(bad) - 10}" if len(bad) > 10 else "")))
    if changed:
        result["info"].append(
            f"змінилися після попереднього завантаження: {len(changed)}. {'; '.join(changed[:10])}"
            + (f" та ще {len(changed) - 10}, повний список у CSV" if len(changed) > 10 else "")
            + f". Попередні копії в {TRASH.name}")
    say(f"  {source['name']}: скопійовано {count['скопійовано']}, оновлено {count['оновлено']}, вже було {count['вже є']}, "
        f"помилок {count['ПОМИЛКА']}. Папка: {folder}")
    if source["sps"]:
        collect_sps(archives, folder, day, stamp, result)
        say()
    return count["ПОМИЛКА"]


def may_copy(results):
    """Перевіряє місце на диску; питає лише про дуже великий обсяг."""
    need = sum(total_size(r["chosen"]) for r in results)
    free = shutil.disk_usage(BASE).free
    if need > free:
        say(f"  НЕ СКОПІЙОВАНО: бракує місця на диску, треба {human(need)}, є {human(free)}")
        return False
    if need > ASK_ABOVE and not UNATTENDED and not yes(f"\nОбсяг великий: {human(need)}. Копіювати?"):
        say(f"  НЕ СКОПІЙОВАНО: ви відмовилися копіювати {human(need)}")
        return False
    return True


def beyond_file(report):
    """Таблиця точок топозагону поза допуском, поруч зі звітом."""
    return report.with_name(report.stem + "_поза_допуском.xlsx")


def remove_file(report):
    """Список випавших ПП для топозагону, поруч зі звітом."""
    return report.with_name(report.stem + "_видалити_з_постплота.xlsx")


def errors_file(report):
    """Списки нод з помилками, аркуш на кожен клас, поруч зі звітом."""
    return report.with_name(report.stem + "_помилки_нод.xlsx")


def save_report(path, rows, results=(), place=0):
    """Зауваження вставляються у звіт після підсумку, на рядок place."""
    path.parent.mkdir(parents=True, exist_ok=True)
    blocks = remark_blocks(results) if results else []
    lines = critical_block(results) + LOG[:place] + blocks + LOG[place:]
    path.write_text("\n".join(lines) + "\n", encoding="utf-8-sig")
    path.with_suffix(".html").write_text(as_html(path.stem, lines), encoding="utf-8")
    table = [(r["source"]["name"], *row) for r in results for row in r["table"]]
    for beyond in filter(None, (r.get("beyond") for r in results)):
        xlsx.write(beyond_file(path), beyond)
    for rows in filter(None, (r.get("remove") for r in results)):
        xlsx.write(remove_file(path), {"ПП на видалення": rows})
    for book in filter(None, (r.get("errors") for r in results)):
        xlsx.write(errors_file(path), book)
    if table:
        write_csv(path.with_name(path.stem + "_remarks.csv"),
                  ("підрозділ", "зауваження", "лінія/пікет", "подробиці"), table)
    if rows:
        write_csv(path.with_suffix(".csv"),
                  ("джерело", "файл", "розмір, байт", "відібрано за", "стан", "примітка"), rows)


def process_day(server, sources, day):
    started = dt.datetime.now()
    stamp = started.strftime("%Y%m%d_%H%M%S")
    report = REPORTS / day.isoformat() / f"AUTO_QC_{day.isoformat()}_{stamp}.txt"
    # тимчасовий звіт: видно, що запуск був, навіть якщо програму закриють
    LOG[:] = [f"Запуск {started:%d.%m.%Y %H:%M}: перегляд папок сервера не завершено"]
    save_report(report, [])
    LOG.clear()
    results, place, rows, failed = [], 0, [], 0
    try:
        for source in sources:
            results.append(scan(server, source, day))
        print()
        summary(results, day)
        say()
        place = len(LOG)
        say(f"Запуск: {started:%d.%m.%Y %H:%M}. Перевірено папок: {len(results)}")
        for r in results:
            LOG.append(f"  {r['source']['name']}: {r['source']['remote_dir']}")
        say(f"\nТИМЧАСОВА ПАПКА {TRASH}")
        clean_trash()
        say(f"  замінені файли зберігаються там щонайменше {KEEP_DAYS} днів")
        for source in sources:
            if source["sps"]:
                clean_xps(source)
        save_report(report, rows, results, place)    # підсумок збережено ще до копіювання
        for r in results:
            load_control(r)
        ready = [r for r in results if r["chosen"]]
        say("\nКОПІЮВАННЯ")
        if not ready:
            say("  копіювати нічого")
        elif may_copy(ready):
            for r in ready:
                try:
                    bad = copy_files(server, r, day, stamp, rows)
                    failed += bad
                    if bad:
                        not_checked(r, f"не скопійовано файлів: {bad}, дані на ПК можуть бути "
                                       "неповні або старі", 1)
                except (UserError, *NETWORK_ERRORS) as exc:
                    failed += 1
                    say(f"  ПОМИЛКА, {r['source']['name']}: {show(str(exc))}")
                    not_checked(r, f"програма скопіювала не всі файли ({show(str(exc))}), "
                                   "дані на ПК можуть бути неповні або старі", 1)
        else:
            for r in ready:
                not_checked(r, "файли за цю дату не скопійовано, дані на ПК можуть бути "
                               "неповні або старі", 1)
        check_topo(results, day, stamp)
        check_nodes(results, day, stamp)
        survey_map(results, day, stamp)
        daily_report(results, day, stamp)
        if ready:
            say(f"\nЗавершено о {dt.datetime.now():%H:%M}. "
                + (f"Помилок: {failed}" if failed else "Усі знайдені файли на ПК"))
        say("Дані станції за змістом ще не перевіряються.")
    except KeyboardInterrupt:
        say("\nПЕРЕРВАНО користувачем, копіювання неповне")
        raise
    except Exception as exc:                 # непередбачене: причина має бути у звіті за цю дату
        text = f"обробку дати перервано, перевірено не все ({type(exc).__name__}: {show(str(exc))})"
        say(f"\nПОМИЛКА: {text}")
        results.append(own_block("Програма"))
        not_checked(results[-1], text, 1)
        raise
    finally:
        save_report(report, rows, results, place)
        show_lines("\n" + "\n".join(critical_block(results) + remark_blocks(results)))
        print(f"Звіт: {report}")
        print(f"Звіт з кольорами, відкривається подвійним кліком: {report.with_suffix('.html')}")
        if remove_file(report).exists():
            print(f"ПП на видалення з постплота: {remove_file(report)}")
        if errors_file(report).exists():
            print(f"Ноди з помилками за класами: {errors_file(report)}")
        if beyond_file(report).exists():
            print(f"Точки поза допуском після розбивки: {beyond_file(report)}")
        if count := sum(len(r["critical"]) for r in results):    # видно без прокручування
            show_lines(f"КРИТИЧНИХ ПОМИЛОК: {count}, перелік на початку звіту")
    return results, report


# ---------------------------------------------------------------- кілька дат поспіль

DATE_TEXT = r"\d{4}-\d{1,2}-\d{1,2}|\d{1,2}\.\d{1,2}\.(?:\d{4}|\d\d)"
ALL_DATES = ("всі", "усі", "все", "all")
EXIT = ("в", "вихід", "0", "q", "exit")


def parse_range(text):
    """(з, по) з рядка на зразок «01.12.2026 - 23.12.2026» або None."""
    found = re.fullmatch(rf"(?:з\s+)?({DATE_TEXT})\s*(?:-|–|—|\.\.+|до|по|\s)\s*({DATE_TEXT})",
                         text.strip(), re.I)
    days = [parse_date(part) for part in found.groups()] if found else [None]
    return (min(days), max(days)) if all(days) else None


def named_days(files, root):
    """{дата: [файли]} за датами в назвах, за тим самим правилом, що й відбір за одну дату."""
    today = dt.date.today()
    dated, matchers, days = any_date(today, False), {}, {}
    words = [re.compile(month, re.I) for month in MONTHS]
    for item in files:
        name = date_name(root, item["path"])
        numbers = {int(n) for run in re.findall(r"\d+", name) for size in (1, 2)
                   for n in (run[i:i + size] for i in range(len(run) - size + 1))}
        months = {m for m in range(1, 13) if m in numbers or words[m - 1].search(name)}
        years = {today.year, today.year - 1} | {int(y) for y in re.findall(r"(?=(20\d\d))", name)}
        found = []
        for year in years:
            for month in months:
                for number in numbers:
                    try:
                        day = dt.date(year, month, number)
                    except ValueError:
                        continue
                    if day not in matchers:
                        matchers[day] = date_matcher(day)
                    if matchers[day](name):
                        found.append(day)
        if len(found) > 1 and not dated.search(name):
            # дата без року підходить до кожного року: беремо найближчу до часу зміни файлу
            changed = item["modified"].astimezone().date() if item["modified"] else today
            found = [min(found, key=lambda d: abs(d - changed))]
        for day in found:
            days.setdefault(day, []).append(item)
    return days


def data_days(server, sources):
    """Дати, за які є дані на сервері або на ПК.

    Повертає ({дата: {джерело: [файли сервера]}}, джерела, які не прочитано).
    """
    days, unread = {}, []
    for source in sources:
        name = source["name"]
        print(f"\nПереглядаю: {name}")
        try:
            files, problems = server.walk(source["root"])
            if problems:
                unread.append(f"{name}: не прочитано вкладених шляхів {len(problems)}")
            for day, items in named_days(files, source["root"]).items():
                days.setdefault(day, {})[name] = items
        except (UserError, *NETWORK_ERRORS) as exc:
            unread.append(f"{name}: {show(str(exc))}")
        for folder in source["out"].glob("20??-??-??"):
            day = parse_date(folder.name)
            if day and any(p.is_file() for p in folder.rglob("*")):
                days.setdefault(day, {}).setdefault(name, [])
    return days, unread


def spans(days):
    """Дати коротко: «15.11.2026, 17.11.2026 - 20.11.2026»."""
    groups = []
    for day in sorted(days):
        if groups and (day - groups[-1][1]).days == 1:
            groups[-1][1] = day
        else:
            groups.append([day, day])
    return ", ".join(f"{a:%d.%m.%Y}" + (f" - {b:%d.%m.%Y}" if a != b else "") for a, b in groups)


def empty_days(first, last, days):
    every = (first + dt.timedelta(days=n) for n in range((last - first).days + 1))
    return [day for day in every if day not in days]


def to_download(sources, found, days):
    """Обсяг файлів за дати days, яких на ПК ще немає або які змінилися."""
    total = 0
    for day in days:
        for source in sources:
            for item in found[day].get(source["name"], ()):
                target = local_path(source["out"] / day.isoformat(),
                                    relative_to(source["root"], item["path"]))
                if not target.exists() or difference(target, item):
                    total += item["size"] or 0
    return total


def choose_days(server, sources, limits):
    """Показує знайдені дати й чекає згоди. Повертає (дати, дні без даних) або None."""
    found, unread = data_days(server, sources)
    for text in unread:
        show_lines(f"  ПОМИЛКА, перелік дат може бути неповний. {text}")
    today = dt.date.today()
    if future := [day for day in found if day > today]:
        show_lines(f"  ПОМИЛКА в назвах файлів, дати ще не настали, пропускаю: {spans(future)}")
    while True:
        days = sorted(d for d in found if d <= today and (not limits or limits[0] <= d <= limits[1]))
        if not days:
            show_lines("\n  НЕМАЄ даних " + (f"за {limits[0]:%d.%m.%Y} - {limits[1]:%d.%m.%Y}" if limits
                                            else "за жодну дату"))
            return None
        empty = empty_days(*(limits or (days[0], days[-1])), found)
        print(f"\nДат з даними: {len(days)}, з {days[0]:%d.%m.%Y} по {days[-1]:%d.%m.%Y}")
        for source in sources:
            print(f"  {source['name']}: дат {sum(source['name'] in found[d] for d in days)}")
        if gone := [d for d in days if not any(found[d].values())]:
            print(f"  лише на ПК, на сервері їх уже немає: {spans(gone)}")
        if empty:
            show_lines(f"  НЕМАЄ даних за дні: {spans(empty)}")
        print(f"  завантажити з сервера: {human(to_download(sources, found, days))}, "
              f"вільно на диску: {human(shutil.disk_usage(BASE).free)}")
        print("Дати йдуть від найдавнішої до найновішої, без запитань. Зупинити: Ctrl+C.")
        answer = input("Enter = почати, н = скасувати, або вужчий діапазон "
                       "(ДД.ММ.РРРР - ДД.ММ.РРРР): ").strip().lower()
        if answer in ("", "т", "так", "y", "yes"):
            return days, empty
        if answer in ("н", "ні", "n", "no"):
            return None
        narrow = parse_range(answer)
        if narrow:
            limits = narrow
        else:
            print("Не зрозумів відповідь.")


def day_line(day, results):
    """(чи є критичні помилки, рядок підсумку за дату)."""
    critical = sum(len(r["critical"]) for r in results)
    partial = sum(bool(r["error"] or r["skipped"] or not r["done"]) for r in results)
    notes = sum(len(r["remarks"]) for r in results)
    missing = [r["source"]["name"] for r in results if "files" in r and not r["chosen"] and not r["error"]]
    parts = [f"КРИТИЧНИХ ПОМИЛОК {critical}"] if critical else []
    if missing:
        parts.append(f"немає даних: {', '.join(missing)}")
    parts.append(f"перевірено не все (неповних {partial} з {len(results)})" if partial
                 else "усі передбачені перевірки виконано")
    parts.append(f"зауважень: {notes}" if notes else "зауважень немає")
    return bool(critical), f"  {day:%d.%m.%Y}: {', '.join(parts)}"


def days_summary(days, empty, done, reason):
    """Підсумок по датах: спершу критичне, потім решта."""
    lines = [f"ПІДСУМОК ПО ДАТАХ {days[0]:%d.%m.%Y} - {days[-1]:%d.%m.%Y}: оброблено {len(done)} з {len(days)}"]
    if left := [day for day in days if day not in done]:
        lines.append(f"  ПОМИЛКА, не оброблено дат: {len(left)}. {spans(left)}. {reason}")
        lines.append(f"  Щоб продовжити, введіть діапазон {left[0]:%d.%m.%Y} - {left[-1]:%d.%m.%Y}")
    if empty:
        lines.append(f"  НЕМАЄ даних за дні, звітів за них не буде: {spans(empty)}")
    bad = [line for critical, line in done.values() if critical]
    good = [line for critical, line in done.values() if not critical]
    if bad:
        lines += ["", f"КРИТИЧНІ ПОМИЛКИ Є У ДАТАХ: {len(bad)}", *bad]
    if good:
        lines += ["", f"БЕЗ КРИТИЧНИХ ПОМИЛОК: {len(good)}", *good]
    return lines + ["", rf"Подробиці у звіті за кожну дату: {REPORTS}\<дата>"]


def server_ready(server):
    """Чи відповідає сервер; якщо ні, пробує ще кілька разів з паузами."""
    for pause in (*RECONNECT_MINUTES, None):
        try:
            server.retry(lambda: server.ftp.voidcmd("NOOP"))
            return True
        except (UserError, *NETWORK_ERRORS) as exc:
            show_lines(f"  ПОМИЛКА, сервер недоступний: {show(str(exc))}")
        if pause:
            print(f"  Наступна спроба через {pause} хв")
            time.sleep(pause * 60)
    return False


def process_days(server, sources, days, empty):
    """Обробляє дати поспіль; помилка однієї дати не зупиняє решту."""
    global UNATTENDED
    started, done, reason = dt.datetime.now(), {}, "Програму закрили або перервано"
    path = REPORTS / (f"AUTO_QC_ПІДСУМОК_{days[0].isoformat()}_{days[-1].isoformat()}"
                      f"_{started:%Y%m%d_%H%M%S}.txt")

    def save():
        lines = days_summary(days, empty, done, reason)
        try:
            path.parent.mkdir(parents=True, exist_ok=True)
            path.write_text("\n".join(lines) + "\n", encoding="utf-8-sig")
            path.with_suffix(".html").write_text(as_html(path.stem, lines), encoding="utf-8")
        except OSError as exc:
            show_lines(f"  ПОМИЛКА, підсумок по датах не збережено: {exc}")
        return lines

    UNATTENDED = True
    try:
        for number, day in enumerate(days, 1):
            left = (dt.datetime.now() - started) / (number - 1) * (len(days) - number + 1) if done else None
            print(f"\n{'=' * 70}\nДАТА {number} з {len(days)}: {day:%d.%m.%Y}"
                  + (f", лишилося приблизно {left.total_seconds() / 60:.0f} хв" if left else ""))
            if (free := shutil.disk_usage(BASE).free) < MIN_FREE:
                reason = f"Зупинено: на диску лишилося {human(free)}, треба щонайменше {human(MIN_FREE)}"
                break
            if not server_ready(server):
                reason = "Зупинено: сервер недоступний"
                break
            try:
                results, _ = process_day(server, sources, day)
                done[day] = day_line(day, results)
            except Exception as exc:         # решта дат має бути оброблена
                show_lines(f"  ПОМИЛКА за {day:%d.%m.%Y}: {exc}")
                done[day] = True, (f"  {day:%d.%m.%Y}: КРИТИЧНИХ ПОМИЛОК 1 або більше, обробку перервано "
                                   f"({type(exc).__name__}: {show(str(exc))})")
            save()
    except KeyboardInterrupt:
        reason = "Перервано користувачем"
        raise
    finally:
        UNATTENDED = False
        show_lines("\n" + "=" * 70 + "\n" + "\n".join(save()))
        print(f"Підсумок по датах: {path.with_suffix('.html')}")


def run_days(server, sources, limits):
    """Запуск за діапазон (limits) або за всі дати (None); True, якщо щось оброблено."""
    server.keep_lists, server.lists = True, {}
    try:
        if chosen := choose_days(server, sources, limits):
            process_days(server, sources, *chosen)
        return bool(chosen)
    finally:
        server.keep_lists, server.lists = False, {}


def main():
    global COLORS
    for stream in (sys.stdout, sys.stderr):
        stream.reconfigure(errors="replace")
    COLORS = colors_on()
    print("AUTO_QC: дані з FTP (лише читання)\n")
    server = None
    try:
        cfg = load_config()
        sources = load_sources()
        server = Server(cfg)
        print(f"Підключаюсь до {cfg['host']}:{cfg['port']} "
              "(уперше може тривати до хвилини)...")
        server.connect()
        save_config(cfg)
        maps.offer_pillow(yes)
        print("Підключено, з'єднання зашифроване.\nПапки з sources.json:")
        for source in sources:
            print(f"  {source['name']}: {source['remote_dir']}")
        worked = False                       # чи вже щось оброблено
        while True:
            if worked:                       # тут звичний Enter не має запустити все спочатку
                answer = input("\nГотово. Наступна дата, діапазон або «всі», Enter = вихід: ").strip()
            else:
                print("\nЩо обробити:\n"
                      "  Enter                      усі дати, за які є дані\n"
                      "  01.12.2026 - 24.12.2026    діапазон дат\n"
                      "  24.12.2026                 одна дата\n"
                      "  в                          вихід")
                answer = input("Ваш вибір: ").strip() or ALL_DATES[0]
            if not answer or answer.lower() in EXIT:
                return 0
            if day := parse_date(answer):
                process_day(server, sources, day)
                worked = True
            elif limits := parse_range(answer):
                worked |= run_days(server, sources, limits)
            elif answer.lower() in ALL_DATES:
                worked |= run_days(server, sources, None)
            else:
                print("Не розпізнав. Приклади: 24.12.2026 або 01.12.2026 - 24.12.2026")
    except UserError as exc:
        print(exc)
        return 1
    except NETWORK_ERRORS as exc:
        print(f"Помилка: {show(str(exc))}")
        return 1
    except (KeyboardInterrupt, EOFError):
        print("\nПерервано.")
        return 1
    finally:
        if server:
            server.close()


if __name__ == "__main__":
    sys.exit(main())
