# -*- coding: utf-8 -*-
"""AUTO_QC: копіювання польових даних з FTPS-сервера на ПК за вказану дату,
за діапазон дат або за всі дати, за які є дані.

Сервер використовується для читання: програма фізично не може надіслати команду,
якої немає в READ_ONLY_COMMANDS (видалення, перейменування, створення папок туди не
входять). Єдиний виняток - запис власних файлів розмотки й підмотки у дві папки з UPLOADS.

Дані шукаються у двох папках сервера: remote_dir і mirror_dir із sources.json;
якщо файл є в обох, на ПК іде новіший.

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
import itertools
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
import drilling
import ecowitt
import equipment
import filters
import form
import layout
import maps
import mesa
import nodes
import pairs
import pdf
import receivers
import remarks
import permits
import station
import topo
import xlsx

BASE = Path(__file__).resolve().parent
CONFIG_FILE = BASE / "config.json"       # підключення
SOURCES_FILE = BASE / "sources.json"     # які папки сервера куди копіювати
LISTS_FILE = BASE / "server_lists.json"  # що було в папках сервера минулого разу; можна стерти
REPORTS = BASE / "Logs"                    # звіти про роботу програми, по папці на дату
MAPS = BASE.parent / "04_Maps"            # підкладка і карти, по папці на дату
PHOTOS = BASE.parent / "06_Photo_for_Daily_Report"  # запасні 2-4 фото для дейліка, папка РРРРММДД
TOOL = BASE.parent / "tool"               # файл метеостанцій
TRASH = BASE / "Temp_Deleted"            # замінені файли, по папці на день перенесення
LATEST_NAME = "_ЯКА_КОПІЯ_ОСТАННЯ.txt"   # у папці дня поруч з копіями проєкту MESA
KEEP_DAYS = 10                           # стільки днів вони там зберігаються
KEEP_XPS = 5                             # стільки останніх днів з файлами X лишаються завжди
ASK_ABOVE = 20 * 1024 ** 3               # більший обсяг копіюється лише після згоди
MIN_FREE = 3 * 1024 ** 3                 # якщо місця менше, запуск за кількома датами зупиняється
LIST_MINUTES = 30                        # стільки хвилин такий запуск не перечитує папки сервера
RECONNECT_MINUTES = (1, 5, 10)           # паузи перед новими спробами, коли сервер недоступний
DEFAULTS = {
    "host": "85.209.44.38",
    "port": 2121,
    "user": "QC",
    "tls_mode": "auto",          # auto / explicit / implicit
    "cert_sha256": "",           # заповнюється, якщо ви підтвердили сертифікат
    **ecowitt.DEFAULTS,          # ключі й перелік метеостанцій ecowitt.net
}

READ_ONLY_COMMANDS = {
    "USER", "PASS", "AUTH", "PBSZ", "PROT", "TYPE", "PASV", "EPSV",
    "CWD", "PWD", "MLSD", "LIST", "RETR", "NOOP", "QUIT",
}
# єдині папки сервера, куди програма може класти файли, і єдині назви цих файлів: {вид роботи: (папка, назва)}
UPLOADS = {"fresh": ("/UAGEO QC/002_Skorobagatkivska_3D/03_Quantum®/03_LAY-Out", "LAY-Out"),
           "picked": ("/UAGEO QC/002_Skorobagatkivska_3D/03_Quantum®/04_TURN-Out", "TURN-Out")}
UPLOADED_FILE = BASE / "uploaded.json"   # що програма вже поклала на сервер; чужих файлів вона не замінює
MAX_DEPTH = 20
RETRY_PAUSES = (2, 5, 15, 30)            # секунди перед повторними спробами після обриву зв'язку
NETWORK_ERRORS = (OSError, EOFError, ftplib.Error)


class UserError(Exception):
    """Помилка з готовим поясненням для користувача."""


class ConnectError(UserError):
    """Немає зв'язку із сервером: спробу варто повторити."""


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

def may_upload(path):
    """Чи можна класти на сервер файл path: лише таблиці й карти програми у двох папках з UPLOADS."""
    folder, _, name = path.rpartition("/")
    return any(folder == wire_path(place) and re.fullmatch(rf"{re.escape(stem)}_\d{{8}}\.(xlsx|jpg)", name)
               for place, stem in UPLOADS.values())


class ReadOnlyFTPS(ftplib.FTP_TLS):
    """FTPS-клієнт, який пропускає лише команди читання і запис файлів, дозволених у may_upload."""

    def __init__(self, implicit, context, pin):
        # latin-1 передає байти імен без змін; для показу їх декодує show()
        super().__init__(context=context, timeout=30, encoding="latin-1")
        self.implicit = implicit
        self.pin = pin

    def putcmd(self, line):
        command, _, path = line.partition(" ")
        command = command.upper()
        if command not in READ_ONLY_COMMANDS and not (command == "STOR" and may_upload(path)):
            raise PermissionError(f"Команду {command} заборонено")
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

    def write(self, path, content):
        """Кладе байти content у файл path на сервері."""
        with self.transfercmd("STOR " + path) as conn:
            conn.sendall(content)
            try:
                conn.unwrap()                # без цього деякі сервери вважають файл обірваним
            except OSError:
                pass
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
        self.seen = {}                   # {корінь: (папки, файли)} останнього перегляду
        self.down = False                # зв'язку немає: доки не відновиться, лише по одній спробі
        self.cut = False                 # останню папку прочитано не повністю через обрив зв'язку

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
            raise ConnectError("Не вдалося встановити захищене з'єднання:\n  "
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
        pauses = () if self.down else RETRY_PAUSES
        for number, pause in enumerate((*pauses, None), 2):
            try:
                if self.ftp is None:
                    self.connect()
                done = action()
                self.down = False
                return done
            except ftplib.error_perm:
                raise                      # відмова сервера, повтор не допоможе
            except (ConnectError, *NETWORK_ERRORS):
                if self.ftp:
                    self.ftp.close()
                    self.ftp = None
                if pause is None:
                    self.down = True
                    raise
            print(f"\n  зв'язок обірвався, спроба {number} з {len(pauses) + 1} через {pause} с")
            time.sleep(pause)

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

    def walk(self, root, days=None):
        """(files, problems) для дерева; за потреби з нещодавно прочитаного списку.

        days: потрібні дати. Папки інших дат, відомі й не змінені з минулого разу, не
        перечитуються, їхні файли беруться зі списку на ПК. None: читати все.
        """
        made, covered, files, problems = self.lists.get(root, (None, (), [], []))
        known = covered is None or days is not None and set(days) <= set(covered)
        if (not self.keep_lists or made is None or not known
                or time.monotonic() - made > LIST_MINUTES * 60):
            files, problems = self.read_tree(root, days)
            if self.cut:                 # неповний список не запам'ятовуємо
                self.lists.pop(root, None)
            else:
                self.lists[root] = time.monotonic(), days, files, problems
        return [dict(f) for f in files], list(problems)

    def read_tree(self, root, days=None):
        files, problems, self.cut = [], [], False
        self.seen.pop(root, None)
        opened = []
        memory = load_lists()
        before = memory.get(root, {})
        fresh, foreign = {}, other_days(root, days)
        stack = [(root, 0, None)]
        folders = skipped = 0
        while stack:
            path, depth, changed = stack.pop()
            if foreign and changed and (branch := known_branch(before, path, changed)):
                if all(foreign(folder) for folder in branch):
                    skipped += len(branch)
                    for folder, entry in branch.items():
                        fresh[folder] = entry
                        opened.append(folder)
                        files += known_files(folder, entry)
                    continue
            try:
                entries = self.list_dir(path)
            except (UserError, *NETWORK_ERRORS) as exc:
                if path == root:
                    raise UserError(f"Не вдалося відкрити {show(root)}: {show(str(exc))}")
                problems.append((path, " ".join(str(exc).split())))
                self.cut |= not isinstance(exc, ftplib.error_perm)
                if isinstance(exc, UserError):       # підключення немає, решту папок не прочитати
                    problems += [(rest, "немає зв'язку із сервером") for rest, *_ in stack]
                    break
                continue
            folders += 1
            opened.append(path)
            inside = {"changed": changed, "files": [], "folders": []}
            whole = True                 # папку з незрозумілим вмістом щоразу читаємо заново
            for kind, name, size, modified in entries:
                if kind == "dir" and name.startswith("@"):
                    continue             # службові папки NAS: кошик, знімки
                full = path.rstrip("/") + "/" + name
                seconds = modified.timestamp() if modified else None
                if kind == "file":
                    files.append({"path": full, "size": size, "modified": modified})
                    inside["files"].append([name, size, seconds])
                elif kind == "dir" and depth < MAX_DEPTH:
                    stack.append((full, depth + 1, seconds))
                    inside["folders"].append(name)
                else:
                    problems.append((full, "пропущено (посилання, невідомий тип "
                                           "або завелика вкладеність)"))
                    whole = False
            if whole:
                fresh[path] = inside
            print(f"\r  папок: {folders}, файлів: {len(files)}   ", end="", flush=True)
        print(f"\r  папок прочитано: {folders}, без змін з минулого разу: {skipped}, файлів: {len(files)}"
              if skipped else "")
        memory[root] = {**before, **fresh} if self.cut else fresh
        save_lists(memory)
        files.sort(key=lambda f: f["path"])
        self.seen[root] = opened, files
        return files, problems

    def download(self, item, target):
        """Копіює файл через .part і звіряє розмір."""
        part = target.with_name(target.name + ".part")

        def run():
            with open(part, "wb") as out:
                self.ftp.read("RETR " + item.get("from", item["path"]), out.write)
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

    def upload(self, folder, file):
        """Кладе файл з ПК у папку сервера folder (див. UPLOADS). Повертає, що зроблено.

        Файл з такою назвою замінюється, лише якщо його поклала програма і відтоді ніхто не змінив.
        """
        root = wire_path(folder)
        path, content = f"{root}/{file.name}", file.read_bytes()
        if not may_upload(path):
            raise PermissionError(f"Класти {show(path)} на сервер заборонено")

        def size():
            return next((entry[2] for entry in self.list_dir(root) if entry[:2] == ("file", file.name)), None)
        try:
            memory = json.loads(UPLOADED_FILE.read_text(encoding="utf-8"))
        except (OSError, ValueError):
            memory = {}
        there, known, mark = size(), memory.get(path), hashlib.sha256(content).hexdigest()

        def remember(entry):
            memory[path] = entry
            fresh = UPLOADED_FILE.with_name(UPLOADED_FILE.name + ".new")
            fresh.write_text(json.dumps(memory, ensure_ascii=False, indent=1), encoding="utf-8")
            os.replace(fresh, UPLOADED_FILE)
        if there is not None:
            if not known and there == len(content):
                return "вже на сервері, розмір той самий"    # цей день уже обробили на іншому ПК
            if not known:
                raise UserError("на сервері вже є файл з такою назвою, його клала не ця програма, тому не замінено")
            if known["size"] not in (None, there):
                raise UserError("файл на сервері хтось змінив після програми, тому не замінено")
            if known == {"size": there, "sha256": mark}:
                return "вже на сервері"
        # size None: запис почато, недокладений файл після обриву зв'язку можна замінити
        remember({"size": None, "sha256": mark})
        try:
            self.retry(lambda: self.ftp.write(path, content))
        except ftplib.error_perm:
            remember(known)                  # сервер відмовив, файл не змінено
            raise
        if (got := size()) != len(content):
            raise EOFError(f"на сервері {got} байт замість {len(content)}")
        remember({"size": len(content), "sha256": mark})
        return "замінено на сервері" if there is not None else "покладено на сервер"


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
# active_cover: ПЗ можна відпрацювати, якщо ноди є на стількох % ПП його розстановки
LIMITS = {"source_box": [20, 180], "receiver_radius": 30, "node_radius": 30, "active_cover": 98.5}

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

    Вирішує повна дата найглибшої датованої папки; якщо її немає, повна дата в назві файлу;
    коротка дата (18_12) враховується, лише коли повних немає.
    """
    dated, full, brief = any_date(day, False), date_pattern(day, False), date_pattern(day)

    def matches(name):
        folder = name.rpartition("/")[0]
        # папка 20261209 усередині 20261219 - це дані за 09.12, а не за 19.12
        for part in (*reversed(folder.split("/")), name):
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


# ---------------------------------------------------------------- що вже відомо про папки сервера

def load_lists():
    """{корінь: {папка: {"changed", "files", "folders"}}} з минулих запусків; {} якщо списку немає."""
    try:
        lists = json.loads(LISTS_FILE.read_text(encoding="utf-8"))
        for folders in lists.values():
            for entry in folders.values():
                entry["changed"], entry["folders"], [(n, s, t) for n, s, t in entry["files"]]
        return lists
    except (OSError, ValueError, KeyError, TypeError, AttributeError):
        return {}                        # тоді папки просто читаються повністю


def save_lists(lists):
    part = LISTS_FILE.with_name(LISTS_FILE.name + ".part")
    try:
        part.write_text(json.dumps(lists), encoding="utf-8")
        os.replace(part, LISTS_FILE)
    except OSError as exc:
        print(f"  Список папок сервера не збережено, наступного разу він читатиметься повністю: {exc}")


def known_branch(before, path, changed):
    """{папка: запис} для path і всього в ній; None, якщо щось невідоме або папку змінено."""
    if path not in before or before[path]["changed"] != changed:
        return None
    branch, stack = {}, [path]
    while stack:
        folder = stack.pop()
        if folder not in before:
            return None
        branch[folder] = before[folder]
        stack += [f"{folder}/{name}" for name in before[folder]["folders"]]
    return branch


def known_files(folder, entry):
    return [{"path": f"{folder}/{name}", "size": size,
             "modified": None if seconds is None else dt.datetime.fromtimestamp(seconds, dt.timezone.utc)}
            for name, size, seconds in entry["files"]]


def other_days(root, days):
    """Перевірка: у шляху папки є повна дата і вона не з days. None, якщо потрібні всі дати."""
    if days is None:
        return None
    rules = [(any_date(day, False), date_matcher(day)) for day in days]

    def check(folder):
        name = date_name(root, folder + "/")
        return all(dated.search(name) and not wanted(name) for dated, wanted in rules)
    return check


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


def copy_place(folder, stamp):
    """Вільне місце для нової копії: folder, а якщо її не можна чіпати, то folder_2, folder_3...

    Копію, яку зберігали в MESA або яка зараз відкрита, програма не переносить і не замінює.
    """
    for number in itertools.count(1):
        place = folder if number == 1 else folder.with_name(f"{folder.name}_{number}")
        if not place.exists():
            return place
        if free_copy(place, stamp):
            return place


def free_copy(place, stamp):
    """Переносить застарілу копію в TRASH; False, якщо її зберігали в MESA або вона відкрита."""
    if alternates.saved_later(place):
        say(f"  копію {place.name} зберігали в MESA, її не змінено")
        return False
    probe = place.with_name(f"{place.name}.part_{stamp}_old")
    try:                                      # відкриту папку Windows не дає перейменувати
        os.replace(place, probe)
    except PermissionError:
        say(f"  копія {place.name} зараз відкрита в іншій програмі, її не змінено")
        return False
    os.replace(probe, place)
    set_aside(place, stamp)
    return True


def show_latest(latest, stem, stamp):
    """Прибирає застарілі копії і лишає в папці дня файл LATEST_NAME з назвами останніх.

    latest: [(папка, для кого вона)].
    """
    home, others = latest[0][0].parent, []
    for old in sorted(p for p in home.iterdir() if p.is_dir() and p.name.startswith(stem)):
        if old in [folder for folder, _ in latest] or ".part_" in old.name:
            continue
        if not (old / alternates.MANIFEST).exists() or not free_copy(old, stamp):
            others.append(old.name)           # без опису - папку поклала людина
    text = ["ОСТАННІ КОПІЇ ПРОЄКТУ MESA", ""]
    for folder, purpose in latest:
        text += [f"{purpose}:", f"  {folder.name}", ""]
        say(f"  ОСТАННЯ КОПІЯ, {purpose}: {folder}")
    if others:
        text += ["Старіші папки, програма їх не змінює:", *(f"  {name}" for name in others), ""]
        say(f"  старіші папки, їх не змінено: {', '.join(others)}")
    (home / LATEST_NAME).write_text("\n".join(text), encoding="utf-8-sig")


def filter_guide(copy, home, day, project):
    """Інструкція по фільтрах MESA зі статистикою готової копії, поруч із копіями за цей день."""
    target = home / f"ФІЛЬТРИ_MESA_{day:%d%m%Y}.html"
    try:
        target.write_text(filters.page(copy, day), encoding="utf-8")
        say(f"  Інструкція по фільтрах: {target}")
    except (OSError, ValueError, LookupError, mesa.MesaError) as exc:
        say(f"  ПОМИЛКА, інструкцію по фільтрах не створено: {exc}")
        project["critical"].append((1, f"інструкцію по фільтрах MESA не створено: {exc}"))


def topo_copy(project, staked, root, day, stamp, quantum=None):
    """Копія проєкту MESA з денними топоданими по day в альтернативних координатах.

    root: папка топозагону на ПК; поточними в копії стають координати staked за day.
    У копії також вимкнено випавші ПП, Dead_R містить лише їх, а стан нод є в атрибутах.
    quantum: джерело NodeStatus. Якщо проєкт новіший за MESA у QC, друга копія робиться для неї.
    """
    source, original = project["source"], project["project"]
    if not source["topo_copy"]:
        return
    if not original or not staked:
        say("\nКОПІЯ ПРОЄКТУ MESA З ТОПОДАНИМИ")
        say("  ПОМИЛКА, не створено: " + ("немає придатних файлів RPs_ALL і SPs_ALL топозагону" if original
                                 else no_project(project)))
        return
    stem, saved = f"{original.stem}_TOPO", alternates.version(original)
    home, dropped = source["topo_copy"] / day.isoformat(), project["control"].get("випавші", ({},))[0]
    plan = [(f"{stem}_for_{(saved or 'MESA').replace('.', '_')}",
             f"для MESA {saved or 'тієї версії, що й проєкт'}")]
    if not alternates.opens_in_older(original):
        plan.append((f"{stem}_for_{alternates.OLDER.replace('.', '_')}", f"для MESA {alternates.OLDER}"))
    fresh = [home / f"{name}.part_{stamp}" for name, _ in plan]
    say("\nКОПІЯ ПРОЄКТУ MESA З ТОПОДАНИМИ")
    try:
        history, gaps = topo.history(root, day)
        for kind, points in staked.items():
            history.setdefault(kind, {})[day] = points
        daily_sets, lacks = topo.daily_files(root, day)
        gaps += lacks
        reasons = topo.day_reasons(root / day.isoformat())
        points = history.get("RPs", {})
        sheets = receivers.node_files(quantum and quantum["out"], min(points, default=day), day)
        mark = alternates.fingerprint(original, history, daily_sets, reasons, receivers.inputs(dropped, sheets))
        near = sorted(home.iterdir()) if home.is_dir() else []
        latest = [(next((p for p in near if p.name.startswith(name) and ".part_" not in p.name
                         and alternates.is_current(p, mark)), None), purpose) for name, purpose in plan]
        if all(folder for folder, _ in latest):
            say("  проєкт, топодані і ноди не змінилися, копії вже є")
            show_latest(latest, stem, stamp)
            filter_guide(latest[0][0] / original.name, home, day, project)
            return
        home.mkdir(parents=True, exist_ok=True)
        notes = alternates.create(original, history, daily_sets, reasons, fresh[0], day)
        copy = fresh[0] / original.name
        more, failed = receivers.apply(copy, dropped, sheets, points,
                                       quantum["limits"]["node_radius"] if quantum else 0, day)
        if len(plan) == 1:
            more.append(f"проєкт збережено в MESA {saved}, він відкриється і в {alternates.OLDER}")
        else:
            try:
                alternates.make_older(copy, fresh[1])
            except mesa.MesaError as exc:
                failed.append(f"копію для MESA {alternates.OLDER} не створено: {exc}")
                more.append(f"НЕ ЗРОБЛЕНО: {failed[-1]}")
                del plan[1]
        latest = []
        for (name, purpose), folder in zip(plan, fresh):
            alternates.sign(folder, mark)
            place = copy_place(home / name, stamp)
            os.replace(folder, place)
            latest.append((place, purpose))
        for note in notes + more + gaps:
            say(f"  {note}")
        project["critical"] += [(1, f"копія проєкту MESA з топоданими: {text}") for text in failed]
        show_latest(latest, stem, stamp)
        filter_guide(latest[0][0] / original.name, home, day, project)
    except (OSError, ValueError, OverflowError, LookupError, mesa.MesaError) as exc:
        say(f"  ПОМИЛКА, копію не створено: {exc}")
        project["critical"].append((1, f"копію проєкту MESA з топоданими не створено: {exc}"))
    finally:
        for folder in fresh:
            shutil.rmtree(folder, ignore_errors=True)     # лише власна недороблена папка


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


def check_day_files(results, crew, day):
    """Перший крок перевірки топозагону: денні файли SPs/RPs проти ALL, окремим блоком журналу."""
    block, folder = own_block(topo.DAY_BLOCK), crew["source"]["out"]
    say("\nЗВІРКА ДЕННИХ ФАЙЛІВ SPS/RPS З ALL")
    block["skipped"] = list(crew["broken"])
    if not topo.find_files(folder / day.isoformat())[0] or not (crew["chosen"] or crew["local"]):
        block["skipped"] = block["skipped"] or [f"немає файлів топозагону за {day:%d.%m.%Y}"]
    else:
        try:
            found = topo.day_against_all(folder / day.isoformat(), earlier_topo(folder, day), day)
            block["remarks"], block["info"], block["table"] = found.notes, found.info, found.table
            block["skipped"] += found.skipped
            block["done"], block["against"] = found.done, found.rows
        except (OSError, ValueError, mesa.MesaError) as exc:
            not_checked(block, f"звірку денних файлів з ALL перервано ({exc})", 1)
    for text in block["info"]:
        say(f"  {text}")
    for text in block["remarks"]:
        say(f"  РОЗБІЖНІСТЬ: {text}")
    for text in block["skipped"]:
        say(f"  не звірено: {text}")
    if block["done"] and not block["remarks"]:
        say("  розбіжностей немає" + (" у тому, що звірено" if block["skipped"] else ""))
    results.insert(results.index(crew), block)


def check_topo(results, day, stamp):
    """Перевіряє топозагін і розподіляє ПЗ за межами допуску з проєкту MESA."""
    project = next((r for r in results if r["source"]["sps"]), None)
    crew = next((r for r in results if r["source"]["check"] == "topo"), None)
    if crew:
        check_day_files(results, crew, day)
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
    elif crew and (crew["chosen"] or crew["local"]):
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
    quantum = next((r["source"] for r in results if r["source"]["check"] == "nodes"), None)
    topo_copy(project, staked, crew and crew["source"]["out"], day, stamp, quantum)


def check_nodes(results, day, stamp):
    """Перевіряє, де стоять ноди за файлом NodeStatus: випавші, проєктні й вибиті ПП."""
    crew = next((r for r in results if r["source"]["check"] == "nodes"), None)
    if not crew or not (crew["chosen"] or crew["local"]):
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
                               staked, no_staked, limits["node_radius"])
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
    crew["ready"] = spread.shots if spread else None     # для карти відпрацювання
    crew["laid"] = {n.point for n in placed} if placed else None     # для карти потрав
    crew["staked"] = staked                  # для карт і таблиці розмотки за добу
    crew["placed"] = placed or None          # для звірки втраченого обладнання
    if spread and not spread.shots:
        exc = "жодного ПЗ ще не можна відпрацювати: ноди не покривають розстановку"
        say(f"  активну розстановку не визначено: {exc}")
        crew["skipped"].append(f"активна розстановка і відсотки: {exc}")
        spread = None
    placing = {n.point for group, _, items in found.classes if group == nodes.PLACING
               for n, _ in items or ()}
    if placed:
        if spread:
            crew["spread"] = nodes.spread_counts(spread, placed, placing)     # для дейліка
            crew["active"] = [(live[n].x, live[n].y) for n in spread.points]  # для графіків погоди
        crew["classes"] = ((nodes.spread_lines(spread, crew["spread"], limits["active_cover"])
                            if spread else []) + nodes.class_lines(found))
        crew["errors"] = nodes.error_book(found, staked, spread)
    active = spread and spread.points
    node_map(crew, placed, live, dropped, staked, placing, active, day, stamp)
    layout_map(crew, placed, live, dropped, staked, active, day, stamp)


def node_spread(crew, results, placed, live, day):
    """Активна розстановка за проєктом MESA цього дня; None і запис у звіт, якщо її немає."""
    project = next((r for r in results if r["source"]["sps"]), None)
    try:
        if not project or not project["project"]:
            raise mesa.MesaError(f"немає проєкту MESA за {day:%d.%m.%Y}")
        return nodes.active_spread(project["project"], project["whole"], live,
                                   {n.point for n in placed}, crew["source"]["limits"]["active_cover"])
    except (OSError, ValueError, mesa.MesaError) as exc:
        say(f"  активну розстановку не визначено: {exc}")
        crew["skipped"].append(f"активна розстановка і відсотки: {exc}")
        return None


def node_map(crew, placed, live, dropped, staked, placing, active, day, stamp):
    """Карта стану нод: 04_Maps\\<дата>\\Node_Status_<дата>.jpg."""
    def draw(target):
        return maps.node_map([(n.point, nodes.fail_class(n)) for n in placed], live, dropped,
                             staked, placing, active, MAPS, day, target)
    save_node_map(crew, "стану нод", "Node_Status", draw, placed, live, dropped, day, stamp)


def map_stations(live):
    """({назва: координати} метеостанцій для карти, [рядки для журналу]): із сайту ecowitt.net, інакше з .kmz.

    Станцію, яку сайт ставить далеко від площі, на карті показати ніде: пишемо про неї в журнал.
    """
    places, notes = ecowitt.positions(load_config())
    if not places:
        stations, reason = maps.read_stations(TOOL)
        return stations, notes + [f"УВАГА, метеостанції взято з файлу .kmz, не з сайту{': ' + reason if reason else ''}"]
    xs, ys = zip(*(p[:2] for p in live.values()))
    stations = {}
    for name, (latitude, longitude) in places.items():
        x, y = maps.utm36(longitude, latitude)
        if min(xs) - 1000 < x < max(xs) + 1000 and min(ys) - 1000 < y < max(ys) + 1000:
            stations[name] = x, y
        else:
            notes.append(f"УВАГА, метеостанції {name} немає на карті: на ecowitt.net її координати далеко від площі "
                         f"робіт ({latitude:.4f}, {longitude:.4f}), виправте їх на сайті")
    return stations, notes


def layout_map(crew, placed, live, dropped, staked, active, day, stamp):
    """Карта розстановки обладнання: 04_Maps\\<дата>\\Layout_Progress_<дата>.jpg."""
    def draw(target):
        yesterday = day - dt.timedelta(days=1)
        before, reason = nodes.yesterday_nodes(crew["source"]["out"] / yesterday.isoformat(),
                                               yesterday)
        if before is None:
            work, notes = None, []
            crew["critical"].append((1, f"карта розстановки обладнання без роботи за добу: {reason}"))
        else:
            work, notes = nodes.day_work(placed, before, day)
            crew["work"] = work              # для дейліка
            crew["before"] = before          # які ноди зібрали за добу
        stations, said = map_stations(live)
        notes = said + notes
        if not stations:
            crew["critical"].append((1, "карта розстановки обладнання без метеостанцій: немає ні координат "
                                        "з ecowitt.net, ні файлу .kmz"))
        return maps.layout_map({n.point for n in placed}, work, live, dropped, staked, active,
                               stations, MAPS, day, target) + notes
    save_node_map(crew, "розстановки обладнання", "Layout_Progress", draw, placed, live, dropped,
                  day, stamp)


def day_layout(server, results, day, stamp):
    """Розмотка й підмотка за добу для Quantum: таблиця і карта кожної на ПК та на сервері, див. UPLOADS.

    Роботу за добу вже порахувала layout_map, ті самі числа йдуть у дейлік. Потім звірка
    з добовим звітом Quantum.
    """
    crew = next((r for r in results if r["source"]["check"] == "recording"), None)
    quantum = next((r for r in results if r["source"]["check"] == "nodes"), {})
    if not crew:
        return
    say("\nРОЗМОТКА Й ПІДМОТКА ЗА ДОБУ")
    if quantum.get("work") is None:          # чому, вже є в критичних помилках
        reason = f"немає придатних NodeStatus за {day:%d.%m.%Y} і за вчора"
        say(f"  ПОМИЛКА, не зроблено: {reason}")
        not_checked(crew, f"розмотку й підмотку за добу не пораховано: {reason}")
        return
    control = next((r["control"] for r in results if r["source"]["sps"]), {})
    live, dropped = (control[k][0] if k in control else None for k in ("живі", "випавші"))
    placed, staked, work = quantum["placed"], quantum["staked"], quantum["work"]
    home, ready = crew["source"]["out"].parent, []

    def make(kind, suffix, what, write):
        folder, stem = UPLOADS[kind]
        target = home / folder.rpartition("/")[2] / f"{stem}_{day:%Y%m%d}{suffix}"
        fresh = target.with_name(f"{target.name}.part_{stamp}")
        try:
            target.parent.mkdir(parents=True, exist_ok=True)
            for note in write(fresh) or ():
                say(f"  {note}")
            replace_file(fresh, target, stamp)
            say(f"  {what}: {len(work[kind])}. {target}")
            ready.append((folder, target))
        except (OSError, ValueError, KeyError, maps.MapError, mesa.MesaError) as exc:
            say(f"  ПОМИЛКА, {what.lower()}: не зроблено: {exc}")
            crew["critical"].append((1, f"{what.lower()}: не зроблено: {exc}"))
        finally:
            fresh.unlink(missing_ok=True)

    def draw(kind, view):
        def write(target):
            if live is None or dropped is None:
                raise maps.MapError("немає списків живих і випавших ПП від QC")
            return maps.daily_map(view, set(work[kind]), live, dropped, staked, MAPS, day, target)
        return write
    for kind, view, crowd in (("fresh", "LAY", placed), ("picked", "TURN", quantum["before"])):
        name = layout.WORKS[kind][0]
        make(kind, ".xlsx", f"{name}, таблиця",
             lambda target: xlsx.write(target, layout.table(kind, crowd, work[kind], staked, live)))
        make(kind, ".jpg", f"{name}, карта", draw(kind, view))
    upload_layout(server, crew, ready, day)
    compare_layout(crew, quantum, work, day)


def upload_layout(server, crew, ready, day):
    """Кладе готові файли на сервер, якщо це ввімкнено в sources.json (upload_since)."""
    since = crew["source"]["upload_since"]
    if not since or day < since:
        say("  на сервер не кладу: " + (f"лише дати з {since:%d.%m.%Y}" if since else
                                         "у sources.json немає upload_since"))
        return
    for folder, file in ready:
        try:
            say(f"  {file.name}: {server.upload(folder, file)}, {folder.rpartition('/')[2]}")
        except (UserError, *NETWORK_ERRORS) as exc:
            text = f"{file.name} не покладено на сервер: {show(str(exc))}"
            say(f"  ПОМИЛКА, {text}")
            crew["critical"].append((1, text))


def compare_layout(crew, quantum, work, day):
    """Звіряє добову роботу за NodeStatus з добовим звітом Quantum; зауваження йдуть у файл для Quantum."""
    say("  Звірка з добовим звітом Quantum")
    try:
        path, dated = cumulative_file(crew["source"]["out"] / day.isoformat(), day, layout.is_report)
        report = layout.read(path, day) if path and dated >= day else None
    except Exception as exc:                 # пошкоджений чи незнайомий файл не зупиняє решту
        say(f"    ПОМИЛКА, звіт не прочитано: {type(exc).__name__}: {exc}")
        not_checked(crew, f"добовий звіт Quantum не прочитано ({type(exc).__name__}: {exc})", 1)
        return
    if report is None:
        text = f"добову роботу не звірено: немає звіту Quantum за {day:%d.%m.%Y}"
        say(f"    {text}")
        if text not in crew["skipped"]:
            crew["skipped"].append(text)
        return
    found, lines = layout.compare(work, report, day)
    say(f"    {path.name}")
    for line in lines:
        say(f"    {line}")
    quantum["remarks"] += found.notes
    quantum["table"] += found.table
    quantum["skipped"] += found.skipped
    crew["info"] += lines
    crew["done"] = True


def check_equipment(results, day, stamp):
    """Перелік втрат від Quantum: звірка і карта 04_Maps\\<дата>\\Lost_Equipment_<дата>.jpg."""
    crew = next((r for r in results if r["source"]["check"] == "equipment"), None)
    if not crew:
        return
    say("\nПЕРЕЛІК ВТРАЧЕНОГО ОБЛАДНАННЯ")
    try:
        path, dated = cumulative_file(crew["source"]["out"] / day.isoformat(), day, equipment.is_list)
        if not path:
            say(f"  не перевірено, карти немає: немає переліку за {day:%d.%m.%Y}")
            not_checked(crew, f"втрачене обладнання: немає переліку за {day:%d.%m.%Y}")
            return
        items, bad, apart = equipment.read(path)
    except Exception as exc:                 # пошкоджений чи незнайомий файл не зупиняє решту
        say(f"  ПОМИЛКА: перелік не прочитано: {type(exc).__name__}: {exc}")
        not_checked(crew, f"перелік втрат не прочитано ({type(exc).__name__}: {exc})", 1)
        return
    say(f"  Файл: {path.name}, записів: {len(items)}")
    quantum = next((r for r in results if r["source"]["check"] == "nodes"), None)
    target = quantum if quantum and quantum.get("placed") else crew     # зауваження йдуть у файл для Quantum
    if bad:
        target["remarks"].append(f"{path.name}: не зрозуміло ПП або дату, не враховано: {'; '.join(bad)}")
    if apart:
        crew["info"].append(f"{path.name}, аркуш Lost: записів {apart}, номерів ПП там немає, на карту не внесено")
    if dated < day:
        crew["remarks"].append(f"переліку втрат за {day:%d.%m.%Y} немає, взято за {dated:%d.%m.%Y}: "
                               "втрат за добу може бракувати, у дейлік їх не внесено")
    project = next((r for r in results if r["source"]["sps"]), None)
    control = project["control"] if project else {}
    live, dropped = (control[k][0] if k in control else None for k in ("живі", "випавші"))
    if live is None or dropped is None:
        say("  ПОМИЛКА, не перевірено: немає списків живих і випавших ПП від QC")
        not_checked(crew, "втрачене обладнання: немає списків живих і випавших ПП від QC", 1)
        return
    before, no_before = None, "немає папки Quantum"
    if quantum:
        yesterday = day - dt.timedelta(days=1)
        before, no_before = nodes.yesterday_nodes(quantum["source"]["out"] / yesterday.isoformat(), yesterday)
    found = equipment.check(items, day, quantum and quantum.get("placed"), before, no_before,
                            live.keys() | dropped.keys())
    target["remarks"] += found.notes
    target["table"] += found.table
    target["skipped"] += found.skipped
    say(f"  зауважень: {len(found.notes)}")
    if dated >= day:
        crew["losses"] = equipment.by_days(items, day)      # для дейліка
    crew["done"] = True

    def draw(target):
        return maps.lost_map(equipment.on_day(items, day), live, dropped, None, MAPS, day, target)
    save_map(crew, "втраченого обладнання", "Lost_Equipment", draw, live, dropped, day, stamp)


def save_node_map(crew, what, name, draw, placed, live, dropped, day, stamp):
    """Карта нод; без придатного NodeStatus її не будуємо."""
    if not placed:                           # про сам файл критична помилка вже є
        say(f"\nКАРТА {what.upper()}\n  ПОМИЛКА, не побудовано: немає придатного NodeStatus "
            f"за {day:%d.%m.%Y}")
        return
    save_map(crew, what, name, draw, live, dropped, day, stamp)


def save_map(crew, what, name, draw, live, dropped, day, stamp):
    """Малює карту draw(файл) і ставить її на місце попередньої."""
    say(f"\nКАРТА {what.upper()}")
    target = MAPS / day.isoformat() / f"{name}_{day.isoformat()}.jpg"
    fresh = target.with_name(f"{target.name}.part_{stamp}")
    try:
        if live is None or dropped is None:
            raise maps.MapError("немає списків живих і випавших ПП від QC")
        for note in draw(fresh):
            say(f"  {note}")
        replace_file(fresh, target, stamp)
        say(f"  Карта: {target}")
        crew.setdefault("maps", {})[name] = target       # для файлів зауважень
    except (OSError, ValueError, KeyError, maps.MapError, mesa.MesaError) as exc:
        say(f"  ПОМИЛКА, карту не побудовано: {exc}")
        crew["critical"].append((1, f"карту {what} не побудовано: {exc}"))
    finally:
        fresh.unlink(missing_ok=True)        # лише власний недороблений файл


def check_station(results, day, stamp):
    """Відпрацьовані ПЗ за рапортами Observer і карта 04_Maps\\<дата>\\Recording_Progress_<дата>.jpg.

    Готовий до відпрацювання ПЗ: активний у проєкті MESA за цю дату, ще не відпрацьований, і
    ноди стоять щонайменше на active_cover % проєктних ПП його розстановки.
    """
    crew = next((r for r in results if r["source"]["check"] == "station"), None)
    if not crew:
        return
    project = next((r for r in results if r["source"]["sps"]), None)
    quantum = next((r for r in results if r["source"]["check"] == "nodes"), {})
    control = project["control"] if project else {}
    live, dropped = (control[k][0] if k in control else None for k in ("живі", "випавші"))
    say("\nПЕРЕВІРКА СЕЙСМОСТАНЦІЇ")
    try:
        record = station.history(crew["source"]["out"], day)
    except (OSError, ValueError) as exc:
        say(f"  ПОМИЛКА: {exc}")
        not_checked(crew, f"рапорти Observer не прочитано ({exc})", 1)
        return
    if crew.get("lacking"):                  # замале число за проєкт гірше за відсутнє
        say(f"  ПОМИЛКА, карту не побудовано: дані за проєкт неповні, {crew['lacking']}")
        return
    today = record.shots.get(day)
    before = {n: shot for date, shots in record.shots.items() if date != day
              for n, shot in shots.items()}
    crew["shots"] = {*before, *(today or ())}            # для карти потрав
    planned = ({p.number: p for p in project["whole"]["S"] if p.active}
               if project and project["whole"] else None)
    crew["critical"] += [(1, text) for text in record.errors]
    crew["info"] += record.notes
    crew["history"] = record.shots           # для дейліка
    crew["done"] = today is not None
    if today is not None and not today and not record.errors:
        crew["info"].append("рапорту Observer за цей день немає або в ньому немає робочих записів, "
                            "тому відпрацьовано за добу 0")
    if gaps := [d for d in record.absent if d != day]:
        crew["critical"].append((0, "немає даних станції за " + ", ".join(f"{d:%d.%m}" for d in gaps)
                                 + ": «відпрацьовано за проєкт» може бути неповним"))
    if planned and (alien := {**before, **(today or {})}.keys() - planned.keys()):
        crew["remarks"].append(f"відпрацьовані ПЗ, не активні в проєкті MESA: {maps.listed(alien, 30)}")
    ready = quantum.get("ready")
    if not planned:
        crew["skipped"].append(f"проєктні ПЗ і готові до відпрацювання: немає проєкту MESA за {day:%d.%m.%Y}")
    elif ready is None:
        crew["skipped"].append("готові до відпрацювання ПЗ: немає активної розстановки за цей день")
    else:                                    # для дейліка, те саме число, що на карті
        kinds = [maps.group_of("SPs", planned[n].code) for n in planned.keys() & set(ready) - crew["shots"]]
        crew["open"] = {kind: kinds.count(kind) for kind in ("S", "E")}

    def draw(target):
        return maps.recording_map(before, today, planned, ready, live, dropped, MAPS, day, target)
    save_map(crew, "прогресу відпрацювання", "Recording_Progress", draw, live, dropped, day, stamp)


def cumulative_file(folder, day, fits):
    """(накопичувальний файл у папці дня, його дата) або (None, None): за цей день, інакше найближчий."""
    paths = [p for p in folder.rglob("*") if p.is_file() and fits(p.name)]
    items = [{"path": "/" + p.relative_to(folder).as_posix().encode("utf-8").decode("latin-1"), "file": p,
              "modified": dt.datetime.fromtimestamp(p.stat().st_mtime, dt.timezone.utc)} for p in paths]
    days = named_days(items, "")
    if not days:                             # дати в назві немає: відібрано за часом зміни
        return (max(paths, key=lambda p: p.stat().st_mtime), day) if paths else (None, None)
    near = min(days, key=lambda d: (d < day, abs(d - day)))
    return max((item["file"] for item in days[near]), key=lambda p: p.stat().st_mtime), near


def check_drilled_places(crew, results, days, dated, day):
    """Координати у файлі буріння проти топозагону; допуск той самий, що для ПЗ уздовж лінії."""
    survey = next((r for r in results if r["source"]["check"] == "topo" and "out" in r["source"]), None)
    project = next((r for r in results if r["source"]["sps"]), None)
    staked = drilling.positions(survey["source"]["out"], max(day, dated)) if survey else {}
    if not staked:
        crew["skipped"].append("координати пробурених ПЗ: немає файлів SPs топозагону")
        return
    limit = (project["source"] if project else {"limits": LIMITS})["limits"]["source_box"][0]
    stale, moved, absent, slight = drilling.check(days, day, staked, limit)
    crew["places"] = stale, moved, absent, limit
    for title, items in ((f"у файлі буріння інші координати, ніж у топозагону, понад {limit} м", stale),
                         (f"перекоординовані топозагоном після буріння понад {limit} м", moved)):
        if items:
            crew["remarks"].append(f"{title}: {len(items)}. " + ", ".join(
                f"{mesa.label(s.number)} на {s.away:.0f} м" for s in items[:10]))
            crew["table"] += [(title, mesa.label(s.number), f"{s.away:.1f} м; пробурено {s.day:%d.%m.%Y}; "
                               f"нові координати топозагону за {s.new:%d.%m.%Y}") for s in items]
    if absent:
        title = "пробурені ПЗ, яких немає у файлах топозагону"
        crew["remarks"].append(f"{title}: {len(absent)}. {', '.join(map(mesa.label, absent[:10]))}")
        crew["table"] += [(title, mesa.label(n), "") for n in absent]
    if slight:
        crew["info"].append(f"координати пробурених ПЗ відрізняються від топозагону на {topo.NOTICE}-{limit} м: "
                            f"{slight}, у межах допуску")


def check_drilling(results, day, stamp):
    """Файл бурового загону і карта 04_Maps\\<дата>\\Drilling_Progress_<дата>.jpg."""
    crew = next((r for r in results if r["source"]["check"] == "drilling"), None)
    if not crew:
        return
    say("\nПЕРЕВІРКА БУРІННЯ")
    try:
        path, dated = cumulative_file(crew["source"]["out"] / day.isoformat(), day, drilling.is_report)
        if not path:
            say(f"  ПОМИЛКА, карту не побудовано: немає файлу буріння за {day:%d.%m.%Y}")
            not_checked(crew, f"карту буріння не побудовано: немає файлу буріння за {day:%d.%m.%Y}")
            return
        days, errors, notes = drilling.read(path)
    except Exception as exc:                 # пошкоджений чи незнайомий файл не зупиняє решту
        say(f"  ПОМИЛКА: файл буріння не прочитано: {type(exc).__name__}: {exc}")
        not_checked(crew, f"файл буріння не прочитано ({type(exc).__name__}: {exc})", 1)
        return
    crew["critical"] += [(1, text) for text in errors]
    crew["info"] += notes
    if not days:
        not_checked(crew, f"у файлі {path.name} немає жодного пробуреного ПЗ", 1)
        return
    crew["drilled"] = drilling.Known(path.name, dated, days, notes)     # для дейліка й файлу зауважень
    say(f"  Файл: {path.name}, за {dated:%d.%m.%Y}, останнє буріння в ньому {max(days):%d.%m.%Y}")
    if dated < day:                          # скільки пробурено після дати файла, невідомо
        crew["critical"].append((0, f"немає файлу буріння за {day:%d.%m.%Y}, останній за {dated:%d.%m.%Y}: "
                                    "пробурене за добу невідоме, за проєкт може бути неповним"))
        days[day] = days.get(day)
    elif day not in days:
        crew["info"].append(f"у файлі буріння немає записів за {day:%d.%m.%Y}, пробурено за добу 0")
    project = next((r for r in results if r["source"]["sps"]), None)
    survey = next((r for r in results if r["source"]["check"] == "station"), {})
    control = project["control"] if project else {}
    live, dropped = (control[k][0] if k in control else None for k in ("живі", "випавші"))
    planned = ({p.number: p for p in project["whole"]["S"] if p.active}
               if project and project["whole"] else None)
    if not planned:
        crew["skipped"].append(f"проєктні вибухові ПЗ і залишок: немає проєкту MESA за {day:%d.%m.%Y}")
    check_drilled_places(crew, results, days, dated, day)
    if alien := [n for d, holes in days.items() if d <= day for n in holes or () if planned
                 and (n not in planned or maps.group_of("SPs", planned[n].code) != "E")]:
        title = "пробурені ПЗ, які в проєкті MESA не вибухові"
        crew["remarks"].append(f"{title}: {len(alien)}. {', '.join(map(mesa.label, alien[:10]))}")
        crew["table"] += [(title, mesa.label(n), f"код {planned[n].code}" if n in planned else "не активний")
                          for n in alien]
    if survey.get("shots") is None:
        crew["skipped"].append("недобурені, які вже відпрацьовано: немає рапортів сейсмостанції")
    crew["done"] = True

    def draw(target):
        return maps.drilling_map(days, planned, survey.get("shots") or (), live, dropped, MAPS, day, target)
    save_map(crew, "прогресу буріння", "Drilling_Progress", draw, live, dropped, day, stamp)


def permit_map(results, day, stamp):
    """Карта потрав: 04_Maps\\<дата>\\Land_Access_<дата>.jpg, статуси з папки 04_Maps\\00_Potravy.

    Без нод чи рапортів станції за цей день карту не будуємо: вона показала б, що там нічого
    не розмотано або не відпрацьовано.
    """
    project = next((r for r in results if r["source"]["sps"]), None)
    laid = next((r.get("laid") for r in results if r["source"]["check"] == "nodes"), None)
    crew = next((r for r in results if r["source"]["check"] == "station"), {})
    shots = crew.get("shots")
    control = project["control"] if project else {}
    live, dropped = (control[k][0] if k in control else None for k in ("живі", "випавші"))
    block = own_block("Карта потрав")
    results.append(block)
    folder = MAPS / permits.FOLDER
    path, reason, notes = permits.find_file(folder, day)
    block["remarks"] += notes
    early = reason.startswith(permits.TOO_EARLY)
    if path:
        lacks = [text for text, found in (("проєкту MESA", project and project["whole"]),
                                          ("придатного NodeStatus", laid),
                                          ("даних сейсмостанції", shots is not None)) if not found]
        if lacks:
            path, reason = None, f"немає {', '.join(lacks)} за {day:%d.%m.%Y}"
    if not path:
        say(f"\nКАРТА ПОТРАВ\n  {'Не побудовано' if early else 'ПОМИЛКА, не побудовано'}: {reason}")
        not_checked(block, f"карту не побудовано: {reason}" if early else reason,
                    None if early else 0 if reason.startswith("немає") else 1)
        return
    planned = {p.number: p for p in project["whole"]["S"] if p.active}

    def draw(target):
        statuses = permits.with_changes(permits.read_statuses(path), folder)
        lines = permits.permit_map(statuses, planned, live, dropped, laid, shots,
                                   permits.read_allowed(folder), MAPS, day, target)
        block["info"] += lines
        return lines
    save_map(block, "потрав", "Land_Access", draw, live, dropped, day, stamp)
    block["done"] = not block["critical"]
    if not block["done"]:
        block["skipped"].append("карту потрав не побудовано")
    elif not crew["done"]:
        block["critical"].append((0, f"немає даних станції за {day:%d.%m.%Y}: відпрацьовані ПЗ "
                                     "на карті потрав можуть бути неповні"))


def day_photos(server, source, day, stamp, rows):
    """Фото для дейліка за дату: [файли на ПК] з папки сервера, інакше запасна папка на ПК.

    Дата береться з назви папки чи файлу, а якщо там дат немає, то з часу зміни на сервері.
    """
    spare = PHOTOS / f"{day:%Y%m%d}"
    if not source:
        return spare
    say("\nФОТО ДЛЯ ДЕЙЛІКА")
    folder, problems, files = source["out"] / day.isoformat(), [], []
    try:
        files, problems = source_files(server, source, [day])
    except (UserError, *NETWORK_ERRORS) as exc:
        problems = [(source["root"], show(str(exc)))]
    wanted, dated, chosen, undated, foreign = date_matcher(day), any_date(day), [], [], []
    for item in files:
        name = date_name(source["root"], item["path"])
        if wanted(name):
            item["why"] = "дата в назві"
        elif modified_on(item, day) and not dated.search(name):
            item["why"] = "час зміни на сервері"
        else:
            continue
        if extension(item["path"]) not in form.PICTURES:
            if extension(item["path"]) not in (".db", ".ini"):   # службові файли Windows
                foreign.append(show(name))
        else:
            (chosen if item["why"] == "дата в назві" else undated).append(item)
    if undated and not chosen:
        chosen = undated
        say(f"  УВАГА, у назвах фото немає дати, взято завантажені {day:%d.%m.%Y}: перевірте, чи це фото за цей день")
    if foreign:
        say(f"  УВАГА, не фото jpg чи png, пропущено: {'; '.join(foreign[:5])}"
            + (f" та ще {len(foreign) - 5}" if foreign[5:] else ""))
    chosen.sort(key=lambda item: form.photo_order(show(item["path"])))
    if chosen[form.PHOTO_LIMIT:]:
        say(f"  УВАГА, на сервері {len(chosen)} фото, беру перші {form.PHOTO_LIMIT} за назвою")
        chosen = chosen[:form.PHOTO_LIMIT]
    for path, reason in problems[:3]:
        say(f"  УВАГА, не прочитано {show(path)}: {show(reason)}")
    ready = []
    if chosen:
        result = {"source": source, "chosen": chosen, "problems": problems, "info": [], "critical": []}
        try:
            copy_files(server, result, day, stamp, rows)
        except OSError as exc:
            say(f"  УВАГА, фото не скопійовано: {exc}")
        for text in result["info"]:
            say(f"  {text}")
        ready = [p for item in chosen
                 if (p := local_path(folder, relative_to(source["root"], item["path"]))).is_file()]
    elif problems and folder.is_dir():          # сервер не прочитано: беремо скопійоване раніше
        ready = sorted((p for p in folder.rglob("*") if p.suffix.lower() in form.PICTURES),
                       key=lambda p: form.photo_order(p.relative_to(folder).as_posix()))
    if ready:
        return ready
    say(f"  фото за {day:%d.%m.%Y} із сервера не отримано, дивлюся запасну папку {spare}")
    return spare


def nodes_since(day):
    """З якої дати потрібні NodeStatus: з дати шаблону, бо дні після неї ще вносити, або вчорашній."""
    before = day - dt.timedelta(days=1)
    try:
        return min(daily.find_base(day)[3], before)
    except (OSError, ValueError, mesa.MesaError):
        return before                        # про шаблон напише сам дейлік


def earlier_items(source, day, files):
    """{попередня дата: [файли сервера]}, без яких числа за проєкт і робота за добу неповні.

    Станція: рапорти Observer за всі дні; де їх немає, один найменший файл показує, що день був.
    Quantum: NodeStatus за вчора і за дні від дати шаблону. Топозагін: файли пунктів за всі дні.
    """
    kind, found = source["check"], {}
    since = nodes_since(day) if kind == "nodes" else dt.date.min
    for date, items in named_days(files, source["root"]).items():
        if not since <= date < day:
            continue
        named = [(show(item["path"]).rpartition("/")[2], item) for item in items]
        if kind == "station":
            chosen = [item for name, item in named if re.search(r"observer.*\.txt$", name, re.I)]
            if not chosen:                   # записи Segd без рапорту: про це скаже перевірка станції
                records = [item for name, item in named if name.lower().endswith(".segd")]
                chosen = sorted(records or items, key=lambda item: item["size"] or 0)[:1]
        else:
            rule = nodes.NAME if kind == "nodes" else topo.STAKED_NAME
            chosen = [item for name, item in named if rule.match(name)]
        if chosen:
            found[date] = chosen
    return found


def earlier_days(server, results, day, stamp, rows):
    """Довантажує потрібні попередні дні, щоб одна дата на новому ПК рахувалася так само, як діапазон.

    Дні, які є на сервері, а взяти їх не вдалося, записує в result["lacking"]: чисел за проєкт
    без них не показуємо.
    """
    say("\nПОПЕРЕДНІ ДНІ")
    for result in results:
        source = result["source"]
        if source["check"] not in EARLIER:
            continue
        files = result["files"]
        if not files:                        # сервер не прочитано: дати беремо з останнього списку
            known, files = load_lists(), []
            for root in filter(None, (source["root"], source["mirror"])):
                files += [{**f, "path": source["root"].rstrip("/") + "/" + relative_to(root, f["path"])}
                          for folder, entry in known.get(root, {}).items() for f in known_files(folder, entry)]
            files = list({f["path"]: f for f in files}.values())
        wanted, lacking = earlier_items(source, day, files), []

        def copies(date, item):              # на ПК файл міг лягти з іншої з двох папок сервера
            name = local_path(Path(), show(item["path"]).rpartition("/")[2]).name.lower()
            return [p for p in (source["out"] / date.isoformat()).rglob("*") if p.is_file() and p.name.lower() == name]

        def is_fresh(date, item):
            ready = copies(date, item)
            return ready and (source["check"] == "topo" or any(not difference(p, item) for p in ready))
        for date, items in sorted(wanted.items()):
            here = source["out"] / date.isoformat()
            if source["check"] == "station" and not re.search(r"observer.*\.txt$", show(items[0]["path"]), re.I) \
                    and any(p.is_file() for p in here.rglob("*")):
                continue                     # рапорту за цей день немає, а що день був, уже видно
            fresh = [{**item, "why": "для чисел за проєкт"} for item in items if not is_fresh(date, item)]
            if fresh and result["files"]:
                part = {**result, "chosen": fresh, "info": [], "critical": []}
                try:
                    copy_files(server, part, date, stamp, rows)
                except (UserError, *NETWORK_ERRORS) as exc:
                    say(f"  ПОМИЛКА, {source['name']} за {date:%d.%m.%Y}: {show(str(exc))}")
                result["info"] += [f"{date:%d.%m.%Y}: {text}" for text in part["info"]]
                result["critical"] += part["critical"]
            if not all(copies(date, item) for item in items):
                lacking.append(date)
        if not wanted and (result["error"] or result["problems"]) and not any(
                folder.name < day.isoformat() for folder in source["out"].glob("20??-??-??")):
            result["lacking"] = "папку на сервері не прочитано, а на ПК попередніх днів немає"
        elif lacking:
            result["lacking"] = "не довантажено " + ", ".join(f"{date:%d.%m}" for date in lacking)
        if reason := result.get("lacking"):
            say(f"  ПОМИЛКА, {source['name']}: {reason}")
            not_checked(result, f"дані за попередні дні неповні: {reason}. {EARLIER[source['check']]}. "
                                "Запустіть цю дату ще раз", 0)
        else:
            say(f"  {source['name']}: потрібні попередні дні є на ПК, днів {len(wanted)}")


def gap_work(source):
    """Функція: дата -> робота з нодами за той день або None, якщо немає NodeStatus за нього чи за день до."""
    def work(date):
        days = date, date - dt.timedelta(days=1)
        now, before = (nodes.yesterday_nodes(source["out"] / d.isoformat(), d)[0] for d in days)
        return nodes.day_work(now, before, date)[0] if now and before else None
    return work


def daily_report(results, day, stamp, photos):
    """Щоденний звіт: дані дня у вкладці «Заповнювати», карти, фото і графіки.

    photos: папка з фото дня або список файлів.
    """
    crew = next((r for r in results
                 if r["source"]["check"] == "topo" and (r["chosen"] or r.get("local"))), None)
    if not crew:
        say(f"\nЩОДЕННИЙ ЗВІТ\n  ПОМИЛКА, не створено: немає даних топозагону за {day:%d.%m.%Y}")
        return
    say("\nЩОДЕННИЙ ЗВІТ")
    if lacks := [f"{r['source']['name']}, {r['lacking']}" for r in results
                 if r.get("lacking") and r["source"]["check"] in ("station", "nodes")]:
        say(f"  ПОМИЛКА, не створено: дані за проєкт неповні ({'; '.join(lacks)}). Запустіть цю дату ще раз")
        return
    try:
        holes = next((r.get("drilled") for r in results if r["source"]["check"] == "drilling"), None)
        nodes_crew, shots_crew = (next((r for r in results if r["source"]["check"] == kind), {})
                                  for kind in ("nodes", "station"))
        project = next((r for r in results if r["source"]["sps"]), {})
        live = project.get("control", {}).get("живі", (None,))[0]
        planned = {"BE4": live and len(live)}
        if project.get("whole"):                # проєктні ПП і ПЗ, ті самі, що на картах
            groups = [maps.group_of("SPs", p.code) for p in project["whole"]["S"] if p.active]
            planned |= {"BK2": len(groups) - groups.count("E"), "BJ2": groups.count("E")}
        field = {"config": load_config(), "maps": MAPS / day.isoformat(), "photos": photos,
                 "work": nodes_crew.get("work"),
                 "gap_work": gap_work(nodes_crew["source"]) if nodes_crew else None, "history": shots_crew.get("history"),
                 "planned": planned, "dropped": project.get("control", {}).get("випавші", ({},))[0],
                 "spread": nodes_crew.get("spread"), "active": nodes_crew.get("active"),
                 "contour": maps.read_zones(MAPS / "00_Zones")[0].get("01_Contour"), "open": shots_crew.get("open"),
                 "finished": shots_crew.get("shots"),
                 "losses": next((r.get("losses") for r in results if r["source"]["check"] == "equipment"), None),
                 "meteo": shots_crew and shots_crew["source"]["out"] / day.isoformat()}
        book, notes = daily.fill(crew["source"]["out"] / day.isoformat(), day, stamp, set_aside, holes, field)
        for note in notes:
            say(f"  {note}")
        print("  роблю PDF...")
        for note in pdf.update(book, set_aside, stamp):
            say(f"  {note}")
    except PermissionError as exc:
        say(f"  ПОМИЛКА, дейлік не оновлено: немає доступу до {exc.filename}. "
            "Закрийте його в Excel і запустіть дату ще раз")
        crew["critical"].append((1, f"дейлік не оновлено: немає доступу до {exc.filename}"))
    except (OSError, KeyError, ValueError, AttributeError, ElementTree.ParseError,
            zipfile.BadZipFile, mesa.MesaError) as exc:
        say(f"  ПОМИЛКА, дейлік не створено: {exc}")
        crew["critical"].append((1, f"дейлік не створено: {exc}"))


def crew_letters(results, day, stamp):
    """Файли зауважень для підрозділів: Logs\\<дата>\\Зауваження. Програма їх не надсилає."""
    folder = REPORTS / day.isoformat() / remarks.FOLDER
    control = next((r["control"] for r in results if r["source"]["sps"]), {})
    live, dropped = (control.get(kind, ({},))[0] for kind in ("живі", "випавші"))
    say("\nФАЙЛИ ЗАУВАЖЕНЬ ДЛЯ ПІДРОЗДІЛІВ")
    try:
        letters = remarks.letters(results, day)
    except Exception as exc:                 # звіт з усіма зауваженнями має лишитися
        say(f"  ПОМИЛКА, файли не створено: {type(exc).__name__}: {exc}")
        return
    for letter in letters:
        target = folder / remarks.file_name(letter)
        fresh = target.with_name(f"{target.name}.part_{stamp}")
        try:
            for note in remarks.save(letter, live, dropped, MAPS, fresh):
                say(f"  ПОМИЛКА, {note}")
            replace_file(fresh, target, stamp)
            say(f"  {target.name}: {letter.verdict()[0]}")
        except PermissionError:
            say(f"  ПОМИЛКА, {target.name} не оновлено: закрийте його в Excel і запустіть дату ще раз")
        except Exception as exc:
            say(f"  ПОМИЛКА, {target.name} не створено: {type(exc).__name__}: {exc}")
        finally:
            fresh.unlink(missing_ok=True)    # лише власний недороблений файл
    say(f"  Папка: {folder}")


def survey_map(results, day, stamp):
    """Карти прогресу топозйомки (ПП і ПЗ) для щоденного звіту: 04_Maps\\<дата>."""
    project = next((r for r in results if r["source"]["sps"]), None)
    crew = next((r for r in results
                 if r["source"]["check"] == "topo" and (r["chosen"] or r.get("local"))), None)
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
            crew.setdefault("maps", {})[path.name.rsplit("_", 1)[0]] = path      # для файлів зауважень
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

def wire_path(text):
    return ("/" + text.strip("/")).encode("utf-8").decode("latin-1")


def load_sources():
    """Список джерел: назва, папка на сервері, папка на ПК."""
    try:
        items = json.loads(SOURCES_FILE.read_text(encoding="utf-8-sig"))
        return [{
            "name": item["name"],
            "remote_dir": item["remote_dir"],
            "root": wire_path(item["remote_dir"]),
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
            "check": item.get("check", ""),      # "topo": файли топозагону, "nodes": NodeStatus, "station": Observer,
                                                 # "drilling": файл бурового загону, "equipment": перелік втрат,
                                                 # "recording": добові звіти Quantum, "photos": фото для дейліка
            "limits": {**LIMITS, **item.get("limits", {})},
            # з якої дати класти на сервер файли розмотки й підмотки, РРРР-ММ-ДД; немає - не класти
            "upload_since": dt.date.fromisoformat(item["upload_since"]) if item.get("upload_since") else None,
            # друга папка сервера з тими самими даними
            "mirror": wire_path(item["mirror_dir"]) if item.get("mirror_dir") else None,
        } for item in items]
    except FileNotFoundError:
        raise UserError(f"Немає файлу {SOURCES_FILE}")
    except (ValueError, KeyError, TypeError, AttributeError) as exc:
        raise UserError(f"Помилка у файлі sources.json: {exc!r}")


NAMES = pairs.Names(show, MONTHS)
NEAREST = "накопичувальний файл за"      # чому взято файл з іншою датою
# перевірка джерела: чи це її накопичувальний файл; окремого файла за кожен день немає
CUMULATIVE = {"drilling": drilling.is_report, "equipment": equipment.is_list, "recording": layout.is_report}


# без яких попередніх днів не обійтися і чого без них не робимо
EARLIER = {"station": "Карту відпрацювання, карту потрав і дейлік не зроблено",
           "nodes": "Дейлік не зроблено", "topo": "Карти топозйомки за добу можуть бути неточні"}


def photo_source(sources):
    """(папка з фото для дейліка або None, решта джерел): фото не дані, їх відсутність не помилка."""
    return (next((s for s in sources if s["check"] == "photos"), None),
            [s for s in sources if s["check"] != "photos"])


def local_files(source, day):
    """Файли джерела за дату, які вже є на ПК; розпаковане й недокачане не рахується."""
    folder = source["out"] / day.isoformat()
    return sorted(p for p in folder.rglob("*")
                  if p.is_file() and p.suffix not in (".part", ".new")
                  and not any("_unpacked" in part for part in p.relative_to(folder).parts[:-1]))


def source_files(server, source, days=None):
    """(файли, не прочитані шляхи) джерела; дві папки зводяться в один список. days: див. walk."""
    if not source["mirror"]:
        return server.walk(source["root"], days)
    roots, lists, problems, broken = (source["root"], source["mirror"]), [], [], []
    for root in roots:
        try:
            files, unread = server.walk(root, days)
        except (UserError, *NETWORK_ERRORS) as exc:
            files, unread = [], [(root, str(exc))]
            broken.append(show(str(exc)))
        lists.append(files)
        problems += unread
    if len(broken) == 2:
        raise UserError("; ".join(broken))
    return pairs.merge(*lists, roots, NAMES), problems


def astray_folders(root, folders):
    """[(папка, її дата, дата папки навколо або None, де її місце)] для папок дат не на своєму місці.

    Не на своєму місці: папка дати всередині папки іншої дати або в папці іншого місяця.
    """
    found, months = [], {}
    base = root.rstrip("/")
    for folder in folders:
        above, _, name = folder.rpartition("/")
        kind, value = NAMES.part(name)
        if kind == "month" and folder != base:
            months.setdefault((above, value), folder)
    for folder in sorted(folders):
        parts = [(NAMES.part(p), i) for i, p in enumerate(pairs.below(root, folder).split("/")) if p]
        if not parts or parts[-1][0][0] != "day":
            continue
        own = dt.date.fromisoformat(parts[-1][0][1])
        names = pairs.below(root, folder).split("/")
        days = [(value, i) for (kind, value), i in parts[:-1] if kind == "day"]
        month = next(((value, i) for (kind, value), i in reversed(parts[:-1]) if kind == "month"), None)
        around = next((dt.date.fromisoformat(v) for v, _ in reversed(days) if v != own.isoformat()), None)
        if not around and (days or not month or month[0] == own.month):
            continue
        # місце: поруч з іншими днями, у папці свого місяця, якщо сервер ділиться на місяці
        if month:
            above = "/".join([base, *names[:month[1]]])
            place = months.get((above, own.month))
        else:
            place = "/".join([base, *names[:days[0][1]]])
        found.append((folder, own, around, show(place) + "/" if place else f"папка місяця {own:%m.%Y}"))
    return found


def astray_remarks(server, result, day):
    """Папки не на своєму місці: критична помилка для дат, яких це стосується, інакше зауваження."""
    source = result["source"]
    for root in filter(None, (source["root"], source["mirror"])):
        for folder, own, around, place in astray_folders(root, server.seen.get(root, ((), ()))[0]):
            text = (f"папка не на своєму місці на сервері: {show(folder)}. Це папка за {own:%d.%m.%Y}, а лежить "
                    + (f"усередині папки за {around:%d.%m.%Y}" if around else "у папці іншого місяця")
                    + f". Її треба перенести сюди: {place}")
            result["astray"].append(text)
            if day in (own, around):
                result["critical"].append((1, text))
            else:
                result["remarks"].append(text)


def mirror_notes(result):
    """Розбіжності двох папок сервера за цю дату: лише для відома, сервер не змінюється."""
    source = result["source"]
    if not source["mirror"]:
        return
    files = result["chosen"]
    differ = [f for f in files if f["differ"]]
    parts = []
    if not result["problems"]:               # інакше відсутність файлу нічого не означає
        for side, root in (("first", source["root"]), ("second", source["mirror"])):
            alone = [f for f in files if f["where"] == side]
            if alone:
                parts.append(f"лише в {show(root)}: {len(alone)}")
                LOG.extend(f"  лише в одній папці: {show(f['from'])}" for f in alone)
    if differ:
        parts.append(f"є в обох, але з різною датою чи розміром: {len(differ)}, взято новіші")
        LOG.extend(f"  {show(f['path'])}: {f['differ']}; взято {show(f['from'])}" for f in differ)
    if parts:
        result["info"].append("дві папки на сервері відрізняються, перелік у звіті: " + "; ".join(parts))


def scan(server, source, day):
    """Перелічує папку на сервері й відбирає файли за дату."""
    root = source["root"]
    found = {"source": source, "chosen": [], "local": [], "by_time": 0, "astray": [], "seen": [],
             "problems": [], "error": "", "near": [], "files": [], "remarks": [],
             "info": [], "table": [], "paths": None, "whole": None,
             "beyond": {}, "remove": [], "control": {}, "project": None, "out": [],
             "done": False, "skipped": [], "broken": [], "critical": []}
    print(f"\nПереглядаю: {source['name']}")
    try:
        files, found["problems"] = source_files(server, source, [day])
    except (UserError, *NETWORK_ERRORS) as exc:
        if not local_files(source, day):
            found["error"] = show(str(exc))
            found["broken"].append(f"папку «{source['name']}» на сервері не прочитано")
            found["critical"].append((0, f"папку на сервері не прочитано: {found['error']}"))
            return found
        files, found["problems"] = [], [(root, " ".join(str(exc).split()))]
    found["files"] = files
    try:
        if files:                            # інакше лишається попередній список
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
    if source["check"] in CUMULATIVE and not found["chosen"]:
        found["chosen"] = nearest_file(files, root, day, CUMULATIVE[source["check"]])
    if found["problems"] and not found["chosen"]:
        found["local"] = local_files(source, day)
    if not found["chosen"] and not found["local"]:
        names = [date_name(root, f["path"]) for f in files]
        for shift in (-3, -2, -1, 1, 2, 3):
            near = day + dt.timedelta(days=shift)
            if any(map(date_matcher(near), names)):
                found["near"].append(f"{near:%d.%m}")
    found["seen"] = [(root, f) for root in filter(None, (source["root"], source["mirror"]))
                     for f in server.seen.get(root, ((), ()))[1]]
    astray_remarks(server, found, day)
    upload_remarks(found, day)
    if found["problems"]:
        found["skipped"].append(f"частина папки на сервері: не прочитано шляхів {len(found['problems'])}"
                                f" ({show(found['problems'][0][0])}{', ...' if found['problems'][1:] else ''})")
    if not found["chosen"] and not found["local"]:
        what = ("проєкту MESA" if source["sps"] else
                "даних топозагону" if source["check"] == "topo" else "даних")
        not_checked(found, f"немає {what} за {day:%d.%m.%Y}")
    found["done"] = bool(found["chosen"] or found["local"]) and not checks_content(source)
    return found


def nearest_file(files, root, day, fits):
    """Накопичувальні файли за найближчу дату: спершу пізнішу, потім попередню.

    Файл накопичувальний, тож у пізнішому є й цей день; окремого файла за кожен день немає.
    """
    days = named_days([f for f in files if fits(show(f["path"]))], root)
    if not days:
        return []
    near = min(days, key=lambda d: (d < day, abs(d - day)))
    return [{**item, "why": f"{NEAREST} {near:%d.%m.%Y}"} for item in days[near]]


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
        if folder and this_day(folder + "/"):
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
    if r["local"]:
        notes.append(f"сервер прочитано не повністю, перевірено файли з ПК за {day:%d.%m.%Y}: {len(r['local'])}. "
                     "На сервері можуть бути новіші, запустіть цю дату ще раз")
        if r["source"]["sps"] and not any(p.suffix.lower() in ARCHIVES for p in r["local"]):
            r["critical"].append((0, f"немає архіву проєкту MESA за {day:%d.%m.%Y} (zip, 7z або rar)"))
    elif not r["chosen"]:
        what = ("проєкту MESA" if r["source"]["sps"] else
                "даних топозагону" if r["source"]["check"] == "topo" else "файлів")
        effect = ("; без нього не звірено номери, координати й тип джерела, на карті ПЗ немає "
                  "проєктних пунктів і залишку" if r["source"]["sps"] else "")
        absent = (f"не знайдено {what} за {day:%d.%m.%Y}, але не всі папки на сервері прочитано{effect}"
                  if r["problems"] else
                  f"немає {what} за {day:%d.%m.%Y}{' в жодній з двох папок' if r['source']['mirror'] else ''}"
                  f", нічого не завантажено{effect}")
        r["critical"].append((0, absent
                              + (f"; є сусідні дати: {', '.join(r['near'])}" if r["near"] else "")))
    elif r["source"]["sps"] and not any(extension(f["path"]) in ARCHIVES for f in r["chosen"]):
        r["critical"].append((0, f"немає архіву проєкту MESA за {day:%d.%m.%Y} (zip, 7z або rar)"))
    check = misplaced(day)
    for top, item in r["seen"]:              # обидві папки сервера, з повним шляхом
        if problem := check(date_name(top, item["path"])):
            notes.append(f"файл не на своєму місці на сервері: {show(item['path'])}: {problem}")
    for item in r["chosen"]:
        name = show(relative_to(root, item["path"]))
        if item["size"] == 0:
            r["critical"].append((0, f"{name}: порожній файл"))
        if item["why"] != "дата в назві" and not item["why"].startswith(NEAREST):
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
              "(зміст даних перевіряється для проєкту MESA, топозагону, Quantum, сейсмостанції і буріння)"]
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
    rows = [(show(f.get("from", f["path"])), "" if f["size"] is None else f["size"],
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
    missing = [r for r in results if not r["chosen"] and not r["local"] and not r["error"]]
    unread = [r for r in results if r["error"] or r["problems"]]
    if not missing and not unread:
        say(f"ПІДСУМОК ЗА {day:%d.%m.%Y}: дані є в усіх папках ({len(results)} з {len(results)})")
    else:
        have = sum(bool(r["chosen"] or r["local"]) for r in results)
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
        elif r["local"]:
            say(f"  [НА ПК]   {name}: сервер прочитано не повністю, беру файли з ПК: {len(r['local'])}")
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
    if source["check"] in ("topo", "nodes") and suffix == ".xlsx":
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
            if (what and result["problems"] and item["modified"]
                    and target.stat().st_mtime - item["modified"].timestamp() >= 3):
                # новіший файл міг бути в тій папці сервера, яку зараз не прочитано
                status, note = "вже є", "на ПК новіша копія, лишаю її: сервер прочитано не повністю"
            elif previous and not what and item["size"] is not None and item["modified"]:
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


def use_local(result, day, stamp):
    """Сервер прочитано не повністю: далі перевіряються файли, які вже є на ПК."""
    source, folder = result["source"], result["source"]["out"] / day.isoformat()
    say(f"\nБеру з ПК: {source['name']}, файлів {len(result['local'])}. Папка: {folder}")
    for path in result["local"]:
        name = path.relative_to(folder).as_posix()
        if not path.stat().st_size:
            result["critical"].append((0, f"{name}: порожній файл"))
        elif damage := damaged(path, source):
            result["critical"].append((0, f"{name}: файл пошкоджений, не відкривається ({damage})"))
    if source["sps"]:
        collect_sps([(p, True) for p in result["local"] if p.suffix.lower() in ARCHIVES],
                    folder, day, stamp, result)
        say()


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
    pictures, sources = photo_source(sources)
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
            if r["source"]["mirror"]:
                LOG.append(f"    і {show(r['source']['mirror'])}")
            mirror_notes(r)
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
        for r in results:
            if r["local"]:
                try:
                    use_local(r, day, stamp)
                except OSError as exc:
                    say(f"  ПОМИЛКА, {r['source']['name']}: {exc}")
                    not_checked(r, f"файли на ПК не прочитано ({exc})", 1)
        earlier_days(server, results, day, stamp, rows)
        check_topo(results, day, stamp)
        check_nodes(results, day, stamp)
        day_layout(server, results, day, stamp)
        check_equipment(results, day, stamp)
        check_station(results, day, stamp)
        check_drilling(results, day, stamp)
        survey_map(results, day, stamp)
        permit_map(results, day, stamp)
        daily_report(results, day, stamp, day_photos(server, pictures, day, stamp, rows))
        crew_letters(results, day, stamp)
        if ready:
            say(f"\nЗавершено о {dt.datetime.now():%H:%M}. "
                + (f"Помилок: {failed}" if failed else "Усі знайдені файли на ПК"))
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
        if (letters := report.parent / remarks.FOLDER).is_dir():
            print(f"Файли зауважень для підрозділів: {letters}")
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


def data_days(server, sources, limits=None):
    """Дати, за які є дані на сервері або на ПК.

    Повертає ({дата: {джерело: [файли сервера]}}, джерела, які не прочитано).
    """
    days, unread = {}, []
    wanted = limits and [limits[0] + dt.timedelta(days=n) for n in range((limits[1] - limits[0]).days + 1)]
    for source in sources:
        name = source["name"]
        print(f"\nПереглядаю: {name}")
        try:
            files, problems = source_files(server, source, wanted)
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
    found, unread = data_days(server, sources, limits)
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
    missing = [r["source"]["name"] for r in results if "files" in r and not r["chosen"]
               and not r["local"] and not r["error"]]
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
        if chosen := choose_days(server, photo_source(sources)[1], limits):
            process_days(server, sources, *chosen)
        return bool(chosen)
    finally:
        server.keep_lists, server.lists = False, {}


def refresh_pdf(words):
    """«pdf» або «pdf 24.12.2026»: PDF дейліка наново після ручних правок в Excel. Сервер не потрібен."""
    day = parse_date(words[1]) if words[1:] else None
    if words[1:] and not day:
        print("Не розпізнав дату. Приклад: pdf 24.12.2026")
        return 1
    print("\nPDF ДЕЙЛІКА")
    lines = pdf.refresh(daily.OUT, set_aside, day)
    show_lines("\n".join(f"  {line}" for line in lines))
    return int(any(line.startswith("ПОМИЛКА") for line in lines))


def main():
    global COLORS
    for stream in (sys.stdout, sys.stderr):
        stream.reconfigure(errors="replace")
    COLORS = colors_on()
    if [word.lower() for word in sys.argv[1:2]] == ["pdf"]:
        return refresh_pdf(sys.argv[1:])
    print("AUTO_QC: дані з FTP. На сервер програма кладе лише свої файли розмотки й підмотки\n")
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
            if source["mirror"]:
                print(f"    і {show(source['mirror'])}")
        worked = False                       # чи вже щось оброблено
        while True:
            if worked:                       # тут звичний Enter не має запустити все спочатку
                answer = input("\nГотово. Наступна дата, діапазон, «всі» або «pdf», Enter = вихід: ").strip()
            else:
                print("\nЩо обробити:\n"
                      "  Enter                      усі дати, за які є дані\n"
                      "  01.12.2026 - 24.12.2026    діапазон дат\n"
                      "  24.12.2026                 одна дата\n"
                      "  pdf                        оновити PDF дейліка після ручних правок в Excel\n"
                      "  в                          вихід")
                answer = input("Ваш вибір: ").strip() or ALL_DATES[0]
            if not answer or answer.lower() in EXIT:
                return 0
            if answer.lower().split()[0] == "pdf":
                refresh_pdf(answer.split())
                worked = True
            elif day := parse_date(answer):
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
