# -*- coding: utf-8 -*-
"""Карти для щоденного звіту: прогрес топографічної зйомки, окремо ПП і ПЗ, стан нод,
розстановка обладнання за добу і прогрес відпрацювання ПЗ.

Підкладка: єдине зображення .jpg з файлом прив'язки .jgw у папці 04_Maps (UTM 36N,
та сама система, що в SPS і файлах топозагону). Підкладка лише читається.
Контур площі, охоронні й буферні зони: усі файли .kmz або .kml з папок ZONES.
Метеостанції на карті розстановки: файл .kmz або .kml зі словом STATION_FILE у назві.
Для малювання потрібна бібліотека Pillow.
"""
import datetime as dt
import importlib
import math
import subprocess
import sys
import unicodedata
import zipfile
from collections import namedtuple
from xml.etree import ElementTree

import mesa
import topo
import xlsx

SIZE = (3240, 2000)          # пікселів, сама карта; легенда додається під нею
REPORT = (3240, 1744)        # те саме для карт дейліка: разом з легендою вони всі однакові й стають по дві на A4
LEGEND = 560                 # висота їхньої легенди
PROJECT_RPS = "01_PROJECT_RPS"     # папка в 05_SPS з файлами живих і випавших ПП
# значки в легенді, пікселів: розміри, пропорції й крок за зразком замовника
CONTOUR_SIGN = (88, 62)      # контур площі, не більший за це
ZONE_SIGN = (76, 32)         # охоронна й буферна зони
ZONE_STEP = 54               # між центрами сусідніх значків
MARGIN = 550                 # м від крайніх пунктів до краю карти
FADE = 0.25                  # наскільки освітлити підкладку, щоб пункти читалися
QUALITY = 85
SCALE_BAR = 5                # км
LABELS = 34, 28, 24           # пікселів, номери ПП на карті втраченого обладнання: що їх більше, то дрібніші
BLACK, WHITE = (0, 0, 0), (255, 255, 255)
MAGENTA = (255, 0, 255)
RED = (255, 0, 0)
AGAIN = (150, 255, 70)          # салатовий
PLACE = "Скоробагатьківське нафтогазоконденсатне родовище"

# edge: колір обводки або None, width: її товщина в пікселях карти
Style = namedtuple("Style", "fill diameter shape edge width", defaults=(None, 0))
Kind = namedtuple("Kind", "title short every color groups")
# вид карти: назва, скорочення, через скільки номерів підписувати лінії (ПП кожна п'ята,
# ПЗ кожна третя: номери сусідніх ліній різняться на 2 і на 8), колір підписів,
# стовпці легенди {група: назва}
KINDS = {
    "RPs": Kind("Карта прогресу розбивки ПП / Receiver Points Surveying Progress", "ПП", 10,
                (0, 60, 160), {"R": ""}),
    "SPs": Kind("Карта прогресу розбивки ПЗ / Source Points Surveying Progress", "ПЗ", 24,
                (150, 70, 0), {"E": "Вибухові / Explosive", "S": "Вібраційні / Vibro"}),
    "NODES": Kind("Карта стану нод на ПП / Node Status", "ноди", 10, (0, 60, 160), {"N": ""}),
    "LAYOUT": Kind("Карта прогресу встановлення обладнання / Lay-out Progress", "ноди", 10,
                   (0, 60, 160), {"N": ""}),
    "RECORD": Kind("Карта прогресу відпрацювання / Recording Progress", "ПЗ", 24, (150, 70, 0),
                   {"E": "Вибухові / Explosive", "S": "Вібраційні / Vibro"}),
    "DRILL": Kind("Карта прогресу бурових робіт / Drilling Progress", "ПЗ", 24, (150, 70, 0),
                  {"E1": "E1 4х4 м", "E2": "E2 6х3 м"}),
    "LOST": Kind("Карта втраченого та пошкодженого обладнання / Lost and Damaged Equipment", "ноди",
                 10, (0, 60, 160), {"N": ""}),
    "LAY": Kind("Карта розмотки (встановлення) за добу / Daily Lay-out", "ноди", 10, (0, 60, 160), {"N": ""}),
    "TURN": Kind("Карта підмотки (збору) за добу / Daily Pick-up", "ноди", 10, (0, 60, 160), {"N": ""}),
}
DAILY = {"LAY": "lay_day", "TURN": "turn_day"}      # карти для Quantum: шар роботи за добу
# класи нод з помилками; порядок - що важливіше, якщо причин кілька
FAILS = {"dead": ("Геофон не працює", "Geophone dead"),
         "record": ("Збій запису", "Acquisition fault"),
         "battery": ("Розряджена батарея 0–19%", "Low battery"),
         "tests": ("Не пройдено тести", "Tests failed"),
         "gps": ("GPS не визначився", "No GPS fix"),
         "weak": ("Критичний стан батареї 20–34%", "Battery critical"),
         "noise": ("Високий шум геофона", "High noise")}
# критичний статус ПП активної розстановки; високий шум до нього не входить
CRITICAL = {"placing": ("Нода не на місці", "Misplaced"),
            **{kind: names for kind, names in FAILS.items() if kind != "noise"},
            "missing": ("Ноди не встановлено", "Not deployed")}
# колір тексту рядків легенди, решта чорні
LETTERS = {**dict.fromkeys(CRITICAL, (175, 0, 0)), "noise": (230, 105, 0)}
SURVEY = ("RPs", "SPs")         # карти топозйомки
NODE = 11                       # пікселів, шум і ноди поза активною на карті нод
URGENT = 13                     # класи критичного статусу
CHECKED = 11                    # перевірено й ротація: більші за розмотані (9)
# порядок малювання: пізніші зверху
STATES = ("plan", "empty", "all", "outside", "good", "noise", "missing", "weak", "gps", "tests", "battery", "record",
          "dead", "day", "lost", "restored", "moved", "placing",
          "laid", "checked", "picked", "turned", "fresh", "shot", "under0", "under1", "under2",
          "recorded", "under_day0", "under_day1", "under_day2",
          "found", "damaged", "missed", "damaged_day", "missed_day", *DAILY.values())
# група R: пункти прийому, кружки; E: вибухові ПЗ, трикутники; S: вібраційні ПЗ, квадрати.
# Кольори не повторюють червоного й помаранчевого зон. Розбитих раніше тисячі, тому вони
# дрібні й без обводки, випавші майже такі самі, а повторні й добові більші й обведені
STYLES = {
    ("plan", "R"): Style((70, 85, 95), 5, "circle"),
    ("all", "R"): Style((25, 70, 200), 8, "circle"),
    ("day", "R"): Style((0, 255, 255), 15, "circle", BLACK, 1),
    ("plan", "E"): Style((130, 20, 170), 7, "triangle"),
    ("all", "E"): Style((165, 20, 225), 14, "triangle", BLACK, 1),
    ("day", "E"): Style(MAGENTA, 20, "triangle", BLACK, 1),
    ("plan", "S"): Style((0, 70, 150), 5, "square"),
    ("all", "S"): Style((0, 85, 240), 11, "square", BLACK, 1),
    ("day", "S"): Style((0, 255, 255), 16, "square", BLACK, 1),
    ("restored", "R"): Style(AGAIN, 20, "circle", BLACK, 2),
    ("restored", "E"): Style(AGAIN, 25, "triangle", BLACK, 2),
    ("restored", "S"): Style(AGAIN, 19, "square", BLACK, 2),
    ("moved", "R"): Style(AGAIN, 20, "circle", RED, 2),
    ("moved", "E"): Style(AGAIN, 25, "triangle", RED, 2),
    ("moved", "S"): Style(AGAIN, 19, "square", RED, 2),
    # дрібні, з чорною обводкою: під випавшими має бути видно зону, через яку вони
    # випали. На карті ПЗ випавших немає
    ("lost", "R"): Style((255, 235, 0), 14, "circle", BLACK, 1.75),
    # група N: ноди. Випавші мають той самий вигляд, що на карті ПП
    ("plan", "N"): Style((70, 85, 95), 4, "circle"),
    ("all", "N"): Style((125, 125, 125), 9, "circle"),
    # ноди без помилок найменші, критичні трохи більші за решту; важливіші малюються зверху
    ("good", "N"): Style((130, 255, 0), 9, "circle", BLACK, 1),
    ("outside", "N"): Style(WHITE, NODE, "circle", (0, 25, 120), 2.5),
    ("missing", "N"): Style((0, 50, 230), URGENT, "circle", BLACK, 1),
    ("noise", "N"): Style(BLACK, NODE, "circle", BLACK, 1),
    ("weak", "N"): Style(MAGENTA, URGENT, "circle", BLACK, 1),
    ("gps", "N"): Style((0, 255, 255), URGENT, "circle", BLACK, 1),
    ("tests", "N"): Style(WHITE, URGENT, "circle", RED, 2.5),
    ("battery", "N"): Style((255, 165, 200), URGENT, "circle", BLACK, 1),
    ("record", "N"): Style((255, 125, 0), URGENT, "circle", BLACK, 1),
    ("dead", "N"): Style((155, 0, 245), URGENT, "circle", BLACK, 1),
    ("placing", "N"): Style((255, 0, 0), URGENT, "circle", BLACK, 1),
    # розстановка обладнання: кольори за старими дейліками, ротації й верифікації там не було
    ("empty", "N"): Style((70, 85, 95), 5, "circle"),      # проєктні ПП без нод
    ("laid", "N"): Style((25, 70, 200), 9, "circle"),
    ("checked", "N"): Style((0, 255, 255), CHECKED, "circle", BLACK, 1),
    ("picked", "N"): Style(MAGENTA, 16, "circle", BLACK, 1),
    ("turned", "N"): Style((255, 240, 0), CHECKED, "circle", BLACK, 1),     # жовтий: буферна зона помаранчева
    ("fresh", "N"): Style((0, 255, 0), 16, "circle", BLACK, 1),
}
STYLES["lost", "N"] = STYLES["lost", "R"]
# втрачене обладнання: таких ПП десятки, тому кружки великі й з білою
# облямівкою; розрізняє їх лише колір, тож за добу він помітно яскравіший
# і більший, на карті й у легенді
EQUIPMENT = ("damaged", "missed", "damaged_day", "missed_day", "found")
STYLES["missed", "N"] = Style((255, 0, 0), 23, "circle", BLACK, 2)
STYLES["damaged", "N"] = STYLES["missed", "N"]._replace(fill=(0, 60, 230))
STYLES["missed_day", "N"] = STYLES["missed", "N"]._replace(fill=MAGENTA, diameter=30)
STYLES["damaged_day", "N"] = STYLES["missed_day", "N"]._replace(fill=(0, 255, 255))
STYLES["found", "N"] = STYLES["missed_day", "N"]._replace(fill=(0, 235, 0))
# розмотка й підмотка за добу: кольори ті самі, що на карті встановлення обладнання
STYLES["lay_day", "N"] = STYLES["fresh", "N"]._replace(diameter=18)
STYLES["turn_day", "N"] = STYLES["picked", "N"]._replace(diameter=18)
# відпрацювання: за проєкт трохи більші, ніж на карті розбивки, за добу яскравіші: світліший
# колір і біла облямівка HALO навколо всієї групи значків
STYLES["shot", "E"] = STYLES["all", "E"]._replace(diameter=17)
STYLES["shot", "S"] = STYLES["all", "S"]._replace(diameter=13)
STYLES["recorded", "E"] = STYLES["day", "E"]._replace(fill=(255, 50, 255))
STYLES["recorded", "S"] = STYLES["day", "S"]._replace(fill=(60, 255, 255))
# буріння: тип E1 чи E2 відомий лише після буріння, тому непробурені без групи
STYLES["plan", ""] = STYLES["plan", "E"]
for _state in ("shot", "recorded"):
    STYLES[_state, "E2"] = STYLES[_state, "E"]
    STYLES[_state, "E1"] = STYLES[_state, "E"]._replace(fill=STYLES[_state, "S"].fill)
# на цій карті значків за проєкт багато й вони різні, тому кольори яскравіші, ніж на інших
STYLES["shot", "E1"] = STYLES["shot", "E1"]._replace(fill=(0, 120, 255))
STYLES["shot", "E2"] = STYLES["shot", "E2"]._replace(fill=(180, 0, 255))
# недобурені: свій колір для кожного типу й фактичного розміру, за добу яскравіший відтінок.
# Розміри займають місця в порядку появи у файлі буріння; (за проєкт, за добу)
UNDER = {"E1": (((255, 130, 170), (255, 205, 220)), ((150, 100, 60), (225, 195, 165)),
                ((90, 90, 90), (215, 215, 215))),
         "E2": (((0, 205, 85), (160, 255, 180)), ((255, 220, 0), (255, 255, 130)),
                ((60, 60, 60), (190, 190, 190)))}
for _group, _tones in UNDER.items():
    for _place, (_dark, _bright) in enumerate(_tones):
        STYLES[f"under{_place}", _group] = STYLES["shot", "E"]._replace(fill=_dark)
        STYLES[f"under_day{_place}", _group] = STYLES["recorded", "E"]._replace(fill=_bright)
HALO = 3                        # пікселів з кожного боку
# готові до відпрацювання: під проєктними значками салатові напівпрозорі підкладки без рамки,
# за формою як значки добового відпрацювання, але менші
READY_FILL = 70                 # їхня непрозорість, %
READY_SIZE = 0.83               # їхній розмір відносно добових
for _group in ("E", "S"):
    STYLES["ready", _group] = STYLES["day", _group]._replace(fill=(140, 255, 0), edge=None, width=0)
SIGN = 38                       # пікселів, найбільша позначка пункту в легенді
# sign: насиченість зразка в легенді, %, більша за заливку на карті, щоб колір читався
Zone = namedtuple("Zone", "text line width fill sign")
# папка в 04_Maps\00_Zones: як малювати всі .kmz з неї; fill: непрозорість заливки, %;
# width: товщина контуру, 0 = без контуру
ZONES = {
    "03_Buffer": Zone("Буферна зона / Buffer zone", (255, 130, 0), 0, 24, 32),
    "02_Protected": Zone("Охоронна зона / Protection zone", (225, 0, 0), 0, 28, 38),
    "01_Contour": Zone("Контур площі робіт / Survey area", (0, 170, 0), 9, 0, 0),
}
# метеостанції: мітка, вістря якої стоїть на координаті станції
STATION_FILE = "метеостанц"     # є в назві файлу з їхнім розташуванням
STATION_SIZE = 108              # висота мітки, пікселів
# щільність частин мітки на карті, 0..1: крізь неї мають проступати ноди; в легенді мітка суцільна
Pin = namedtuple("Pin", "back ring sign rim", defaults=(1, 1, 1, 1))
STATION_LOOK = Pin(back=0.55, ring=0.75, sign=0.72, rim=0.8)
FONTS = {False: ("arial.ttf", "LiberationSans-Regular.ttf", "DejaVuSans.ttf"),
         True: ("arialbd.ttf", "LiberationSans-Bold.ttf", "DejaVuSans-Bold.ttf")}


class MapError(Exception):
    """Причина, з якої карту не побудовано."""


# ---------------------------------------------------------------- Pillow

def has_pillow():
    importlib.invalidate_caches()
    try:
        importlib.import_module("PIL.Image")
        return True
    except ImportError:
        return False


def offer_pillow(yes):
    """Один раз пропонує встановити Pillow; без неї решта програми працює."""
    if has_pillow() or not yes("Для карт потрібна безкоштовна бібліотека Pillow. "
                               "Встановити її зараз (потрібен інтернет)?"):
        return
    subprocess.run([sys.executable, "-m", "pip", "install", "pillow"])
    if not has_pillow():
        print("Pillow поки не видно. Якщо помилок вище немає, перезапустіть програму; "
              "решта перевірок працює і без карт.")


# ---------------------------------------------------------------- підкладка

def basemap(folder):
    """(шлях до зображення, розмір пікселя, X і Y лівого верхнього кута)."""
    found = [p for p in sorted(folder.glob("*.jgw")) if p.with_suffix(".jpg").is_file()]
    if len(found) != 1:
        raise MapError(f"у {folder} має бути рівно одна підкладка .jpg з файлом .jgw, "
                       f"а є {len(found)}")
    try:
        dx, turn1, turn2, dy, x, y = map(float, found[0].read_text().split())
    except ValueError:
        raise MapError(f"незрозумілий файл прив'язки {found[0].name}")
    if turn1 or turn2 or dx <= 0 or abs(dx + dy) > 1e-9:
        raise MapError(f"підкладка {found[0].name} повернута або має неквадратні пікселі")
    return found[0].with_suffix(".jpg"), dx, x - dx / 2, y + dx / 2


def view(points, size=SIZE):
    """Межі карти в метрах (захід, північ) і метрів у пікселі."""
    xs, ys = [p[0] for p in points], [p[1] for p in points]
    step = max((max(xs) - min(xs) + 2 * MARGIN) / size[0],
               (max(ys) - min(ys) + 2 * MARGIN) / size[1])
    return ((max(xs) + min(xs) - step * size[0]) / 2,
            (max(ys) + min(ys) + step * size[1]) / 2, step)


def background(base, west, north, step, size=SIZE):
    from PIL import Image
    path, pixel, left, top = base
    limit, Image.MAX_IMAGE_PIXELS = Image.MAX_IMAGE_PIXELS, None   # підкладка своя, велика
    try:
        with Image.open(path) as image:
            full = image.size
            shrink = max(1, int(step / pixel))
            # JPEG одразу розкривається зменшеним у 2, 4 або 8 разів: швидко і мало пам'яті
            image.draft("RGB", (full[0] // shrink, full[1] // shrink))
            image = image.convert("RGB")
    finally:
        Image.MAX_IMAGE_PIXELS = limit
    ratio = full[0] / image.size[0] * pixel          # м у пікселі зменшеної підкладки
    box = [(west - left) / ratio, (top - north) / ratio]
    box += [box[0] + size[0] * step / ratio, box[1] + size[1] * step / ratio]
    inside = (max(0, box[0]), max(0, box[1]), min(image.size[0], box[2]), min(image.size[1], box[3]))
    if inside[0] >= inside[2] or inside[1] >= inside[3]:
        raise MapError(f"підкладка {path.name} не покриває площу робіт")
    place = [round((v - box[i % 2]) * ratio / step) for i, v in enumerate(inside)]
    canvas = Image.new("RGB", size, WHITE)           # поза підкладкою лишається біле
    canvas.paste(image.resize((place[2] - place[0], place[3] - place[1]),
                              Image.Resampling.LANCZOS, box=inside), place[:2])
    return Image.blend(canvas, Image.new("RGB", size, WHITE), FADE)


# ---------------------------------------------------------------- зони з KMZ

def utm36(longitude, latitude):
    """WGS84, градуси -> UTM 36N, м (ряди Крюгера, похибка менша за міліметр)."""
    n = 1 / (2 * 298.257223563 - 1)
    radius = 6378137 / (1 + n) * (1 + n ** 2 / 4 + n ** 4 / 64)
    phi, lam = math.radians(latitude), math.radians(longitude - 33)
    e = 2 * math.sqrt(n) / (1 + n)
    t = math.sinh(math.atanh(math.sin(phi)) - e * math.atanh(e * math.sin(phi)))
    xi, eta = math.atan2(t, math.cos(lam)), math.asinh(math.sin(lam) / math.hypot(t, math.cos(lam)))
    series = (n / 2 - 2 * n ** 2 / 3 + 5 * n ** 3 / 16, 13 * n ** 2 / 48 - 3 * n ** 3 / 5,
              61 * n ** 3 / 240)
    east = eta + sum(a * math.cos(2 * j * xi) * math.sinh(2 * j * eta)
                     for j, a in enumerate(series, 1))
    north = xi + sum(a * math.sin(2 * j * xi) * math.cosh(2 * j * eta)
                     for j, a in enumerate(series, 1))
    return 500000 + 0.9996 * radius * east, 0.9996 * radius * north


def read_polygons(path):
    """Полігони з .kmz або .kml: [[зовнішнє кільце, отвір, ...]], координати UTM 36N."""
    if path.suffix.lower() == ".kmz":
        with zipfile.ZipFile(path) as z:
            texts = [z.read(n) for n in z.namelist() if n.lower().endswith(".kml")]
    else:
        texts = [path.read_bytes()]
    result = []
    for text in texts:
        for polygon in ElementTree.fromstring(text).iterfind(".//{*}Polygon"):
            rings = []
            for side in ("outerBoundaryIs", "innerBoundaryIs"):
                for ring in polygon.iterfind(f"{{*}}{side}//{{*}}coordinates"):
                    rings.append([utm36(*map(float, c.split(",")[:2])) for c in ring.text.split()])
            if rings:
                result.append(rings)
    return result


def read_zones(folder):
    """({ключ зі ZONES: полігони}, [зауваження]); без файлів карта будується без зон."""
    zones, notes = {}, []
    for name, zone in ZONES.items():
        paths = [p for p in sorted((folder / name).glob("*")) if p.suffix.lower() in (".kmz", ".kml")]
        try:
            zones[name] = [polygon for p in paths for polygon in read_polygons(p)]
        except (OSError, ValueError, TypeError, zipfile.BadZipFile, ElementTree.ParseError) as exc:
            notes.append(f"{zone.text}: файл не прочитано ({exc})")
            continue
        if not zones[name]:
            notes.append(f"{zone.text}: немає полігонів у {folder / name}")
    return zones, notes


def read_stations(folder):
    """({мітка: координати} метеостанцій, причина, якщо їх немає). У файлі кожна станція обведена колом.

    Запасне джерело: координати беремо з ecowitt.net, а назв у файлі немає.
    """
    def named(path):                         # «ї» буває записана двома символами
        return STATION_FILE in unicodedata.normalize("NFC", path.name).lower()
    found = [p for p in sorted(folder.glob("*")) if p.suffix.lower() in (".kmz", ".kml") and named(p)]
    if len(found) != 1:
        names = ", ".join(p.name for p in found)
        return {}, (f"у {folder} кілька файлів метеостанцій, лишіть один: {names}" if found
                    else f"немає файлу метеостанцій (.kmz) у {folder}")
    try:
        polygons = read_polygons(found[0])
    except (OSError, ValueError, TypeError, zipfile.BadZipFile, ElementTree.ParseError) as exc:
        return {}, f"{found[0].name} не прочитано ({exc})"
    if not polygons:
        return {}, f"у {found[0].name} немає жодної метеостанції"
    return {f"#{i}": tuple((min(axis) + max(axis)) / 2 for axis in zip(*rings[0]))
            for i, rings in enumerate(polygons, 1)}, ""


def zone_fill(image, zones, place):
    """Напівпрозора заливка зон, під пунктами. Повертає нове зображення."""
    from PIL import Image, ImageChops, ImageDraw
    for name, zone in ZONES.items():
        if not zone.fill:
            continue
        mask = Image.new("L", image.size)
        for rings in zones.get(name, ()):
            one = Image.new("L", image.size)
            draw = ImageDraw.Draw(one)
            for i, ring in enumerate(rings):
                draw.polygon([place(p) for p in ring], fill=0 if i else 255)
            mask = ImageChops.lighter(mask, one)
        image.paste(zone.line, mask=mask.point(lambda v, part=zone.fill: v * part // 100))
    return image


def halo(style):
    """Біла облямівка: силует значка, розширений на HALO пікселів."""
    from PIL import Image, ImageChops
    mark = dot(style)
    size, shape = mark.width + 2 * HALO, None
    for dx in range(-HALO, HALO + 1):
        for dy in range(-HALO, HALO + 1):
            if dx * dx + dy * dy <= HALO * HALO:
                one = Image.new("L", (size, size))
                one.paste(mark.getchannel("A"), (HALO + dx, HALO + dy))
                shape = ImageChops.lighter(shape, one) if shape else one
    result = Image.new("RGBA", (size, size), (*WHITE, 0))
    result.putalpha(shape)
    return result


def pale(image):
    """Той самий малюнок, але напівпрозорий."""
    image.putalpha(image.getchannel("A").point(lambda v: v * READY_FILL // 100))
    return image


def ready_marks(image, points, place):
    """Салатові підкладки під готовими до відпрацювання ПЗ."""
    from PIL import Image
    marks = Image.new("RGBA", image.size)    # окремий шар: де значки перекриваються, не темнішає
    for group in KINDS["RECORD"].groups:
        stamp = dot(STYLES["ready", group], READY_SIZE)
        for point in points.layers.get(("ready", group), {}).values():
            x, y = place(point)
            marks.alpha_composite(stamp, (round(x - stamp.width / 2), round(y - stamp.height / 2)))
    pale(marks)
    image.paste(marks, (0, 0), marks)


def zone_lines(draw, zones, place):
    """Контури з білою облямівкою для зон, у яких задано товщину."""
    for name, zone in ZONES.items():
        if not zone.width:
            continue
        for rings in zones.get(name, ()):
            for ring in rings:
                line = [place(p) for p in ring]
                draw.line(line, fill=WHITE, width=zone.width + 6, joint="curve")
                draw.line(line, fill=zone.line, width=zone.width, joint="curve")


# ---------------------------------------------------------------- малювання

def font(size, bold=False):
    from PIL import ImageFont
    for name in FONTS[bold]:
        try:
            return ImageFont.truetype(name, size)
        except OSError:
            continue
    raise MapError("не знайдено шрифт Arial")


def dot(style, scale=1):
    """Позначка пункту з контуром і згладженим краєм."""
    from PIL import Image, ImageDraw
    size, fine = round(style.diameter * scale) + 2, 8
    stamp = Image.new("RGBA", (size * fine, size * fine), (*(style.edge or style.fill), 0))
    draw = ImageDraw.Draw(stamp)
    low, high, middle = fine, (size - 1) * fine - 1, size * fine / 2
    look = {"fill": (*style.fill, 255), "width": round(fine * scale * style.width),
            "outline": style.edge and (*style.edge, 255)}
    if style.shape == "circle":
        draw.ellipse((low, low, high, high), **look)
    elif style.shape == "square":
        inset = size * fine * 0.06           # щоб квадрат не здавався більшим за кружок
        draw.rectangle((low + inset, low + inset, high - inset, high - inset), **look)
    else:
        draw.polygon([(middle, low), (high, high - fine), (low, high - fine)], **look)
    return stamp.resize((size, size), Image.Resampling.LANCZOS)


def station_pin(look=Pin()):
    """Мітка метеостанції: крапля, червоне кільце і знак погоди. Креслення 149x192, вістря внизу."""
    from PIL import Image, ImageDraw
    fine = 9
    image = Image.new("RGBA", (149 * fine, 192 * fine), (*WHITE, 0))
    draw = ImageDraw.Draw(image)

    def ink(color, part):
        return (*color, round(255 * part))

    def circle(x, y, radius, color):
        draw.ellipse([v * fine for v in (x - radius, y - radius, x + radius, y + radius)], fill=color)

    middle, level = 74.5, 74.2                       # центр кола
    for radius, tip, color in ((74, 192, ink(WHITE, look.rim)),
                               (66.2, 178.5, ink((0, 128, 128), look.back))):
        turn = math.acos(radius / (tip - level))     # дотичні від вістря до кола
        side, low = radius * math.sin(turn), level + radius * math.cos(turn)
        circle(middle, level, radius, color)
        draw.polygon([(x * fine, y * fine) for x, y in
                      ((middle - side, low), (middle, tip), (middle + side, low))], fill=color)
    circle(middle, level, 59.5, ink((237, 28, 36), look.ring))
    circle(middle, level, 51.3, ink(WHITE, look.back))

    # знак погоди: квадрат 100x100, зменшений і поставлений у коло
    small = 0.72
    dark, sun, white = (ink(c, look.sign) for c in ((16, 42, 82), (255, 176, 0), WHITE))

    def at(x, y):
        return middle + (x - 50) * small, level - 1 + (y - 50) * small

    def spot(x, y, radius, color):
        circle(*at(x, y), radius * small, color)

    def box(left, top, right, bottom, radius, color):
        draw.rounded_rectangle([v * fine for v in (*at(left, top), *at(right, bottom))],
                               radius * small * fine, fill=color)

    def bar(start, end, width, color):
        draw.line([v * fine for v in (*at(*start), *at(*end))], fill=color,
                  width=round(width * small * fine))
        for end_point in (start, end):
            spot(*end_point, width / 2, color)

    box(1, 1, 99, 99, 16, dark)
    for turn in range(135, 360, 45):                 # решта променів за хмарою
        x, y = math.cos(math.radians(turn)), math.sin(math.radians(turn))
        bar((35 + 20 * x, 32 + 20 * y), (35 + 27 * x, 32 + 27 * y), 5, sun)
    spot(35, 32, 15.5, sun)
    for gap, color in ((3.5, dark), (0, white)):     # хмара з темним обідком
        for x, y, radius in ((40, 51, 12), (57, 43, 18), (74, 51.5, 11.5)):
            spot(x, y, radius + gap, color)
        box(40 - gap, 48 - gap, 74 + gap, 63 + gap, 5, color)
    for left, right, y in ((14, 65, 75.5), (80, 86, 75.5), (14, 20, 87.5), (35, 86, 87.5)):
        bar((left, y), (right, y), 5.6, white)
    return image.resize((round(149 * STATION_SIZE / 192), STATION_SIZE), Image.Resampling.LANCZOS)


def put_pin(image, pin, x, y):
    """Ставить мітку вістрям на точку."""
    image.paste(pin, (round(x - pin.width / 2), round(y) - pin.height), pin)


def line_labels(draw, points, every, color, place):
    """Номери ліній біля обох кінців лінії; де тісно, номер відсунуто далі вздовж лінії.

    Повертає зайняті ними прямокутники.
    """
    lines = {}
    for number in points:
        line, station = mesa.split(number)
        lines.setdefault(line, []).append(station)
    first, face, taken = min(lines), font(24, bold=True), []
    across, down = draw.im.size

    def box(at, text):
        half = face.getlength(text) / 2 + 4
        return at[0] - half, at[1] - 13, at[0] + half, at[1] + 13

    def free(new):
        return (new[0] > 0 and new[1] > 0 and new[2] < across and new[3] < down
                and not any(new[0] < old[2] and old[0] < new[2] and new[1] < old[3]
                            and old[1] < new[3] for old in taken))

    ends = []
    for line, stations in lines.items():
        if (line - first) % every or len(stations) < 2:
            continue
        low, high = (place(points[line * 10000 + s]) for s in (min(stations), max(stations)))
        length = math.dist(low, high) or 1
        for here, other in ((low, high), (high, low)):
            ends.append((line, here, [(a - b) / length for a, b in zip(here, other)]))
    # спершу лінії, від яких номери сусідніх відсуваються вбік: тоді вони стають через один
    ends.sort(key=lambda end: end[0] if end[2][0] > 0 else -end[0])
    for line, here, out in ends:
        spots = [[a + b * away for a, b in zip(here, out)] for away in range(34, 130, 4)]
        at = next((spot for spot in spots if free(box(spot, str(line)))), None)
        if at is None:                       # місця немає: краще без номера, ніж нечитабельно
            continue
        taken.append(box(at, str(line)))
        draw.text(at, str(line), font=face, fill=color, anchor="mm",
                  stroke_width=3, stroke_fill=WHITE)
    return taken


class Boxes:
    """Зайняті прямокутники; пошук накладань лише серед сусідніх, бо номерів бувають сотні."""
    CELL = 90

    def __init__(self, boxes=()):
        self.cells = {}
        for box in boxes:
            self.add(box)

    def around(self, box):
        left, top, right, bottom = (int(v // self.CELL) for v in box)
        return ((x, y) for x in range(left, right + 1) for y in range(top, bottom + 1))

    def add(self, box):
        for cell in self.around(box):
            self.cells.setdefault(cell, []).append(box)

    def hit(self, box, but=()):
        """Чи накладається box на якийсь із зайнятих, крім перелічених у but."""
        return any(box[0] < old[2] and old[0] < box[2] and box[1] < old[3] and old[1] < box[3] and old not in but
                   for cell in self.around(box) for old in self.cells.get(cell, ()))


def point_labels(draw, spots, sizes, taken, main, names=None, reach=26):
    """Номери ПП біля позначок; де тісно, номер відсунуто далі, від позначки до нього йде лінія.

    Якщо місця не вистачає, усі номери дрібніші, див. LABELS; якщо й тоді не вміщаються, то
    підписано лише номери з main (за добу), знову великими.
    spots: {номер: (x, y) на карті}; sizes: {номер: діаметр позначки}; taken: прямокутники, які не
    можна закривати; names: {номер: текст підпису}, без нього сам номер ПП;
    reach: найдовша лінія до номера, у висотах шрифту.
    Повертає номери, які лишилися без підпису.
    """
    names = names or {n: mesa.label(n) for n in spots}
    rims = {n: size / 2 + 4 for n, size in sizes.items()}
    signs = {n: (x - rims[n], y - rims[n], x + rims[n], y + rims[n]) for n, (x, y) in spots.items()}
    all_signs = Boxes(signs.values())
    # позначка може стояти на номері лінії, тоді лінія від неї його неминуче перетинає
    under = {n: [box for box in taken if Boxes([box]).hit(sign)] for n, sign in signs.items()}
    # позначки, що налягають на цю: їх лінія перетинає, лише коли інакше номер не поставити
    close = {n: [box for box in signs.values() if Boxes([box]).hit(sign)] for n, sign in signs.items()}

    def spot(number, size, half, boxes, leaders, near=()):
        """(прямокутник номера, початок і кінець лінії, сама лінія) або None."""
        (x, y), radius = spots[number], rims[number]
        for away in range(4, reach * size, 12):
            for turn in (0, 180, 90, 270, 30, 330, 150, 210, 60, 300, 120, 240, 15, 345, 165, 195, 45, 315, 135,
                         225, 75, 285, 105, 255):
                dx, dy = math.cos(math.radians(turn)), math.sin(math.radians(turn))
                at = x + dx * (radius + away + half[0]), y + dy * (radius + away + half[1])
                box = at[0] - half[0], at[1] - half[1], at[0] + half[0], at[1] + half[1]
                if box[0] < 6 or box[1] < 6 or box[2] > draw.im.size[0] - 6 or box[3] > draw.im.size[1] - 6:
                    continue
                if boxes.hit(box) or all_signs.hit(box) or leaders.hit(box):
                    continue
                end = [min(max(v, low), high) for v, low, high in zip((x, y), box, box[2:])]
                length = math.dist((x, y), end) or 1
                start = [a + (b - a) * (radius - 1) / length for a, b in zip((x, y), end)]
                parts = max(1, round(math.dist(start, end) / 6))     # лінія як низка маленьких прямокутників
                line = [(px - 3, py - 3, px + 3, py + 3) for px, py in
                        ([p + (q - p) * i / parts for p, q in zip(start, end)] for i in range(parts + 1))]
                own = [signs[number], *under[number], *near]
                if not any(boxes.hit(part, own) or all_signs.hit(part, own) or leaders.hit(part) for part in line):
                    return box, start, end, line
        return None

    def arrange(order, size, halves):
        """([(номер, прямокутник, початок і кінець лінії)], номери без місця)."""
        boxes, leaders, ready, missed = Boxes(taken), Boxes(), [], []
        for number in order:
            if not (found := spot(number, size, halves[number], boxes, leaders)
                    or spot(number, size, halves[number], boxes, leaders, close[number])):
                missed.append(number)
                continue
            box, start, end, line = found
            boxes.add(box)
            for part in line:
                leaders.add(part)
            ready.append((number, box, start, end))
        return ready, missed

    def best(numbers):
        """(шрифт, розміщені номери, номери без місця): з кількох спроб та, де лінії найкоротші."""
        # спершу там, де позначки найближче одна до одної: у них найменше вільного місця
        crowd = sorted(numbers, key=lambda n: (-sum(math.dist(spots[n], p) < 250 for p in spots.values()), n))
        chosen = None
        for size in LABELS:
            face, order = font(size, bold=True), crowd
            halves = {n: (face.getlength(names[n]) / 2 + size * 0.2, size * 0.6) for n in numbers}
            for _ in range(8):
                ready, missed = arrange(order, size, halves)
                long = {n: math.dist(start, end) for n, _, start, end in ready}
                worth = len(missed), sum(v * v for v in long.values())
                if chosen is None or worth < chosen[0]:
                    chosen = worth, face, ready, missed
                if len(missed) > len(numbers) / 10 or not order:     # надто тісно: одразу дрібніші
                    break
                # кому місця не вистачило або лінія найдовша, той у наступній спробі стає першим
                ahead = missed or [max(long, key=long.get)]
                order = ahead + [n for n in order if n not in ahead]
            if not chosen[3]:
                break
        return chosen[1:]

    face, ready, missed = best(spots)
    if missed:
        face, ready, missed = best([n for n in spots if n in main])
        missed = spots.keys() - {number for number, *_ in ready}
    for _, _, start, end in ready:
        draw.line((*start, *end), fill=WHITE, width=7)
        draw.line((*start, *end), fill=BLACK, width=3)
    for number, box, _, _ in ready:
        draw.rectangle(box, fill=WHITE, outline=BLACK, width=2)
        draw.text(((box[0] + box[2]) / 2, (box[1] + box[3]) / 2), names[number], font=face,
                  fill=BLACK, anchor="mm")
    return missed


def runs(layer, gap=700):
    """Сусідні ПП однієї лінії, між якими не більше gap метрів: [[номери]]."""
    found = []
    for number in sorted(layer):
        if found and found[-1][-1] // 10000 == number // 10000 \
                and math.dist(layer[found[-1][-1]][:2], layer[number][:2]) <= gap:
            found[-1].append(number)
        else:
            found.append([number])
    return found


def run_name(run):
    """[12225243, 12225253, 12225255, 12225257] -> '1222/5243, 5253–5257'; пікети на лінії йдуть через один."""
    parts = []
    for flag in (number % 10000 for number in run):
        if parts and flag - parts[-1][-1] <= 2:
            parts[-1].append(flag)
        else:
            parts.append([flag])
    if parts[4:]:
        return f"{mesa.label(run[0])}–{run[-1] % 10000} ({len(run)})"
    return f"{run[0] // 10000}/" + ", ".join(f"{p[0]}–{p[-1]}" if p[1:] else str(p[0]) for p in parts)


def panel(draw, box):
    draw.rectangle(box, fill=WHITE, outline=BLACK, width=3)


def contour_sign(draw, zone, polygons, x, y):
    """Знак легенди: справжній контур площі, зменшений зі збереженням пропорцій."""
    rings = [ring for polygon in polygons for ring in polygon]
    east, north = zip(*(p[:2] for ring in rings for p in ring))
    width = 3                                # лінія теж має вміститися в розмір значка
    scale = min((CONTOUR_SIGN[0] - width) / (max(east) - min(east)),
                (CONTOUR_SIGN[1] - width) / (max(north) - min(north)))
    center = (max(east) + min(east)) / 2, (max(north) + min(north)) / 2
    for ring in rings:
        line = [(x + (p[0] - center[0]) * scale, y - (p[1] - center[1]) * scale) for p in ring]
        draw.line([*line, line[0], line[1]], fill=zone.line, width=width, joint="curve")


def with_legend(image, kind, table, zones, stations=0):
    """Додає під карту смугу: таблиця чисел ліворуч, зони праворуч.

    Карти йдуть у рапорт: жодних приміток про розрахунки чи брак даних тут не має бути,
    усе таке пишеться лише в журнал програми.

    Шаблон сталий: рядки, значки й ширини стовпців однакові за будь-яку дату, міняються
    лише числа; чого не знаємо, те тире.

    table: [(назва, English, стан або None, [текст для кожного стовпця])]; рядок None ділить
    таблицю на дві колонки, друга стоїть праворуч над зонами. stations: скільки метеостанцій на карті.
    """
    from PIL import Image, ImageDraw
    face, bold, small = font(38), font(38, bold=True), font(32)
    pad, groups = 36, KINDS[kind].groups
    across, bottom = image.size
    marks = [None, *groups] if len(groups) > 1 else list(groups)
    cut = table.index(None) if None in table else len(table)
    columns = table[:cut], table[cut + 1:]
    first = pad + max(bold.getlength(f"{ua} ") + small.getlength(f"/ {en}")
                      for ua, en, _, _ in filter(None, table)) + 50
    widths = [90 + bold.getlength("88 888 (88,8%)")] * len(marks)
    most = max(len(k.groups) for k in KINDS.values()) + 1       # стовпців на карті ПЗ
    side = round(first + most * widths[0] + 30)      # зони на обох картах на тому самому місці
    several = len(marks) > 1
    shown = [n for n in ZONES if zones.get(n)]
    most, row, zone_step, gap = max(map(len, columns)) + several, 56, ZONE_STEP, 24
    if image.size == REPORT:                 # легенда сталої висоти: рядки стоять рівномірно на всю смугу
        height, gap = LEGEND, 14
        row = min(62, (height - 2 * gap) // max(most, len(columns[1]) + len(shown)))
        zone_step = max(row, 48)
        gap = (height - row * most) // 2
    else:
        height = 2 * gap + max(row * most, row * len(columns[1]) + 12 + zone_step * len(shown))
    whole = Image.new("RGB", (across, bottom + height), WHITE)
    whole.paste(image, (0, 0))
    draw = ImageDraw.Draw(whole)
    draw.rectangle((0, bottom, across - 1, bottom + height - 1), outline=BLACK, width=3)
    draw.line((side, bottom, side, bottom + height), fill=BLACK, width=3)
    top = bottom + gap + row // 2
    if several:
        x = first
        for group, width in zip(marks, widths):
            draw.text((x + 50, top), groups[group] if group else "Усього / Total", font=small,
                      fill=BLACK, anchor="lm")
            x += width
        top += row
    for left, right, lines in ((0, side, columns[0]), (side, across, columns[1])):
        # числа не виходять за край смуги
        room = right - left - 86 - sum(widths[:-1]) - max((bold.getlength(line[3][-1]) for line in lines), default=0)
        for i, (ua, en, state, cells) in enumerate(lines):
            y = top + i * row
            if i % 2 == 0:
                draw.rectangle((left + 4, y - row // 2, right - 3, y + row // 2), fill=(240, 243, 248))
            tone = LETTERS.get(state, BLACK)
            draw.text((left + pad, y), ua, font=bold, fill=tone, anchor="lm")
            draw.text((left + pad + bold.getlength(f"{ua} "), y), f"/ {en}", font=small,
                      fill=LETTERS.get(state, (90, 90, 90)), anchor="lm")
            x = left + min(first, room)
            for group, width, cell in zip(marks, widths, cells):
                signs = [group] if group and cell else []
                if state in ("restored", "moved") and several:     # число лише загальне, тож обидва значки біля нього
                    signs = [] if group else list(groups)
                elif (state, "") in STYLES and kind == "DRILL":    # непробурені: лише загальне число
                    signs = [] if group else [""]
                for j, sign in enumerate(reversed(signs) if state else ()):
                    # готові: підкладка, поверх неї проєктний значок
                    for look in ("ready", "plan") if state == "ready" else (state,):
                        style = STYLES[look, sign]
                        under = look == "ready"
                        widest = STYLES["missed_day", "N"] if state in EQUIPMENT else style
                        stamp = dot(style, min(1.9, SIGN / widest.diameter)
                                    * (READY_SIZE if under else 1))
                        if under:
                            pale(stamp)
                        whole.paste(stamp, (round(x + 24 - 40 * j - stamp.width / 2),
                                            y - stamp.height // 2), stamp)
                draw.text((x + 50, y), cell, font=bold, fill=tone, anchor="lm")
                x += width
    half = ZONE_SIGN[0] // 2, ZONE_SIGN[1] // 2
    middle, y = side + pad + CONTOUR_SIGN[0] // 2, bottom + gap + CONTOUR_SIGN[1] // 2
    if columns[1]:
        y += row * len(columns[1]) + 12
    for name in reversed(shown):
        zone = ZONES[name]
        if zone.fill:
            color = tuple(255 - (255 - c) * zone.sign // 100 for c in zone.line)
            draw.rectangle((middle - half[0], y - half[1], middle + half[0], y + half[1]), fill=color)
        else:
            contour_sign(draw, zone, zones[name], middle, y)
        draw.text((side + pad + CONTOUR_SIGN[0] + 24, y), zone.text, font=face, fill=BLACK,
                  anchor="lm")
        y += zone_step
    if stations:
        x, y = across - 540, bottom + 310
        if image.size == REPORT:             # поруч із зонами, нижче чисел
            y = bottom + gap + row * len(columns[1]) + 12 + CONTOUR_SIGN[1] // 2 + zone_step
        put_pin(whole, station_pin(), x, y + STATION_SIZE // 2)
        draw.text((x + 70, y - 19), f"Метеостанції: {stations}", font=bold, fill=BLACK, anchor="lm")
        draw.text((x + 70, y + 23), "Weather stations", font=small, fill=(90, 90, 90), anchor="lm")
    return whole


def title(draw, kind, day):
    big, small = font(44, bold=True), font(32)
    text, second = KINDS[kind].title, f"{PLACE}, {day:%d.%m.%Y}"
    width = max(big.getlength(text), small.getlength(second)) + 60
    box = (0, 0, width, 124)
    panel(draw, box)
    draw.text((30, 42), text, font=big, fill=BLACK, anchor="lm")
    draw.text((30, 92), second, font=small, fill=BLACK, anchor="lm")
    return box


def north_arrow(draw):
    x, width = draw.im.size[0] - 1, 120
    box = (x - width, 0, x, 170)
    panel(draw, box)
    middle = x - width // 2
    draw.text((middle, 30), "N", font=font(38, bold=True), fill=BLACK, anchor="mm")
    draw.polygon([(middle, 54), (middle - 28, 150), (middle, 128)], fill=BLACK)
    draw.polygon([(middle, 54), (middle + 28, 150), (middle, 128)], fill=WHITE, outline=BLACK)
    return box


def scale_bar(draw, step):
    part, face = 1000 / step, font(27)
    left = draw.im.size[0] - part * SCALE_BAR - 80
    top = draw.im.size[1] - 92
    box = (left - 40, top, draw.im.size[0] - 1, draw.im.size[1] - 1)
    panel(draw, box)
    for km in range(SCALE_BAR + 1):
        x = left + km * part
        if km < SCALE_BAR:
            draw.rectangle((x, top + 52, x + part, top + 68), outline=BLACK, width=2,
                           fill=WHITE if km % 2 else BLACK)
        draw.text((x, top + 30), f"{km} км" if km == SCALE_BAR else str(km),
                  font=face, fill=BLACK, anchor="mm")
    return box


def grouped(number):
    return f"{number:,}".replace(",", " ")


def percents(parts, whole):
    """(відсоток суми, [відсотки частин]) від whole, з точністю до десятих.

    Частини округлено так, щоб показані відсотки в сумі давали показаний відсоток суми.
    """
    def text(tenths):
        return f"{tenths / 10:.1f}%".replace(".", ",").replace(",0%", "%")
    total = (2000 * sum(parts) + whole) // (2 * whole)
    tenths = [1000 * n // whole for n in parts]
    by_rest = sorted(range(len(parts)), key=lambda i: -(1000 * parts[i] % whole))
    for i in by_rest[:total - sum(tenths)]:
        tenths[i] += 1
    return text(total), [text(n) for n in tenths]


def draw_map(image, frame, kind, day, points, zones, target):
    """Малює пункти, зони й оформлення на підкладці image і зберігає у файл target.

    Повертає рядки для журналу.
    """
    from PIL import ImageDraw
    west, north, step = frame

    def place(p):
        return (p[0] - west) / step, (north - p[1]) / step

    image = zone_fill(image, zones, place)
    draw = ImageDraw.Draw(image)
    zone_lines(draw, zones, place)
    if kind == "RECORD":
        ready_marks(image, points, place)
    whole = {n: p for layer in points.layers.values() for n, p in layer.items()}
    taken, notes = line_labels(draw, whole, KINDS[kind].every, KINDS[kind].color, place), []
    for state in STATES:                     # пункти поверх зон, контуру й підписів ліній
        for group in ("", *KINDS[kind].groups):
            if not (layer := points.layers.get((state, group))):
                continue
            stamps = [dot(STYLES[state, group])]
            if state in ("recorded", *EQUIPMENT, *DAILY.values()) or state.startswith("under_day"):    # спершу облямівка під усіма значками шару
                stamps.insert(0, halo(STYLES[state, group]))
            for stamp in stamps:
                half = stamp.width / 2
                for point in layer.values():
                    x, y = place(point)
                    image.paste(stamp, (round(x - half), round(y - half)), stamp)
    if points.stations:
        pin = station_pin(STATION_LOOK)
        for name, spot in sorted(points.stations.items(), key=lambda s: place(s[1])[1]):     # ближчі зверху
            x, y = place(spot)
            put_pin(image, pin, x, y)
            if not name.startswith("#"):
                draw.text((x, y + 4), name, fill=BLACK, font=font(30, bold=True), anchor="mt",
                          stroke_width=5, stroke_fill=WHITE)
    panels = [title(draw, kind, day), north_arrow(draw), scale_bar(draw, step)]
    if kind == "LOST":
        spots, sizes = {}, {}
        for state in EQUIPMENT:              # позначки за добу останні: вони зверху й більші
            for number, point in points.layers.get((state, "N"), {}).items():
                spots[number], sizes[number] = place(point), STYLES[state, "N"].diameter
        fresh = {n for state in EQUIPMENT[2:] for n in points.layers.get((state, "N"), ())}
        if missed := point_labels(draw, spots, sizes, taken + panels, fresh):
            notes.append(f"усі номери ПП на карту не вміщаються, підписано лише за добу; без номера {len(missed)}: "
                         f"{listed(missed)}")
    if layer := points.layers.get((DAILY.get(kind), "N")):
        # сусідні позначки стоять впритул, тому один підпис на відрізок лінії
        size, groups = STYLES[DAILY[kind], "N"].diameter, runs(layer)
        middle = {run[len(run) // 2]: run_name(run) for run in groups}
        others = [(x - size / 2, y - size / 2, x + size / 2, y + size / 2)
                  for x, y in (place(p) for n, p in layer.items() if n not in middle)]
        if missed := point_labels(draw, {n: place(layer[n]) for n in middle}, dict.fromkeys(middle, size),
                                  taken + panels + others, middle, middle, 9):
            notes.append(f"на карті не вистачає місця для номерів ПП, відрізків без підпису: {len(missed)}")
    draw.rectangle((0, 0, image.width - 1, image.height - 1), outline=BLACK, width=3)
    image = with_legend(image, kind, points.table, zones, len(points.stations))
    target.parent.mkdir(parents=True, exist_ok=True)
    image.save(target, "JPEG", quality=QUALITY, subsampling=0, dpi=(300, 300))
    return notes


# ---------------------------------------------------------------- дані

# шари карти, таблиця легенди, рядки для журналу програми, координати метеостанцій
Points = namedtuple("Points", "layers table notes stations", defaults=((),))


def read_or_empty(reader, path):
    """Про пошкоджений файл пише перевірка топозагону; карта будується без нього."""
    try:
        return reader(path)
    except Exception:
        return {}


def number_in(row, at):
    """Число з графи; у Daily_report трапляється й сторонній текст."""
    return int(row[at]) if isinstance(row.get(at), float) else 0


def daily_totals(files, day):
    """З Daily_report: {вид: {графа: (за проєкт, за добу)}}, графи new, restored, moved."""
    def reader(path):
        book = xlsx.read(path)
        today = topo.daily_row(book, day)        # заодно перевіряє форму звіту
        rows = next(r for name, r in book.items() if name.startswith("Топо"))
        rows = [r for r in rows if (date := xlsx.as_date(r.get(0))) and date <= day]
        if today is None:
            return {}

        def moved(kind, row):
            value = number_in(row, topo.DAILY[kind]["again"][0])
            return value or (topo.moved_sources(row) if kind == "SPs" else 0)
        result = {}
        for kind, restored in (("RPs", 11), ("SPs", 21)):      # графи «Відновлення»
            new = topo.DAILY[kind]["new"][0]
            result[kind] = {
                "new": (sum(number_in(r, new) for r in rows), number_in(today, new)),
                "restored": (sum(number_in(r, restored) for r in rows), number_in(today, restored)),
                "moved": (sum(moved(kind, r) for r in rows), moved(kind, today))}
        return result
    return read_or_empty(reader, files["daily"]) if "daily" in files else {}


def dropped(files):
    """Випавші пункти з усіх аркушів «Випавші» у Bias: {вид: {номер: дескриптор}}."""
    result = {"RPs": {}, "SPs": {}}
    for name, rows in (read_or_empty(xlsx.read, files["bias"]) if "bias" in files else {}).items():
        if name.lower().startswith("випавші"):
            for row in rows:
                if number := next((n for v in row.values() if (n := topo.whole_number(v))), None):
                    kind = "RPs" if "_R" in name.upper() else "SPs"
                    result[kind][number] = str(row.get(0, "")).strip().upper()
    return result


def project_receivers(folder):
    """Основа розрахунків для ПП, два файли QC: (проєктні живі, випавші) або None."""
    found = []
    for word in ("живі", "випавші"):
        paths = [p for p in sorted(folder.glob("*")) if p.suffix.lower() == ".rps"
                 and word in p.name.lower()]
        if len(paths) != 1:
            return None
        found.append(mesa.read_points(paths[0], "R")[0])
    return found


def group_of(kind, code):
    """Група за кодом топозагону (S, E) або проєкту MESA (V1, E1)."""
    if kind == "RPs":
        return "R"
    return "E" if code[:1] in ("E", "Е") else "S"      # латинська або кирилична літера


def restored_points(redone, daily):
    """Номери повторних пунктів, які відновлено; решту перекоординовано.

    redone: {номер: зміщення від попередніх координат, м}. Файли топозагону стану не
    називають, тож кількості беремо з Daily_report. Якщо того дня було і те, і те, то
    відновленими вважаємо пункти з найменшим зміщенням: їх ставлять на старе місце.
    """
    moved = daily["moved"][1] if daily else len(redone)
    if daily and not daily["restored"][1]:
        moved = len(redone)
    by_shift = sorted(redone, key=redone.get)
    return set(by_shift[:max(0, len(redone) - moved)])


def listed(numbers, most=10):
    """Номери пунктів для журналу; довгий перелік обрізаємо."""
    numbers = sorted(numbers)
    rest = f" і ще {len(numbers) - most}" if len(numbers) > most else ""
    return ", ".join(map(mesa.label, numbers[:most])) + rest


def split_points(kind, files, before, adjoining, planned, ideal, gone, daily):
    """Ділить пункти за станом і групою та рахує числа для легенди.

    before: файл ALL за попередню дату або None: пункт, який у ньому вже був,
    а сьогодні є у файлі за день, перекоординовано або відновлено.
    adjoining: чи before саме за вчора. Тоді за добу розбито все, чого в ньому не було,
    навіть якщо топографи не внесли пункт у файл за день; так само рахує Daily_report.
    Інакше різниця загальних файлів охопила б кілька днів, тож беремо лише файл за день.
    planned: проєктні пункти; gone: {номер випавшого: дескриптор}; daily: з daily_totals.
    Випавші не входять ні до розбитих, ні до залишку.
    """
    layers, notes, short = {}, [], KINDS[kind].short

    def group(number, code):
        """Тип, як запроєктовано; код топозагону лише для пунктів, яких немає в проєкті."""
        design = planned.get(number) or ideal.get(number)
        return group_of(kind, design.code if design else code)

    def add(state, number, point, code):
        layers.setdefault((state, group(number, code)), {})[number] = point

    today = topo.read_staked(files[kind, "day"])[0] if (kind, "day") in files else {}
    everyone = {**topo.read_staked(files[kind, "all"])[0], **today}
    total = {n: p for n, p in everyone.items() if n not in gone}
    old = topo.read_staked(before)[0] if before else {}
    for number, point in total.items():
        add("all", number, point, point.code)
    redone = {n: math.dist(p[:2], old[n][:2]) for n, p in today.items()
              if n in old and n not in gone}
    restored = restored_points(redone, daily)
    for number in redone:
        add("restored" if number in restored else "moved", number, today[number],
            today[number].code)
    fresh = {n: p for n, p in (everyone if adjoining else today).items()
             if n not in old and n not in gone}
    for number, point in fresh.items():
        add("day", number, point, point.code)
    if absent := fresh.keys() - today.keys():
        notes.append(f"{short}: за добу враховано нові пункти із загального файла, яких немає "
                     f"у файлі за день ({len(absent)}): {listed(absent)}")
    if before and not adjoining:
        notes.append(f"{short}: попередні дані топозагону не за вчора, тому за добу пораховано "
                     "лише пункти з файла за день")
    if before and daily and len(fresh) != daily["new"][1]:
        notes.append(f"{short}: розбито за добу на карті {len(fresh)}, а за Daily_report "
                     f"{daily['new'][1]}")
    for number, mark in gone.items() if kind == "RPs" else ():
        known = everyone.get(number) or planned.get(number)
        if point := known or ideal.get(number):
            add("lost", number, point, known.code if known else mark)
    for number, point in planned.items():
        if number not in total and number not in gone:
            add("plan", number, point, point.code)

    groups = KINDS[kind].groups
    plan = {g: sum(group_of(kind, p.code) == g for p in planned.values()) for g in groups}
    count = {s: {g: len(layers.get((s, g), {})) for g in groups} for s in STATES}
    several = len(groups) > 1

    def cells(values, share=True):
        """Тексти стовпців: усього (якщо груп кілька) і для кожної групи.

        Усі відсотки від усіх проєктних пунктів, тож типи в сумі дають «Усього».
        """
        numbers = [values[g] for g in groups]
        texts = [grouped(n) for n in (sum(numbers), *numbers)]
        if share and planned:
            total, parts = percents(numbers, len(planned))
            texts = [f"{text} ({part})" for text, part in zip(texts, (total, *parts))]
        return texts if several else texts[1:]

    again = len(redone)
    repeated = len(today) - daily["new"][1] if daily and (kind, "day") in files else again
    blank = [""] * (len(groups) if several else 0)
    unknown = ["–"] * (len(groups) + several)

    # склад рядків не залежить від даних: чого не знаємо, те тире, а причина в журналі.
    # спершу рядки з відсотками, усі від усіх проєктних, потім рядки без відсотків
    table = []
    table.append((f"Проєктні {short}", "Planned", None, cells(plan) if planned else unknown))
    table.append(("Розбито за проєкт", "Surveyed to date", "all", cells(count["all"])))
    today_cells = cells(count["day"])
    if not before and repeated > 0:          # повторних не відрізнити: число з Daily_report
        new = daily["new"][1]
        share = f" ({percents([new], len(planned))[0]})" if planned else ""
        today_cells = [grouped(new) + share] + unknown[1:]
        notes.append(f"{short}: повторно розбиті ({repeated}) кольором не виділено, бо на ПК "
                     "немає даних топозагону за попередню дату. Введіть спершу її, потім цю")
    if (kind, "day") not in files and (not daily or any(counts[1] for counts in daily.values())):
        # нуль без файла за день ще не означає, що роботи не було
        notes.append(f"{short}: НЕМАЄ файла за день, повторні пункти на карті не позначено")
        if not adjoining:
            today_cells = unknown
    table.append(("Розбито за добу", "Surveyed today", "day", today_cells))
    table.append(("Залишилось розбити", "Remaining", "plan",
                  cells(count["plan"]) if planned else unknown))
    if kind == "RPs":
        table.append(("Випавші", "Dropped", "lost", cells(count["lost"])))
    # відновлені й перекоординовані: лише загальні числа з Daily_report. За типами їх за
    # проєкт не розділити
    for at, period, english in ((0, "за проєкт", "to date"), (1, "за добу", "today")):
        for ua, en, key in (("Відновлено", "Restored", "restored"),
                            ("Перекоординовано", "Re-surveyed", "moved")):
            number = grouped(daily[key][at]) if daily else "–"
            table.append((f"{ua} {period}", f"{en} {english}", key if at else None,
                          [number] + blank))
    if daily:
        if before and repeated != again:
            notes.append(f"{short}: повторних на карті {again}, а за Daily_report {repeated}. "
                         f"На карті: {listed(redone)}")
        if restored and len(restored) < again:
            notes.append(f"{short}: котрі з {again} повторних відновлено, файли не кажуть; на карті "
                         f"відновленими показано {len(restored)} з найменшим зміщенням, до "
                         f"{max(redone[n] for n in restored):.1f} м".replace(".", ","))
        by_columns = daily["restored"][1] + daily["moved"][1]
        if repeated != by_columns:
            notes.append(f"{short}: у файлі за день повторних {repeated}, а в графах "
                         f"Daily_report відновлено й перекоординовано {by_columns}")
    else:
        notes.append(f"{short}: немає рядка Daily_report за цю дату, тому відновлені й "
                     f"перекоординовані в легенді без чисел; повторних у файлі за день {again}")

    if done := len(gone.keys() & everyone.keys()):
        notes.append(f"{short}: розбиті топографами, але випавші: {done}, у числа не входять")
    if planned:
        still, alien = len(gone.keys() & planned.keys()), len(total.keys() - planned.keys())
        if still or alien:
            notes.append(f"{short}: випавші, але активні в проєкті MESA: {still}; розбиті, яких "
                         f"немає в проєкті: {alien}. Через них залишок не дорівнює різниці")
        for old_group, new_group, text in (("E", "S", "з вибухових на вібраційні"),
                                           ("S", "E", "з вібраційних на вибухові")):
            changed = sum(group_of(kind, planned[n].code) == old_group
                          and group_of(kind, p.code) == new_group
                          for n, p in total.items() if n in planned)
            if changed:
                notes.append(f"{short}: топографи змінили тип {changed} пунктів {text}, "
                             "на карті й у таблиці вони показані за проєктним типом")
    notes.append(f"{short}: " + "; ".join(f"{ua[0].lower()}{ua[1:]} {values[0]}"
                                          for ua, _, _, values in table))
    return Points(layers, table, notes)


def earlier_all(earlier, kind):
    """Останній файл ALL цього виду за попередні дати: (шлях, дата папки) або (None, "").

    У папці за вчора може бути лише один із двох файлів ALL. Без цього пошуку всі пункти
    другого виду вважалися б розбитими за добу.
    """
    folders = sorted(earlier.parent.glob("20??-??-??"), reverse=True) if earlier else ()
    for folder in folders:
        if folder.name <= earlier.name:
            if path := topo.find_files(folder)[0].get((kind, "all")):
                return path, folder.name
    return None, ""


def survey(topo_folder, earlier, project, ideal_folder, maps_folder, day, targets):
    """Карти прогресу топозйомки за день, ПП і ПЗ окремо. Повертає рядки для звіту.

    earlier: папка топозагону за попередню дату або None;
    project: {'S': шлях, 'R': шлях} файлів SPS проєкту MESA за цей день або None;
    targets: {'RPs': файл карти, 'SPs': файл карти}.
    """
    if not has_pillow():
        raise MapError("не встановлено бібліотеку Pillow, програма пропонує її під час запуску")
    files, _ = topo.find_files(topo_folder)
    missing = [f"{kind}_ALL" for kind in SURVEY if (kind, "all") not in files]
    if missing:
        raise MapError(f"немає файлу {' і '.join(missing)} топозагону")
    yesterday = (day - dt.timedelta(days=1)).isoformat()
    daily, gone, ready = daily_totals(files, day), dropped(files), {}
    zones, notes = read_zones(maps_folder / "00_Zones")
    if not project:
        notes.append("НЕМАЄ проєкту MESA за цю дату: проєктні ПЗ і залишок на карті не показано")
    base = project_receivers(ideal_folder.parent / PROJECT_RPS)
    if not base:
        notes.append(f"немає файлів живих і випавших ПП у {ideal_folder.parent / PROJECT_RPS}; "
                     "ПП пораховано за проєктом MESA і Bias")
    for kind, letter, suffix in (("RPs", "R", ".rps"), ("SPs", "S", ".sps")):
        planned = mesa.read_points(project[letter], letter)[0] if project else {}
        ideal = mesa.read_points(mesa.one_file(ideal_folder, suffix), letter)[0]
        if kind == "SPs" and not project:
            # ідеальні ПЗ мають інші типи, ніж проєкт, тож підставляти їх не можна
            ideal = {}
            notes.append("ПЗ: типи на карті за кодами топозагону, бо немає проєкту MESA за цю дату")
        if kind == "RPs" and base:
            planned, ideal = base[0], base[1]
            gone[kind] = dict.fromkeys(base[1], "R")
        elif kind == "SPs" and gone[kind]:
            # ПЗ рахуємо за проєктом MESA: доки пункт у ньому активний, він у залишку.
            # Bias є не щодня, і числа не повинні від цього стрибати
            notes.append(f"ПЗ: топографи записали в Bias випавшими ({len(gone[kind])}), числа на "
                         f"карті їх не враховують: {listed(gone[kind], 30)}")
            gone[kind] = {}
        before, since = earlier_all(earlier, kind)
        ready[kind] = split_points(kind, files, before, since == yesterday,
                                   planned, ideal, gone[kind], daily.get(kind))
        notes += ready[kind].notes
    # обидві карти в тих самих межах
    frame = view([p[:2] for points in ready.values() for layer in points.layers.values()
                  for p in layer.values()]
                 + [p for rings in zones.get("01_Contour", ()) for p in rings[0]], REPORT)
    image = background(basemap(maps_folder), *frame, REPORT)
    for kind, points in ready.items():
        draw_map(image.copy(), frame, kind, day, points, zones, targets[kind])
    return notes


# ---------------------------------------------------------------- ноди

def point_classes(nodes, placing):
    """{номер ПП: один клас помилки або ''}, тож у сумах кожен ПП рахується раз.

    Не на місці важливіше за стан ноди; якщо на ПП кілька нод, лишається важливіша помилка.
    """
    order, state = ["", *reversed(FAILS), "placing"], {}
    for number, kind in nodes:
        kind = "placing" if number in placing else kind
        state[number] = max(state.get(number, ""), kind, key=order.index)
    return state


def node_points(nodes, live, dropped, staked, placing, active):
    """Шари й легенда карти нод. Усі відсотки від ПП активної розстановки.

    nodes: [(номер ПП, клас помилки з FAILS або '')]; placing: номери ПП з помилками
    розміщення нод; live, dropped: {номер: точка} проєктних і випавших ПП;
    staked: вибиті топографами ПП за цю дату або None;
    active: номери ПП активної розстановки або None, якщо її не визначено.
    """
    state, known = point_classes(nodes, placing), active is not None
    within = active if known else live.keys()
    layers, places = {("lost", "N"): dict(dropped)}, {**(staked or {}), **dropped, **live}
    for number, point in live.items():
        if number in state:
            layer = "outside" if number not in within else state[number] or "good"
        elif known and number in active:
            layer = "missing"
        else:
            layer = "all" if number in (staked or ()) else "plan"
        layers.setdefault((layer, "N"), {})[number] = point
    count = {s: len(layers.get((s, "N"), ())) for s in STATES}
    critical = sum(count[k] for k in CRITICAL)
    beyond = state.keys() - within
    # на карті червоні всі, і поза активною розстановкою
    layers["placing", "N"] = {n: places[n] for n in placing if n in places}

    def text(number):
        if not known:                        # від чого рахувати відсоток, невідомо
            return [grouped(number)]
        return [f"{grouped(number)} ({percents([number], len(active))[0]})"]

    def plain(number, sure=True):
        return [grouped(number) if sure else "–"]
    topo_known = staked is not None          # без топоданих не знаємо, де точки вже вибито
    table = [
        ("Активна розстановка", "Active spread", None, text(len(active)) if known else ["–"]),
        ("Ноди встановлено", "Deployed", None, text(len(state.keys() & within))),
        ("Ноди без помилок", "No errors", "good", text(count["good"])),
        ("Критичний статус", "Critical status", None, text(critical)),
        *((f"   {ua}", en, kind, text(count[kind]) if known or kind != "missing" else ["–"])
          for kind, (ua, en) in CRITICAL.items()),
        (*FAILS["noise"], "noise", text(count["noise"])),
        None,                                # далі друга колонка легенди
        ("Ноди поза активною", "Outside spread", "outside", plain(len(beyond), known)),
        ("   з них не на місці", "Misplaced", "placing", plain(len(beyond & set(placing)))),
        ("Проєктні ПП", "Planned", None, plain(len(live))),
        ("Розбито, ноди немає", "Surveyed, no node", "all", plain(count["all"], topo_known)),
        ("Ще не розбито", "Not surveyed yet", "plan", plain(count["plan"], topo_known)),
        ("Випавші за проєктом", "Dropped by project", "lost", plain(len(dropped))),
    ]
    notes = ["; ".join(f"{ua.strip()} {cells[0]}" for ua, _, _, cells in filter(None, table))]
    if strange := len(state.keys() - live.keys()):
        notes.append(f"ПП з нодами поза списком живих: {strange}, у відсотки не входять")
    if hidden := len(set(placing) - places.keys()):
        notes.append(f"помилки розміщення без відомих координат, не на карті: {hidden}")
    if not known:
        notes.append("активну розстановку не визначено, тому відсотків у легенді немає")
    if not topo_known:
        notes.append("немає придатного RPs_ALL за цю дату: розбиті й нерозбиті ПП не розділено")
    return Points(layers, table, notes)


def layout_points(laid, work, live, dropped, staked, active, stations=None):
    """Шари й легенда карти розстановки обладнання.

    laid: номери ПП, де сьогодні стоять ноди; work: {шар: номери ПП} роботи за добу або None,
    якщо немає вчорашніх даних; stations: {назва: координати} метеостанцій; решта, як у node_points.
    Відсотки від активної розстановки.
    """
    places = {**(staked or {}), **dropped, **live}
    done = work or {}
    busy = set(laid).union(*done.values())
    layers = {("empty", "N"): {n: p for n, p in live.items() if n not in busy},
              ("laid", "N"): {n: places[n] for n in laid if n in places}}
    for state, numbers in done.items():
        layers[state, "N"] = {n: places[n] for n in numbers if n in places}

    def daily(*states):
        """Клітинки легенди: сума шарів states, далі кожен шар; відсотки шарів дають суму."""
        if work is None:                     # без вчорашнього файлу роботу за добу не видно
            return [["–"]] * (len(states) + 1)
        counts = [len(work[state]) for state in states]
        numbers = [sum(counts), *counts]
        if not active:
            return [[grouped(n)] for n in numbers]
        total, parts = percents(counts, len(active))
        return [[f"{grouped(n)} ({share})"] for n, share in zip(numbers, (total, *parts))]
    verified, checked, turned = daily("checked", "turned")
    table = [
        ("Загальна розстановка", "Lay-out", "laid", [grouped(len(laid))]),
        ("Розстановка за добу", "Daily lay-out", "fresh", daily("fresh")[0]),
        # заміна ноди теж верифікація, як у дейліках
        ("Верифікація за добу", "Daily verification", None, verified),
        ("   перевірено", "Checked", "checked", checked),
        ("   ротація", "Rotation", "turned", turned),
        ("Збір за добу", "Daily pick-up", "picked", daily("picked")[0]),
        None,                                # далі друга колонка легенди
        ("Активна розстановка", "Active spread", None,
         [f"{grouped(len(active))} (100%)" if active else "–"]),
        ("Проєктні ПП", "Planned", None, [grouped(len(live))]),
        ("Проєктні ПП без нод", "No node", "empty", [grouped(len(live.keys() - set(laid)))]),
    ]
    notes = ["; ".join(f"{ua.strip()} {cells[0]}" for ua, _, _, cells in filter(None, table))]
    if hidden := len(busy - places.keys()):
        notes.append(f"ПП без відомих координат, не на карті: {hidden}")
    if stations:
        notes.append(f"Метеостанцій на карті: {len(stations)}: {', '.join(stations)}")
    return Points(layers, table, notes, stations or {})


def daily_points(kind, numbers, live, dropped, staked):
    """Шари й легенда карти розмотки (LAY) чи підмотки (TURN) за добу; numbers: ПП цієї роботи.

    На карті лише ці ПП. Шару "lines" немає в STATES: його точок не видно, за ними підписано лінії.
    """
    places, state = {**(staked or {}), **dropped, **live}, DAILY[kind]
    work = ("Розмотано за добу", "Daily lay-out") if kind == "LAY" else ("Підмотано за добу", "Daily pick-up")
    layers = {("lines", "N"): dict(live), (state, "N"): {n: places[n] for n in numbers if n in places}}
    hidden = numbers - places.keys()
    return Points(layers, [(*work, state, [grouped(len(numbers))])],
                  [f"ПП без відомих координат, не на карті: {listed(hidden)}"] if hidden else [])


def daily_map(kind, numbers, live, dropped, staked, maps_folder, day, target):
    """Карта розмотки чи підмотки за добу у файл target. Повертає рядки для журналу."""
    return equipment_map(kind, daily_points(kind, numbers, live, dropped, staked),
                         live, dropped, maps_folder, day, target)


def node_map(nodes, live, dropped, staked, placing, active, maps_folder, day, target):
    """Карта стану нод за день у файл target. Повертає рядки для журналу."""
    return equipment_map("NODES", node_points(nodes, live, dropped, staked, placing, active),
                         live, dropped, maps_folder, day, target)


def layout_map(laid, work, live, dropped, staked, active, stations, maps_folder, day, target):
    """Карта розстановки обладнання за день у файл target. Повертає рядки для журналу."""
    points = layout_points(laid, work, live, dropped, staked, active, stations)
    return equipment_map("LAYOUT", points, live, dropped, maps_folder, day, target)


def recording_points(before, today, planned, ready):
    """Шари й легенда карти відпрацювання, оформлення як на карті розбивки ПЗ.

    Усі відсотки від усіх проєктних ПЗ. Готові до відпрацювання входять до залишку.

    before: {номер: station.Shot} за попередні дні; today: те саме за добу або None, якщо
    даних станції за неї немає; planned: {номер: точка} активних ПЗ проєкту MESA або None;
    ready: номери ПЗ, які можна відпрацювати з теперішніми нодами, або None, якщо невідомо.
    """
    groups, plan = KINDS["RECORD"].groups, planned or {}
    done = {**before, **(today or {})}
    if not plan and not done:
        raise MapError("немає ні проєкту MESA за цю дату, ні відпрацьованих ПЗ")
    left = plan.keys() - done.keys()
    open_now = left & set(ready or ())

    def split(numbers):
        """{група: {номер: точка}}; тип за проєктом, для ПЗ поза проєктом за записом станції."""
        parts = {g: {} for g in groups}
        for n in numbers:
            group = group_of("SPs", plan[n].code) if n in plan else done[n].group
            parts[group][n] = (plan[n].x, plan[n].y) if n in plan else (done[n].x, done[n].y)
        return parts

    def cells(numbers, share=True):
        if numbers is None:
            return ["–"] * (len(groups) + 1)
        counts = [len(part) for part in split(numbers).values()]
        texts = [grouped(n) for n in (sum(counts), *counts)]
        if share and plan:
            total, parts = percents(counts, len(plan))
            texts = [f"{text} ({part})" for text, part in zip(texts, (total, *parts))]
        return texts

    layers = {(state, group): part for state, numbers in
              (("ready", open_now), ("plan", left), ("shot", done.keys()),
               ("recorded", today or ()))
              for group, part in split(numbers).items()}
    table = [
        ("Проєктні ПЗ", "Planned", None, cells(plan if planned else None, share=False)),
        ("Відпрацьовано за проєкт", "Recorded to date", "shot", cells(done)),
        ("Відпрацьовано за добу", "Recorded today", "recorded", cells(today)),
        ("Залишилось відпрацювати", "Remaining", "plan", cells(left if planned else None)),
        ("   готові до відпрацювання", "Ready to shoot", "ready",
         cells(open_now if planned and ready is not None else None)),
    ]
    notes = ["; ".join(f"{ua.strip()} {values[0]}" for ua, _, _, values in table)]
    if planned and (alien := done.keys() - plan.keys()):
        notes.append(f"відпрацьовані ПЗ, не активні в проєкті MESA за цю дату: {len(alien)}: "
                     f"{listed(alien)}")
    if again := before.keys() & (today or {}).keys():
        notes.append(f"відпрацьовано повторно, у «за проєкт» раз: {len(again)}: {listed(again)}")
    return Points(layers, table, notes)


def recording_map(before, today, planned, ready, live, dropped, maps_folder, day, target):
    """Карта прогресу відпрацювання за день у файл target. Повертає рядки для журналу."""
    return equipment_map("RECORD", recording_points(before, today, planned, ready),
                         live, dropped, maps_folder, day, target)


NOT_EXPLOSIVE = "пробурені, але не вибухові в проєкті MESA"


def drilling_points(days, day, planned, shot):
    """Шари й легенда карти буріння. Усі відсотки від проєктних вибухових ПЗ.

    days: {день: {номер: drilling.Hole}}; planned: {номер: точка} активних ПЗ проєкту MESA
    або None. Пробурене рахується за датами у файлі бурового загону, фактичний розмір
    недобурених - з його приміток. shot: номери ПЗ, відпрацьованих до дня day включно:
    недобурені свердловини добурюють під час відпрацювання, тож ці ПЗ вже пробурені повністю.
    days[day] = None: файл буріння старіший за цей день, скільки пробурено за добу, невідомо.
    """
    groups = KINDS["DRILL"].groups
    plan = {n: p for n, p in (planned or {}).items() if group_of("SPs", p.code) == "E"}
    done = {n: hole for date in sorted(days) if date <= day for n, hole in (days[date] or {}).items()}
    today = days.get(day, {})
    left = plan.keys() - done.keys()
    # {(тип, місце кольору): [розміри]}; зайві розміри ділять останнє місце
    sizes = {g: list(dict.fromkeys(h.size for h in done.values() if h.group == g and not h.full))
             for g in groups}
    slots = {}
    for g in groups:
        for i, size in enumerate(sizes[g]):
            slots.setdefault((g, min(i, len(UNDER[g]) - 1)), []).append(size)

    def share(counts):
        """Тексти чисел стовпця; відсотки частин у сумі дають відсоток усього."""
        if not plan:
            return [grouped(n) for n in counts]
        return [f"{grouped(n)} ({part})" for n, part in zip(counts, percents(counts, len(plan))[1])]

    def block(ua, en, holes, full_state, under_state):
        """Шари й рядки легенди за проєкт або за добу: разом, повністю, кожен вид недобурених."""
        layers, columns = {}, []
        for n, hole in holes.items():
            if hole.full or n in shot:
                state = full_state
            else:
                at = min(sizes[hole.group].index(hole.size), len(UNDER[hole.group]) - 1)
                state = f"{under_state}{at}"
            place = (planned or {}).get(n, hole)             # місце за проєктом, як на карті відпрацювання
            layers.setdefault((state, hole.group), {})[n] = place.x, place.y

        def count(state, group):
            return len(layers.get((state, group), ()))
        by_group = [sum(h.group == g for h in holes.values()) for g in groups]
        whole = [grouped(n) for n in (len(holes), *by_group)]
        if plan:
            total, parts = percents(by_group, len(plan))
            whole = [f"{text} ({part})" for text, part in zip(whole, (total, *parts))]
        full = [count(full_state, g) for g in groups]
        under = {(g, at): count(f"{under_state}{at}", g) for g, at in slots}
        columns.append(share([sum(full), *under.values()]))
        for g, number in zip(groups, full):
            own = {slot: n for slot, n in under.items() if slot[0] == g}
            texts = share([number, *own.values()])
            named = dict(zip(own, texts[1:]))
            columns.append([texts[0], *(named.get(slot, "") for slot in under)])
        lines = [(ua, en, None, whole), ("   повністю", "Completed", full_state, [c[0] for c in columns])]
        for i, ((g, at), named) in enumerate(slots.items(), 1):
            lines.append((f"   недобурено: {', '.join(ua for ua, _ in named)}",
                          ", ".join(en for _, en in named), f"{under_state}{at}", [c[i] for c in columns]))
        return layers, lines

    all_layers, all_lines = block("Пробурено за проєкт", "Drilled to date", done, "shot", "under")
    day_layers, day_lines = block("Пробурено за добу", "Drilled today", today or {}, "recorded", "under_day")
    if today is None:
        day_lines = [(*line[:3], [cell and "–" for cell in line[3]]) for line in day_lines]
    layers = {("plan", ""): {n: (plan[n].x, plan[n].y) for n in left}, **all_layers, **day_layers}
    blank = [""] * len(groups)
    remaining = f"{grouped(len(left))} ({percents([len(left)], len(plan))[0]})" if plan else "–"
    table = [("Проєктні вибухові ПЗ", "Planned", None, [grouped(len(plan)) if plan else "–"] + blank),
             *all_lines, *day_lines,
             ("Залишилось пробурити", "Remaining", "plan", [remaining] + blank)]
    notes = ["; ".join(f"{ua.strip()} {values[0]}" for ua, _, _, values in table)]
    if finished := [n for n, hole in done.items() if not hole.full and n in shot]:
        notes.append(f"недобурені, але вже відпрацьовані, враховано як пробурені повністю: {len(finished)}")
    if plan and (alien := done.keys() - plan.keys()):
        notes.append(f"{NOT_EXPLOSIVE}: {len(alien)}: {listed(alien)}")
    return Points(layers, table, notes)


def drilling_map(days, planned, shot, live, dropped, maps_folder, day, target):
    """Карта прогресу буріння за день у файл target. Повертає рядки для журналу."""
    return equipment_map("DRILL", drilling_points(days, day, planned, shot),
                         live, dropped, maps_folder, day, target)


def lost_points(found, live, dropped, staked):
    """Шари й легенда карти втраченого обладнання.

    found: шари equipment.on_day, {шар: [Item]}; решта, як у node_points.
    Проєктні ПП усі однакові, є на них ноди чи ні. За добу - це частина загальної кількості, значки за добу зверху.
    """
    places = {**(staked or {}), **dropped, **live}
    layers, unknown = {("empty", "N"): dict(live)}, set()
    for state, events in found.items():
        layers[state, "N"] = {e.point: places[e.point] for e in events if e.point in places}
        unknown |= {e.point for e in events} - places.keys()

    def number(*states):
        return [grouped(sum(len(found[state]) for state in states))]
    table = [
        ("Втрачено та пошкоджено", "Lost and damaged", None, number("missed", "damaged")),
        ("   не знайдено", "Lost", "missed", number("missed")),
        ("   пошкоджено", "Damaged", "damaged", number("damaged")),
        ("Не знайдено за добу", "Lost today", "missed_day", number("missed_day")),
        ("Пошкоджено за добу", "Damaged today", "damaged_day", number("damaged_day")),
        ("Знайдені/Відновлені за добу", "Found/Recovered today", "found", number("found")),
        None,                                # далі друга колонка легенди
        ("Проєктні ПП", "Planned", "empty", [grouped(len(live))]),
    ]
    notes = ["; ".join(f"{ua.strip()} {cells[0]}" for ua, _, _, cells in filter(None, table))]
    if unknown:
        notes.append(f"ПП без відомих координат, не на карті: {len(unknown)}: {listed(unknown)}")
    return Points(layers, table, notes)


def lost_map(found, live, dropped, staked, maps_folder, day, target):
    """Карта втраченого обладнання за день у файл target. Повертає рядки для журналу."""
    return equipment_map("LOST", lost_points(found, live, dropped, staked),
                         live, dropped, maps_folder, day, target)


def equipment_map(kind, points, live, dropped, maps_folder, day, target):
    """Малює карту нод чи відпрацювання; межі цих карт однакові."""
    if not has_pillow():
        raise MapError("не встановлено бібліотеку Pillow, програма пропонує її під час запуску")
    zones, notes = read_zones(maps_folder / "00_Zones")
    size = SIZE if kind in DAILY else REPORT
    frame = view([p[:2] for p in (*live.values(), *dropped.values())]
                 + [p for rings in zones.get("01_Contour", ()) for p in rings[0]], size)
    unlabeled = draw_map(background(basemap(maps_folder), *frame, size), frame, kind, day, points, zones, target)
    return notes + points.notes + unlabeled
