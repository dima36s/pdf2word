"""OCR сканированных страниц.

Страница-скан рендерится в картинку, Tesseract возвращает hOCR (строки, слова, координаты,
оценку кегля, области-иллюстрации). Из этого собирается новая PDF-страница того же размера
с настоящим (видимым) текстом в тех же позициях и с вырезанными иллюстрациями — дальше её
обрабатывает pdf2docx как обычную текстовую страницу: абзацы, отступы, колонки, картинки.
"""
from __future__ import annotations

import io
import logging
import math
import os
import re
import shutil
import statistics
import subprocess
import xml.etree.ElementTree as ET
from dataclasses import dataclass, field
from functools import lru_cache
from pathlib import Path

import pymupdf
from PIL import Image

from .config import settings

log = logging.getLogger(__name__)

X_SIZE_TO_PT = 0.91          # x_size из hOCR ≈ 0.91 кегля (откалибровано на Liberation Serif/Sans)
MAX_RENDER_PIXELS = 40_000_000
TESSERACT_TIMEOUT = 180

LANG_NAMES = {
    "rus": "Русский", "eng": "English", "ukr": "Українська", "bel": "Беларуская", "kaz": "Қазақша",
    "deu": "Deutsch", "fra": "Français", "spa": "Español", "ita": "Italiano", "por": "Português",
    "pol": "Polski", "nld": "Nederlands", "tur": "Türkçe", "chi_sim": "中文 (简体)", "chi_tra": "中文 (繁體)",
    "jpn": "日本語", "kor": "한국어", "ara": "العربية", "heb": "עברית", "hin": "हिन्दी", "tha": "ไทย",
    "vie": "Tiếng Việt", "ind": "Bahasa Indonesia",
}

_SERIF_FONTS = [
    "/usr/share/fonts/truetype/liberation/LiberationSerif-Regular.ttf",
    "/usr/share/fonts/truetype/liberation2/LiberationSerif-Regular.ttf",
    "/usr/share/fonts/liberation-serif/LiberationSerif-Regular.ttf",
    "/usr/share/fonts/liberation/LiberationSerif-Regular.ttf",
    "/usr/share/fonts/truetype/dejavu/DejaVuSerif.ttf",
    "C:/Windows/Fonts/times.ttf",
    "/Library/Fonts/Times New Roman.ttf",
]


class OcrError(Exception):
    pass


# --------------------------------------------------------------------------- окружение

def tesseract_available() -> bool:
    return settings.ocr_enabled and shutil.which(settings.tesseract_cmd) is not None


@lru_cache(maxsize=1)
def available_languages() -> list[str]:
    if not tesseract_available():
        return []
    try:
        out = subprocess.run([settings.tesseract_cmd, "--list-langs"], capture_output=True,
                             text=True, timeout=20).stdout
    except Exception:
        return []
    langs = [ln.strip() for ln in out.splitlines()[1:] if ln.strip()]
    return [lang for lang in langs if lang not in ("osd", "equ")]


def resolve_lang(lang: str | None) -> str:
    """Оставляет только установленные языки; 'rus+eng' по умолчанию."""
    have = set(available_languages())
    wanted = [p for p in re.split(r"[+,\s]+", lang or settings.ocr_default_lang) if p]
    ok = [p for p in wanted if p in have]
    if not ok:
        ok = [p for p in ("rus", "eng") if p in have] or sorted(have)[:1]
    if not ok:
        raise OcrError("Для Tesseract не установлено ни одного языка.")
    return "+".join(ok)


@lru_cache(maxsize=1)
def ocr_font_file() -> str:
    env = os.environ.get("OCR_FONT")
    if env and Path(env).is_file():
        return env
    for path in _SERIF_FONTS:
        if Path(path).is_file():
            return path
    if shutil.which("fc-match"):
        try:
            out = subprocess.run(["fc-match", "-f", "%{file}", "serif:lang=ru"], capture_output=True,
                                 text=True, timeout=10).stdout.strip()
            if out and Path(out).is_file():
                return out
        except Exception:
            pass
    raise OcrError("Не найден шрифт с кириллицей для распознанного текста (установите fonts-liberation).")


@lru_cache(maxsize=1)
def ocr_bold_font_file() -> str | None:
    env = os.environ.get("OCR_FONT_BOLD")
    if env and Path(env).is_file():
        return env
    reg = Path(ocr_font_file())
    for cand in (reg.name.replace("Regular", "Bold"), reg.stem + "-Bold" + reg.suffix,
                 reg.name.replace(".ttf", "bd.ttf")):
        path = reg.with_name(cand)
        if path != reg and path.is_file():
            return str(path)
    return None


# --------------------------------------------------------------------------- tesseract

def _run_tesseract(png: bytes, args: list[str]) -> bytes:
    env = {**os.environ, "OMP_THREAD_LIMIT": "1"}
    try:
        proc = subprocess.run([settings.tesseract_cmd, "stdin", "stdout", *args], input=png,
                              capture_output=True, timeout=TESSERACT_TIMEOUT, env=env)
    except subprocess.TimeoutExpired as exc:
        raise OcrError("Распознавание страницы заняло слишком много времени.") from exc
    if proc.returncode != 0:
        raise OcrError(proc.stderr.decode(errors="ignore")[-300:] or "tesseract failed")
    return proc.stdout


def _png(img: Image.Image) -> bytes:
    buf = io.BytesIO()
    img.save(buf, format="PNG", compress_level=1)
    return buf.getvalue()


def detect_rotation(gray: Image.Image) -> int:
    """Угол (0/90/180/270), на который надо повернуть страницу по часовой стрелке."""
    small = gray.reduce(2) if min(gray.size) > 1600 else gray
    try:
        out = _run_tesseract(_png(small), ["--psm", "0", "-l", "osd", "--dpi", "150"]).decode(errors="ignore")
    except OcrError:
        return 0
    rot = re.search(r"Rotate:\s*(\d+)", out)
    conf = re.search(r"Orientation confidence:\s*([\d.]+)", out)
    if not rot or not conf or float(conf.group(1)) < 2.0:
        return 0
    return int(rot.group(1)) % 360


# --------------------------------------------------------------------------- линии таблиц

Rect = tuple[float, float, float, float]


def _dilate(mask, k: int, axis: int):
    """Морфологическое расширение булевой маски окном k вдоль оси (через кумулятивные суммы)."""
    import numpy as np
    if k <= 1:
        return mask
    r = k // 2
    pad = [(0, 0), (0, 0)]
    pad[axis] = (r + 1, r)
    cs = np.cumsum(np.pad(mask, pad).astype(np.int32), axis=axis)
    n = mask.shape[axis]
    hi = np.take(cs, range(k, k + n), axis=axis)
    lo = np.take(cs, range(0, n), axis=axis)
    return (hi - lo) > 0


def _erode(mask, k: int, axis: int):
    return ~_dilate(~mask, k, axis)


def _segments(mask, min_len: int, max_thick: int, horizontal: bool, slope: float = 0.0) -> list[Rect]:
    """Длинные тонкие отрезки (линии таблиц) в бинарной маске. slope — допустимый наклон (тангенс):
    наклонная линия занимает полосу толще самой линии на длину × наклон."""
    import numpy as np
    m = mask if horizontal else mask.T
    d = np.diff(np.pad(m, ((0, 0), (1, 1))).astype(np.int8), axis=1)
    rs, cs = np.nonzero(d == 1)
    _, ce = np.nonzero(d == -1)
    keep = (ce - cs) >= min_len
    rs, cs, ce = rs[keep], cs[keep], ce[keep]
    lines: list[list[int]] = []          # [row0, row1, c0, c1]
    active: list[list[int]] = []
    for r, a, b in zip(rs.tolist(), cs.tolist(), ce.tolist()):
        active = [ln for ln in active if ln[1] >= r - 2]
        for ln in active:
            ov = min(b, ln[3]) - max(a, ln[2])
            if ov > 0.5 * min(b - a, ln[3] - ln[2]):
                ln[1] = r
                ln[2], ln[3] = min(a, ln[2]), max(b, ln[3])
                break
        else:
            ln = [r, r, a, b]
            lines.append(ln)
            active.append(ln)
    out = []
    for r0, r1, c0, c1 in lines:
        thick = r1 - r0 + 1
        allowed = max_thick + slope * (c1 - c0)
        if thick <= allowed and (c1 - c0) >= 8 * min(thick, max_thick):
            out.append((c0, r0, c1, r1 + 1) if horizontal else (r0, c0, r1 + 1, c1))
    return out


def _touches(a: Rect, b: Rect, tol: float) -> bool:
    return not (a[2] + tol < b[0] or b[2] + tol < a[0] or a[3] + tol < b[1] or b[3] + tol < a[1])


def estimate_skew(gray: Image.Image, max_angle: float = 3.0) -> float:
    """Угол наклона скана (градусы) методом профиля проекции: при верном угле строки
    текста дают самые «резкие» горизонтальные полосы."""
    import numpy as np
    factor = max(1, round(min(gray.size) / 700))
    small = gray.reduce(factor) if factor > 1 else gray
    mask = Image.fromarray(((np.asarray(small) < 160) * 255).astype("uint8"))

    def score(angle: float) -> float:
        prof = np.asarray(mask.rotate(angle, resample=Image.NEAREST, fillcolor=0)).sum(axis=1, dtype=np.float64)
        return float(np.sum(np.diff(prof) ** 2))

    coarse = np.arange(-max_angle, max_angle + 1e-9, 0.25)
    best = max(coarse, key=score)
    fine = np.arange(best - 0.25, best + 0.25 + 1e-9, 0.05)
    best = max(fine, key=score)
    base = score(0.0)
    if base <= 0 or score(best) < base * 1.02:
        return 0.0
    return float(round(best, 2))


@dataclass
class Rules:
    """Линии скана (пиксели): сетка таблиц, одиночные горизонтали, клетки «номера в клетках»."""
    h: list[Rect] = field(default_factory=list)
    v: list[Rect] = field(default_factory=list)
    free: list[Rect] = field(default_factory=list)     # линия под полем формы, разделитель
    combs: list[Rect] = field(default_factory=list)    # клетки «РФ-[5][9]-[2]…» — стираются, не рисуются
    erase: object = None                               # маска пикселей линий (наклонных тоже) или None


FREE_RULE_MIN = 0.5      # дюйма: короче — не линия поля и не разделитель


def detect_table_rules(gray: Image.Image, dpi: float) -> tuple[list[Rect], list[Rect]]:
    """Горизонтальные и вертикальные линии, образующие сетку таблиц (в пикселях)."""
    r = detect_rules(gray, dpi)
    return r.h, r.v


PHOTO_DARK = 185            # порог «тёмного» на выровненном снимке: тонкие линии там серые
PHOTO_DRIFT = 0.02          # дюйма: линия на снимке гуляет (бумага не плоская, края листа выгнуты)


def detect_rules(gray: Image.Image, dpi: float, photo: bool = False, ignore=None) -> Rules:
    """ignore — маска пикселей, которые не бывают линиями (цветные чернила печати на снимке)."""
    import numpy as np
    arr = np.asarray(gray)
    dark = arr < (PHOTO_DARK if photo else 150)
    if ignore is not None:
        dark = dark & ~ignore
    tol = max(2, int(dpi / 75))
    max_thick = max(3, int(dpi * 0.03))
    slope = 0.0
    if not photo:
        # лист повело при протяжке или таблица вклеена с поворотом: линии наклонены до 1° по-разному
        # в разных местах листа — «лесенка» со ступенькой в пиксель, ступени сливаются поперёк
        drift = max(1, int(dpi / 150))
        h_mask = _erode(_dilate(_dilate(dark, 2 * drift + 1, 0), tol, 1), tol, 1)
        v_mask = _erode(_dilate(_dilate(dark, 2 * drift + 1, 1), tol, 0), tol, 0)
        max_thick += 2 * drift
        slope = SCAN_SLANT
    else:
        h_mask = _erode(_dilate(dark, tol, 1), tol, 1)       # закрыть разрывы в отсканированных линиях
        v_mask = _erode(_dilate(dark, tol, 0), tol, 0)
    if photo:
        # линия снимка — «лесенка» со сдвигом на пиксель: размываем поперёк, чтобы ступени слились
        drift = max(2, int(dpi * PHOTO_DRIFT))
        h_mask = _erode(_dilate(_dilate(dark, drift, 0), tol, 1), tol, 1)
        v_mask = _erode(_dilate(_dilate(dark, drift, 1), tol, 0), tol, 0)
        max_thick += 2 * drift           # размытие + изгиб линии к краям листа
    h = _segments(h_mask, int(dpi * 0.35), max_thick, True, slope)
    v = _segments(v_mask, int(dpi * 0.18), max_thick, False, slope)
    if not photo:
        h = [a for a in h if not _in_texture(dark, a, True, tol, dpi)]
        v = [b for b in v if not _in_texture(dark, b, False, tol, dpi)]
    combs = find_comb_boxes(dark, dpi, photo)
    if combs:
        h = [a for a in h if not _covered_by(a, combs, tol * 2)]
        v = [b for b in v if not _covered_by(b, combs, tol * 2)]
    # оставляем только линии, образующие сетку: каждая касается хотя бы двух перпендикулярных
    t = tol * 2
    h_keep = [a for a in h if sum(_touches(a, b, t) for b in v) >= 2]
    v_keep = [b for b in v if sum(_touches(a, b, t) for a in h_keep) >= 2]
    h_keep = [a for a in h_keep if sum(_touches(a, b, t) for b in v_keep) >= 2]
    grid = set(h_keep)
    tables = _grid_boxes(h_keep, v_keep, t)
    free = [a for a in h if a not in grid and a[2] - a[0] >= dpi * FREE_RULE_MIN
            and sum(_touches(a, b, t) for b in v_keep) < 2
            and not _covered_by(a, tables, 2 * t)]       # обрывки линий таблицы на скане
    if not slope:
        return Rules(h_keep, v_keep, merge_rules(free, tol), combs)
    # наклонная линия нашлась полосой: стирается по самим пикселям линии, а в таблицу идёт прямой
    # по середине полосы (текст ячеек остаётся на своих местах — сдвиг на концах до 3 pt)
    erase = _line_pixels(dark, h_keep + free, v_keep, dpi)
    hs = [_straight(a, dark, True) for a in h_keep]
    vs = [_straight(b, dark, False) for b in v_keep]
    _snap_grid(h_keep, v_keep, hs, vs, t)
    return Rules(hs, vs, merge_rules([_straight(a, dark, True) for a in free], tol), combs, erase)


TEXTURE_LINE_IN = 0.4     # дюйма: короче — проверяется, не точки ли это серой подложки
TEXTURE_DENSITY = 0.25    # тёмных пикселей по обе стороны «линии» больше — это подложка, не линия
TEXTURE_ROW_DENSITY = 0.15  # …и по всей ширине листа на её высоте — серая строка, а не штриховка


def _in_texture(dark, r, horizontal: bool, tol: int, dpi: float) -> bool:
    """Короткая «линия» внутри серой растровой подложки (строка паспорта материала на сером фоне):
    столбик точек растра проходит за линию, и ячейка делилась на части («Тео|2етический»). У
    настоящей линии по сторонам — белое (или текст на расстоянии), у «линии» растра — те же точки."""
    x0, y0, x1, y1 = (int(v) for v in r)
    length = (x1 - x0) if horizontal else (y1 - y0)
    if length >= TEXTURE_LINE_IN * dpi:
        return False
    H, W = dark.shape
    if horizontal:
        a = dark[max(0, y0 - 2 * tol):max(0, y0 - tol), x0:x1]
        b = dark[min(H, y1 + tol):min(H, y1 + 2 * tol), x0:x1]
    else:
        a = dark[y0:y1, max(0, x0 - 2 * tol):max(0, x0 - tol)]
        b = dark[y0:y1, min(W, x1 + tol):min(W, x1 + 2 * tol)]
    if not a.size or not b.size:
        return False
    if not (a.mean() > TEXTURE_DENSITY and b.mean() > TEXTURE_DENSITY):
        return False
    # подложка — серая строка таблицы во всю её ширину; штриховка стены на чертеже — пятно
    # поменьше: её короткие прямые остаются линиями рисунка
    band = dark[y0:max(y1, y0 + 1), :] if not horizontal else dark[max(0, y0 - tol):y1 + tol, :]
    return band.size > 0 and band.mean() > TEXTURE_ROW_DENSITY


def _snap_grid(h_bands, v_bands, hs: list, vs: list, tol: float) -> None:
    """Концы прямых линий сетки — на соседние линии: у наклонной линии середина полосы на концах
    отстоит от пересечения на несколько пикселей, и таблица в Word не собиралась (ячейки «не
    замкнуты»). Вертикаль, задевающая горизонталь у своего конца, кончается на ней; и наоборот."""
    for j, vb in enumerate(v_bands):
        x0, y0, x1, y1 = vs[j]
        cx = (x0 + x1) / 2
        near = [hs[i] for i, hb in enumerate(h_bands) if _touches(hb, vb, tol) and hs[i][0] - tol <= cx <= hs[i][2] + tol]
        ys = [(h[1] + h[3]) / 2 for h in near]
        top = [y for y in ys if abs(y - y0) <= 3 * tol]
        bot = [y for y in ys if abs(y - y1) <= 3 * tol]
        if top:
            y0 = min(top, key=lambda y: abs(y - y0))
        if bot:
            y1 = min(bot, key=lambda y: abs(y - y1))
        if y1 > y0:
            vs[j] = (x0, y0, x1, y1)
    for i, hb in enumerate(h_bands):
        x0, y0, x1, y1 = hs[i]
        cy = (y0 + y1) / 2
        near = [vs[j] for j, vb in enumerate(v_bands) if _touches(hb, vb, tol) and vs[j][1] - tol <= cy <= vs[j][3] + tol]
        xs = [(v[0] + v[2]) / 2 for v in near]
        left = [x for x in xs if abs(x - x0) <= 3 * tol]
        right = [x for x in xs if abs(x - x1) <= 3 * tol]
        if left:
            x0 = min(left, key=lambda x: abs(x - x0))
        if right:
            x1 = min(right, key=lambda x: abs(x - x1))
        if x1 > x0:
            hs[i] = (x0, y0, x1, y1)


SCAN_SLANT = 0.021            # тангенс 1,2°: наклон линий на скане, который ещё ищется


def _straight(r: Rect, dark, horizontal: bool) -> Rect:
    """Полоса наклонной линии → прямая той же длины по середине, толщиной с саму линию."""
    import numpy as np
    x0, y0, x1, y1 = (int(v) for v in r)
    band = dark[y0:y1, x0:x1]
    length = (x1 - x0) if horizontal else (y1 - y0)
    across = (y1 - y0) if horizontal else (x1 - x0)
    if band.size == 0 or length <= 0:
        return r
    thick = max(1.0, min(float(across), float(band.sum()) / length))
    if horizontal:
        rows = band.sum(axis=1)
        c = y0 + float((np.arange(len(rows)) * rows).sum() / max(rows.sum(), 1))
        return (float(x0), c - thick / 2, float(x1), c + thick / 2)
    cols = band.sum(axis=0)
    c = x0 + float((np.arange(len(cols)) * cols).sum() / max(cols.sum(), 1))
    return (c - thick / 2, float(y0), c + thick / 2, float(y1))


def _line_pixels(dark, h_bands: list[Rect], v_bands: list[Rect], dpi: float):
    """Пиксели линий (в том числе наклонных) внутри их полос: длинные серии тёмных точек."""
    import cv2
    import numpy as np
    d8 = dark.astype(np.uint8)
    k = max(10, int(dpi * 0.12))
    out = np.zeros_like(d8)
    for bands, kernel, cross in ((h_bands, (k, 1), (1, 3)), (v_bands, (1, k), (3, 1))):
        if not bands:
            continue
        stairs = cv2.dilate(d8, np.ones(cross, np.uint8))            # ступени «лесенки» — в одну линию
        runs = cv2.morphologyEx(stairs, cv2.MORPH_OPEN, cv2.getStructuringElement(cv2.MORPH_RECT, kernel))
        sel = np.zeros_like(d8)
        for x0, y0, x1, y1 in bands:
            sel[max(0, int(y0)):int(y1) + 1, max(0, int(x0)):int(x1) + 1] = 1
        out |= runs & sel
    # с ореолом: серые края линии Tesseract читал как «|» и «_»
    return cv2.dilate(out & d8, np.ones((5, 5), np.uint8)).astype(bool)


def merge_rules(rules: list[Rect], tol: float) -> list[Rect]:
    """Склеить куски одной горизонтали (скан рвёт линию, и она находится дважды внахлёст)."""
    out: list[list[float]] = []
    for r in sorted(rules, key=lambda r: (round((r[1] + r[3]) / 2 / max(tol, 1)), r[0])):
        cy = (r[1] + r[3]) / 2
        for o in out:
            if abs((o[1] + o[3]) / 2 - cy) <= tol and r[0] <= o[2] + tol and o[0] <= r[2] + tol:
                o[0], o[1], o[2], o[3] = min(o[0], r[0]), min(o[1], r[1]), max(o[2], r[2]), max(o[3], r[3])
                break
        else:
            out.append(list(r))
    return [tuple(o) for o in out]


def _grid_boxes(h: list[Rect], v: list[Rect], tol: float) -> list[Rect]:
    """Рамки таблиц: связные группы касающихся линий сетки."""
    items = list(h) + list(v)
    parent = list(range(len(items)))

    def find(i: int) -> int:
        while parent[i] != i:
            parent[i] = parent[parent[i]]
            i = parent[i]
        return i

    for i in range(len(h)):
        for j in range(len(h), len(items)):
            if _touches(items[i], items[j], tol):
                parent[find(i)] = find(j)
    groups: dict[int, list[Rect]] = {}
    for i, r in enumerate(items):
        groups.setdefault(find(i), []).append(r)
    return [(min(r[0] for r in g), min(r[1] for r in g), max(r[2] for r in g), max(r[3] for r in g))
            for g in groups.values() if len(g) >= 3]


def _covered_by(r: Rect, boxes: list[Rect], tol: float) -> bool:
    return any(b[0] - tol <= r[0] and r[2] <= b[2] + tol and b[1] - tol <= r[1] and r[3] <= b[3] + tol
               for b in boxes)


COMB_MIN, COMB_MAX = 0.10, 0.45      # дюйма: высота клетки «номера в клетках»


def find_comb_boxes(dark, dpi: float, photo: bool = False) -> list[Rect]:
    """Клетки для букв и цифр («РФ-[5][9]-[2]-[0][0]…» в номере ГПЗУ, ИНН, КПП).

    Это отдельные маленькие замкнутые рамки (несколько клеток подряд — одна рамка с перегородками)
    в строку, и почти в каждой есть знак. Tesseract читает их стенки как «[», «|», а сетка
    таблиц собирала из них крошечные таблицы. Возвращает рамки (пиксели)."""
    import cv2
    import numpy as np
    lo, hi = dpi * COMB_MIN, dpi * COMB_MAX
    mask = dark.astype(np.uint8)
    n, labels, stats, _ = cv2.connectedComponentsWithStats(mask, connectivity=8)
    cells: list[tuple[Rect, int, int]] = []          # рамка, число клеток, клеток со знаком
    for k in range(1, n):
        x, y, w, h, area = (int(v) for v in stats[k])
        if not (lo <= h <= hi) or w < 0.55 * h or w > 14 * h:
            continue
        ring = labels[y:y + h, x:x + w] == k
        band = max(2, int(dpi * 0.012))
        if photo:
            band += int(0.025 * w)       # на снимке рамка чуть наклонена: верх и низ гуляют на пиксели
        sides = (ring[:band].any(axis=0).mean(), ring[-band:].any(axis=0).mean(),
                 ring[:, :band].any(axis=1).mean(), ring[:, -band:].any(axis=1).mean())
        if min(sides[2:]) < 0.75 or min(sides[:2]) < (0.5 if photo else 0.75):
            continue                                  # стенки скана бывают с разрывами (на снимке — верх и низ)
        if area > 0.45 * w * h:                       # залитый прямоугольник, а не рамка
            continue
        # перегородки: столбцы, закрашенные почти на всю высоту
        cols = ring.mean(axis=0) >= 0.75
        edges = np.flatnonzero(np.diff(np.concatenate(([0], cols.astype(np.int8), [0]))) != 0)
        walls = [(int(a), int(b)) for a, b in zip(edges[::2], edges[1::2])]
        if len(walls) < 2:
            continue
        inner = dark[y:y + h, x:x + w] & ~ring
        filled = sum(1 for (a0, a1), (b0, _) in zip(walls, walls[1:])
                     if inner[band:-band, a1:b0].sum() > 0.02 * h * max(1, b0 - a1))
        if max(b0 - a1 for (_, a1), (b0, _) in zip(walls, walls[1:])) > 1.8 * h:
            continue                                  # широкая клетка — это таблица, а не клетки для букв
        cells.append(((x, y, x + w, y + h), len(walls) - 1, filled))
    # клетки идут строкой: у строки хотя бы три клетки, и в большинстве — знаки
    out: list[Rect] = []
    for r, n_cells, filled in cells:
        cy, hh = (r[1] + r[3]) / 2, r[3] - r[1]
        row = [c for c in cells if abs((c[0][1] + c[0][3]) / 2 - cy) < 0.3 * hh
               and abs((c[0][3] - c[0][1]) - hh) < 0.25 * hh]
        total = sum(c[1] for c in row)
        if total >= 3 and sum(c[2] for c in row) >= 0.5 * total:
            out.append(r)
    return out


INK_MAX_SHARE = 0.35     # цветных чернил больше — это цветной текст документа, а не печать
INK_MAX_AREA = 0.25      # цветная область больше четверти листа — карта, фото, а не печать
INK_MIN_HEIGHT = 0.3     # дюйма: ниже — строка цветного текста (до ~20 pt); печать 1–2", подпись 0,5–1"


def colored_ink(rgb: Image.Image):
    """Маска «цветных чернил» (синие печати и подписи, красные штампы): насыщенный, не светлый цвет."""
    import cv2
    import numpy as np
    arr = np.asarray(rgb.convert("RGB"))
    hsv = cv2.cvtColor(arr, cv2.COLOR_RGB2HSV)
    sat, val = hsv[..., 1], hsv[..., 2]
    return (sat > 70) & (val < 235) & (val > 30)


def find_ink_marks(rgb: Image.Image, dpi: float, mask=None) -> list[Rect]:
    """Печати, подписи, рукописные пометки цветными чернилами (пиксели).

    Tesseract читает текст печати по кругу как мусор («одия То р ектуры ,,9%»), а подпись
    теряется. Их место — картинка поверх текста; текст документа под печатью распознаётся
    отдельно (цветные чернила со скана для распознавания стираются)."""
    import cv2
    import numpy as np
    if rgb.mode not in ("RGB", "RGBA", "P", "CMYK"):
        return []
    col = colored_ink(rgb) if mask is None else mask
    n_col = int(col.sum())
    if n_col < (dpi * 0.1) ** 2:
        return []
    dark = np.asarray(rgb.convert("L")) < 150
    if n_col / max(1, n_col + int((dark & ~col).sum())) > INK_MAX_SHARE:
        return []
    m = cv2.morphologyEx(col.astype(np.uint8) * 255, cv2.MORPH_OPEN, np.ones((2, 2), np.uint8))
    # по горизонтали склеиваем сильнее: цветная строка печатного текста становится одной полосой
    kx, ky = max(3, int(dpi * 0.2)), max(3, int(dpi * 0.06))
    merged = cv2.dilate(m, np.ones((ky, kx), np.uint8))
    n, _, stats, _ = cv2.connectedComponentsWithStats(merged, connectivity=8)
    page = col.shape[0] * col.shape[1]
    out: list[Rect] = []
    for i in range(1, n):
        x, y, w, h, _ = (int(v) for v in stats[i])
        x0, y0, x1, y1 = x + kx // 2, y + ky // 2, x + w - kx // 2, y + h - ky // 2
        bw, bh = x1 - x0, y1 - y0
        if bw * bh > INK_MAX_AREA * page:
            continue
        if bh < dpi * INK_MIN_HEIGHT or (bh < dpi * 0.45 and bw > 6 * bh):
            continue                                  # цветной печатный текст (заголовок, слово) — распознаём
        if m[y0:y1, x0:x1].sum() / 255 < (dpi * 0.1) ** 2 * 0.5:
            continue                                  # редкие цветные точки
        out.append((x0, y0, x1, y1))
    return out


RULE_MAX_PT = 1.5


def erase_line_crumbs(gray: Image.Image, rules: list[Rect], dpi: float, level: int) -> Image.Image:
    """Обрывки изогнутых линий снимка, не попавшие в полосу линии: тонкие горизонтальные штрихи
    рядом с линией таблицы. Tesseract читал их как «- - - - -» в ячейках."""
    import cv2
    import numpy as np
    if not rules:
        return gray
    arr = np.asarray(gray).copy()
    n, labels, stats, _ = cv2.connectedComponentsWithStats((arr < level).astype(np.uint8), connectivity=8)
    thin = max(3, int(dpi * 0.02))
    near = max(4, int(dpi * 0.05))
    for k in range(1, n):
        x, y, w, h, _ = (int(v) for v in stats[k])
        if h > thin or w < 3 * h:
            continue
        cy = y + h / 2
        if any(r[0] - near <= x and x + w <= r[2] + near and r[1] - near <= cy <= r[3] + near for r in rules):
            arr[labels == k] = 255
    return Image.fromarray(arr)


def erase_rules(gray: Image.Image, rules: list[Rect], pad: int = 2) -> Image.Image:
    """Стирает линии таблиц со скана — Tesseract не путает их с буквами «|», «_»."""
    if not rules:
        return gray
    from PIL import ImageDraw
    out = gray.copy()
    dr = ImageDraw.Draw(out)
    for x0, y0, x1, y1 in rules:
        dr.rectangle((x0 - pad, y0 - pad, x1 + pad, y1 + pad), fill=255)
    return out


# --------------------------------------------------------------------------- hOCR

@dataclass
class Word:
    text: str
    x0: float
    y0: float
    x1: float
    y1: float
    conf: float


@dataclass
class Line:
    bbox: tuple[float, float, float, float]
    baseline: float          # y базовой линии (px)
    x_size: float            # оценка кегля (px)
    words: list[Word]


@dataclass
class Paragraph:
    lines: list[Line] = field(default_factory=list)


@dataclass
class OcrResult:
    paragraphs: list[Paragraph]
    photos: list[tuple[float, float, float, float]]
    vertical: list["VText"] = field(default_factory=list)   # повёрнутые надписи (read_vertical)


@dataclass
class VText:
    """Надпись, идущая по вертикали (боковой штамп, шапка узкой графы)."""
    text: str
    x0: float
    y0: float
    x1: float
    y1: float
    conf: float
    up: bool            # снизу вверх (повёрнута против часовой) — как в боковом штампе ГОСТ
    size_px: float      # высота букв поперёк строки, px


_XHTML = "{http://www.w3.org/1999/xhtml}"
_LINE_CLASSES = {"ocr_line", "ocr_header", "ocr_textfloat", "ocr_caption"}


def _title(el: ET.Element) -> dict[str, list[str]]:
    res = {}
    for part in (el.get("title") or "").split(";"):
        bits = part.strip().split()
        if bits:
            res[bits[0]] = bits[1:]
    return res


def _bbox(t: dict) -> tuple[float, float, float, float]:
    b = [float(v) for v in t.get("bbox", ["0", "0", "0", "0"])]
    return b[0], b[1], b[2], b[3]


def parse_hocr(data: bytes | str) -> OcrResult:
    if isinstance(data, str):
        data = data.encode("utf-8")
    try:
        root = ET.fromstring(data)
    except ET.ParseError:
        # Tesseract.js отдаёт фрагмент (один или несколько <div class='ocr_page'>) без XHTML-обёртки
        root = ET.fromstring(b"<root>" + re.sub(rb"<\?xml[^>]*>|<!DOCTYPE[^>]*>", b"", data) + b"</root>")
    paragraphs: list[Paragraph] = []
    photos = []
    for el in root.iter():
        cls = el.get("class")
        if cls == "ocr_photo":
            photos.append(_bbox(_title(el)))
        elif cls == "ocr_par":
            par = Paragraph()
            for ln in el.iter():
                if ln.get("class") not in _LINE_CLASSES:
                    continue
                t = _title(ln)
                bb = _bbox(t)
                slope, offset = (float(v) for v in (t.get("baseline") or ["0", "0"])[:2])
                mid = (bb[2] - bb[0]) / 2
                baseline = bb[3] + offset + slope * mid
                x_size = float((t.get("x_size") or [bb[3] - bb[1]])[0])
                words = []
                for w in ln.iter():
                    if w.get("class") != "ocrx_word":
                        continue
                    text = "".join(w.itertext()).strip()
                    if not text:
                        continue
                    wt = _title(w)
                    conf = float((wt.get("x_wconf") or ["0"])[0])
                    words.append(Word(text, *_bbox(wt), conf))
                if words:
                    par.lines.append(Line(bb, baseline, x_size, words))
            if par.lines:
                paragraphs.append(par)
    return OcrResult(paragraphs, photos)


# --------------------------------------------------------------------------- кегль по буквам

CAP_EM = 0.67        # высота прописных и цифр в долях кегля (Times/Arial на скане — 0,66…0,72)
FLAT_EM = 0.475      # высота строчных без выносных элементов вверх (0,45…0,52)
SIZE_TRUST = 0.12    # оценка Tesseract расходится с оценкой по буквам больше — берём по буквам
_CAP_CHARS = set("АБВГДЕЖЗИКЛМНОПРСТУФХЦЧШЩЭЮЯABCDEFGHIJKLMNOPQRSTUVWXYZ0123456789бфbdfhkl")
_FLAT_CHARS = set("авгдежзиклмнопрстухцчшщъыьэюяacemnorsuvwxzgpqy")
_TALL_CHARS = set("()[]{}|/\\\"«»'`!?йёЙЁ№%°^*")


def word_em(w: Word, baseline: float) -> float | None:
    """Кегль слова (px) по высоте букв над базовой линией: прописные и цифры — 0,67 кегля,
    строчные без выносных — 0,475. Слова со скобками, кавычками, «й», «№» не годятся: эти знаки
    выше букв."""
    t = w.text
    if any(c in _TALL_CHARS for c in t) or not any(c.isalnum() for c in t):
        return None
    h = baseline - w.y0
    if h <= 1:
        return None
    if any(c in _CAP_CHARS for c in t):
        return h / CAP_EM
    letters = [c for c in t if c.isalpha()]
    if len(letters) >= 2 and all(c in _FLAT_CHARS for c in letters):
        return h / FLAT_EM
    return None


def refine_sizes(res: OcrResult) -> int:
    """Поправляет x_size строк, где Tesseract ошибся с кеглем.

    На жирных строках скана Tesseract даёт x_size ~7 pt при настоящих 10 pt (заголовки разделов
    ГПЗУ выходили мелким шрифтом), на коротких строках со скобками — наоборот, завышает. Кегль по
    высоте самих букв (медиана по словам строки) устойчив к обоим случаям."""
    fixed = 0
    for par in res.paragraphs:
        for ln in par.lines:
            est = [e for w in ln.words if (e := word_em(w, ln.baseline)) is not None]
            if not est:
                continue
            em = statistics.median(est)
            xs_em = ln.x_size / X_SIZE_TO_PT
            if xs_em <= 0 or abs(em / xs_em - 1) > SIZE_TRUST:
                ln.x_size = em * X_SIZE_TO_PT
                fixed += 1
    return fixed


# --------------------------------------------------------------------------- сборка страницы

_STD_SIZES = [6, 7, 8, 9, 10, 11, 12, 13, 14, 16, 18, 20, 22, 24, 26, 28, 32, 36, 40, 44, 48, 54, 60, 66, 72]


def snap_size(pt: float) -> float:
    best = min(_STD_SIZES, key=lambda s: abs(s - pt))
    if abs(best - pt) / max(pt, 1) <= 0.07:
        return float(best)
    return max(4.0, round(pt * 2) / 2)


_JUNK_EDGE = "|_‘`'¦"


_LONE_MARKS = set(".,‚„'\"`:;=<>")
LOW_CONF_SHORT = 40       # слово из 1–2 букв с такой уверенностью и ниже — пятно, а не «и»/«в»


FLAT_JUNK_PX = 4          # «слово» с буквами ниже стольких пикселей — штрих, а не текст


def _clean_word(w: Word) -> Word | None:
    """Убирает артефакты сканирования: «|», «_», одиночные штрихи, мусор по краям слова."""
    text = w.text.strip(_JUNK_EDGE) if len(w.text) > 1 else w.text
    if not text:
        return None
    if text in ("—", "–", "‒", "-") and w.conf < 80:
        return None  # «тире» в широком пробеле выравнивания по ширине — артефакт распознавания
    core = re.sub(r"[\W_]+", "", text)
    if not core:
        if text in ("|", "_", "‘", "`", "'", "¦", "~", "^", "°") or w.conf < 60 or len(text) > 3:
            return None
        # отдельно стоящие точка, запятая, кавычка, «>»: в тексте знаки пристают к словам —
        # отдельно их «читает» Tesseract из точек растровой подложки и пыли
        if all(c in _LONE_MARKS for c in text) and w.conf < 90:
            return None
    elif len(core) <= 2 and not core.isdigit() and w.conf < LOW_CONF_SHORT:
        return None
    elif w.y1 - w.y0 < FLAT_JUNK_PX:
        return None     # «7», «oe» высотой в 1 px — штрих линии или пыль, а не буквы
    if text != w.text:
        w = Word(text, w.x0, w.y0, w.x1, w.y1, w.conf)
    return w


def _phrases(words: list[Word], fs_px: float, v_rules: list[Rect] = ()) -> list[list[Word]]:
    """Разбивает строку на фрагменты: по вертикальным линиям таблицы и по «столбцовым» промежуткам."""
    if len(words) < 2:
        return [words]
    cy = (min(w.y0 for w in words) + max(w.y1 for w in words)) / 2

    def ruled(a: Word, b: Word) -> bool:
        return any(a.x1 - 2 <= (r[0] + r[2]) / 2 <= b.x0 + 2 and r[1] <= cy <= r[3] for r in v_rules)

    gaps = [b.x0 - a.x1 for a, b in zip(words, words[1:])]
    med = statistics.median(gaps)
    # обычный пробел — по малым промежуткам: в строке «М.П. ……… /Т.Я.Сухарева/» из двух слов
    # медиана — это и есть разрыв между колонками
    space = sorted(gaps)[len(gaps) // 4] if len(gaps) >= 3 else min(gaps[0], fs_px * 0.5)
    limit = max(2.5 * max(space, 1.0), 1.6 * fs_px)
    # строка по ширине: все промежутки растянуты одинаково — не делим. Сравниваем с малым
    # промежутком, не с медианой: в «М.П. (подпись) (расшифровка подписи)» половина промежутков —
    # разрывы между колонками, медиана с ними сама большая, и строка сходила за «по ширине»
    uniform = len(gaps) >= 2 and max(gaps) < 2.5 * max(min(med, space), 1.0)
    out, cur = [], [words[0]]
    for g, a, b in zip(gaps, words, words[1:]):
        if ruled(a, b) or (not uniform and g > limit):
            out.append(cur)
            cur = [b]
        else:
            cur.append(b)
    out.append(cur)
    return out


def _inside(cx: float, cy: float, rects) -> bool:
    return any(r[0] <= cx <= r[2] and r[1] <= cy <= r[3] for r in rects)


_BULLET_LOOKALIKES = {"®", "©", "¢", "*", "°", "e", "o", "«", "»", "+", "•", "·", "●", "@", "€", "е", "о"}


BULLET_SMALL = 0.45       # маркер ниже стольких кеглей — «•», даже если пункт со строчной


def _fix_bullet(words: list[Word], fs_px: float) -> list[Word]:
    """Tesseract часто читает маркер списка «•» как «®», «©», «e» — исправляем по форме строки."""
    if len(words) >= 2 and words[0].text in _BULLET_LOOKALIKES:
        a, b = words[0], words[1]
        # пункт со строчной буквы («• огне-, дымо-…») — если знак маленький (ниже строчных),
        # «©» в тексте — ростом с прописную
        small = (a.y1 - a.y0) <= BULLET_SMALL * fs_px and b.text[:1].isalpha()
        if b.x0 - a.x1 > 0.3 * fs_px and (b.text[:1].isupper() or small) and (a.x1 - a.x0) < 0.8 * fs_px:
            words = [Word("•", a.x0, a.y0, a.x1, a.y1, a.conf), *words[1:]]
    return words


BOLD_RATIO = 1.25        # штрих толще обычного на четверть — жирный
BOLD_WORD_RATIO = 1.28   # отдельное слово в обычной строке — с запасом: пикселей меньше


INK_STRONG_LINES = 8      # строк основного кегля — толщина обычного текста листа надёжна
INK_FALLBACK_OVER = 1.15  # «обычный» текст листа толще обычного по документу — на листе одни заголовки


class InkAnalyzer:
    """Оценивает по пикселям скана жирность и цвет слов.

    Толщина штриха — по скелету букв: удвоенное расстояние до края штриха в точках средней линии
    (среднее по слову). На скане 200–300 dpi она почти не зависит от кегля (её задаёт
    разрешение), поэтому сравнивается в пикселях с обычным текстом страницы; только для текста
    крупнее основного «обычная» толщина растёт пропорционально кеглю."""

    SKELETON_STEPS = 12      # штрих толще 24 px — уже не буква, дальше не утоняем

    def __init__(self, gray: Image.Image, rgb: Image.Image):
        import cv2
        import numpy as np
        self.np = np
        self.dark = np.asarray(gray) < 140
        self.rgb = np.asarray(rgb)
        self.h, self.w = self.dark.shape
        m = self.dark.astype(np.uint8)
        self.dist = cv2.distanceTransform(m, cv2.DIST_L2, 5)
        self.skel = self._skeleton(m)
        self.ref: float | None = None
        self.body: float | None = None
        self.ref_r: float | None = None      # обычная толщина штриха в долях кегля (px / px кегля)
        self.weak = True                     # мало строк основного кегля — оценка ненадёжна
        self.fallback_r: float | None = None  # толщина обычного текста по всему документу

    def _skeleton(self, m):
        import cv2
        np = self.np
        k = cv2.getStructuringElement(cv2.MORPH_CROSS, (3, 3))
        skel = np.zeros_like(m)
        cur = m
        for _ in range(self.SKELETON_STEPS):
            if not cur.any():
                break
            er = cv2.erode(cur, k)
            skel |= cur & ~cv2.dilate(er, k)
            cur = er
        return skel.astype(bool)

    def _box(self, w: Word):
        x0, y0 = max(0, int(w.x0)), max(0, int(w.y0))
        x1, y1 = min(self.w, int(math.ceil(w.x1))), min(self.h, int(math.ceil(w.y1)))
        return x0, y0, x1, y1

    def _samples(self, words: list[Word]):
        vals = []
        for w in words:
            if sum(c.isalpha() for c in w.text) < 2:
                continue
            x0, y0, x1, y1 = self._box(w)
            vals.append(self.dist[y0:y1, x0:x1][self.skel[y0:y1, x0:x1]])
        return self.np.concatenate(vals) if vals else self.np.zeros(0)

    def stroke_px(self, words: list[Word]) -> float | None:
        """Толщина штриха группы слов (px) или None, если букв слишком мало. Среднее по скелету:
        расстояния до края штриха дискретны (2,2 / 2,8 / 3,6 px), процентиль прыгал со ступеньки
        на ступеньку — строка обычного текста на тёмном месте скана выходила «жирной» (СТМ 14-29)."""
        v = self._samples(words)
        if v.size < 25:
            return None
        return 2.0 * float(v.mean())

    def stroke(self, w: Word, x_size: float) -> float | None:
        return self.stroke_px([w])

    def calibrate(self, lines: list[tuple[list[Word], float]]) -> None:
        """lines: (слова строки, кегль строки). Обычная толщина — нижняя четверть по строкам
        основного кегля (на листе может быть больше половины жирных заголовков)."""
        sized = [(px, size, sum(len(w.text) for w in ws)) for ws, size in lines
                 if size > 0 and (px := self.stroke_px(ws)) is not None]
        self.ref, self.ref_r, self.weak = None, None, True
        if not sized:
            return
        buckets: dict[float, int] = {}
        for _, size, n in sized:
            buckets[round(size)] = buckets.get(round(size), 0) + n
        body = max(buckets.items(), key=lambda kv: kv[1])[0]
        self.body = float(body)
        near = sorted(px for px, size, _ in sized if abs(size - body) <= 0.2 * body)
        if len(sized) >= 3 and len(near) >= 3:
            self.ref = near[len(near) // 4]
            self.ref_r = self.ref * X_SIZE_TO_PT / body
            self.weak = len(near) < INK_STRONG_LINES
        # титульный лист: строк мало, и почти все — жирные заголовки; «обычная» толщина по ним
        # жирная, и жирным не выходило ничего. Тогда — обычная толщина по остальным листам
        if self.fallback_r and self.weak and (self.ref_r is None or self.ref_r > INK_FALLBACK_OVER * self.fallback_r):
            self.ref = self.fallback_r * body / X_SIZE_TO_PT

    def expected(self, size: float) -> float:
        return self.ref * max(1.0, size / self.body) if (self.ref and self.body) else 0.0

    def ratio(self, w: Word, x_size: float) -> float:
        return self.ratio_words([w], x_size)

    def ratio_words(self, words: list[Word], x_size: float) -> float:
        v = self.stroke_px(words)
        exp = self.expected(x_size)
        return v / exp if (v and exp) else 1.0

    def color(self, w: Word) -> tuple[float, float, float] | None:
        x0, y0, x1, y1 = self._box(w)
        mask = self.dark[y0:y1, x0:x1]
        if mask.sum() < 12:
            return None
        px = self.rgb[y0:y1, x0:x1][mask].astype(self.np.float32)
        lum = px.mean(axis=1)
        px = px[lum <= self.np.percentile(lum, 50)]          # самые «насыщенные» пиксели штрихов
        mean = px.mean(axis=0)
        if mean.max() - mean.min() < 45:
            return None                                       # серый/чёрный текст
        return tuple(round(float(c) / 255 / 0.1) * 0.1 for c in mean)


def build_text_page(out_doc: pymupdf.Document, res: OcrResult, img: Image.Image, dpi: float,
                    h_rules: list[Rect] = (), v_rules: list[Rect] = (),
                    ink: InkAnalyzer | None = None, free_rules: list[Rect] = (),
                    marks: list[Rect] = (), shapes: bool = True, graphics: list[Rect] = (),
                    floats: list[Rect] = (), stamp_zone: Rect | None = None) -> int:
    """Добавляет в out_doc страницу с распознанным текстом, иллюстрациями и линиями таблиц.
    shapes — гарнитура листа и курсив по форме букв (ocrstyle). Возвращает число слов."""
    s = 72.0 / dpi
    w_pt, h_pt = img.width * s, img.height * s
    page = out_doc.new_page(width=w_pt, height=h_pt)
    page_area = img.width * img.height
    refine_sizes(res)

    # иллюстрации (графики, фото) — вырезаем из скана как есть; печать и подпись — отдельно, ниже
    photos = []
    for x0, y0, x1, y1 in res.photos:
        area = (x1 - x0) * (y1 - y0)
        if area < page_area * 0.004 or area > page_area * 0.6:
            continue
        if any(_overlap((x0, y0, x1, y1), m) > 0.3 * area for m in marks):
            continue
        crop = img.crop((int(x0), int(y0), int(math.ceil(x1)), int(math.ceil(y1))))
        buf = io.BytesIO()
        crop.convert("RGB").save(buf, format="JPEG", quality=88)
        page.insert_image(pymupdf.Rect(x0 * s, y0 * s, x1 * s, y1 * s), stream=buf.getvalue())
        photos.append((x0, y0, x1, y1))
    # рисунки (эскизы, чертежи, подписи от руки — graphic_regions): картинкой, их «слова» — мусор
    for rect in graphics:
        # уже вставлен «фото» Tesseract — если оно покрывает рисунок почти целиком (чертёж над
        # примечаниями больше «фото» на нём: по одному центру он пропускался, и подписи чертежа
        # оставались текстом-мусором)
        if any(_overlap(rect, p) >= 0.8 * max((rect[2] - rect[0]) * (rect[3] - rect[1]), 1.0) for p in photos):
            continue
        png = _scan_crop_png(img, rect)
        if png:
            x0, y0, x1, y1 = rect
            page.insert_image(pymupdf.Rect(x0 * s, y0 * s, x1 * s, y1 * s), stream=png)
            photos.append(rect)

    # подписи поверх строк текста — в Word «за текстом» (converter): на странице их нет, но слова
    # «внутри» подписи — её штрихи — так же отбрасываются
    photos += list(floats)

    # линии таблиц — векторными отрезками: по ним pdf2docx строит настоящую таблицу Word
    def _in_photo(r: Rect) -> bool:
        return _inside((r[0] + r[2]) / 2, (r[1] + r[3]) / 2, photos)

    h_rules = [r for r in h_rules if not _in_photo(r)]
    v_rules = [r for r in v_rules if not _in_photo(r)]
    # толщина линии — не толще RULE_MAX_PT: на снимке полоса линии шире самой линии (изгиб листа),
    # и толстая линия задевала первую строку ячейки — pdf2docx выносил её из таблицы
    for x0, y0, x1, y1 in h_rules:
        y = (y0 + y1) / 2 * s
        page.draw_line((x0 * s, y), (x1 * s, y), color=(0, 0, 0), width=min(RULE_MAX_PT, max(0.5, (y1 - y0) * s)))
    for x0, y0, x1, y1 in v_rules:
        x = (x0 + x1) / 2 * s
        page.draw_line((x, y0 * s), (x, y1 * s), color=(0, 0, 0), width=min(RULE_MAX_PT, max(0.5, (x1 - x0) * s)))
    # линии полей формы («Российская Федерация, Пермский край» над «(субъект РФ)») и разделители:
    # дальше они становятся границей абзаца (vectorfix)
    for x0, y0, x1, y1 in free_rules:
        if _in_photo((x0, y0, x1, y1)):
            continue
        y = (y0 + y1) / 2 * s
        page.draw_line((x0 * s, y), (x1 * s, y), color=(0, 0, 0), width=min(RULE_MAX_PT, max(0.5, (y1 - y0) * s)))

    # гарнитура листа (Arial или Times на скане) и курсив — по форме букв
    styler = family = None
    if shapes and ink is not None:
        try:
            from .ocrstyle import ShapeStyler, faces
            styler = ShapeStyler(ink.dark)
            family = styler.family([w for p in res.paragraphs for ln in p.lines for w in ln.words])
        except Exception:
            log.debug("font shapes not analysed", exc_info=True)
            styler = None
    if family:
        files = faces(family)
        regular = pymupdf.Font(fontfile=files["regular"])
        face_fonts = {(False, False): regular, (True, False): pymupdf.Font(fontfile=files["bold"]),
                      (False, True): pymupdf.Font(fontfile=files["italic"]),
                      (True, True): pymupdf.Font(fontfile=files["bolditalic"])}
    else:
        regular = pymupdf.Font(fontfile=ocr_font_file())
        bold_file = ocr_bold_font_file()
        bold = pymupdf.Font(fontfile=bold_file) if bold_file else regular
        face_fonts = {(False, False): regular, (True, False): bold, (False, True): regular, (True, True): bold}
    # кегль по ширине слов: высота букв на копии скана «расплывается» (кегль 11 читался как 12 —
    # строки в Word длиннее, абзацы на строку больше), а ширина слова — нет; поправка общая для листа
    width_k = _width_factor(res, regular, s)
    # кегль: медиана по абзацу, затем выравнивание к основному кеглю страницы
    raw_sizes = []
    for par in res.paragraphs:
        xs = [ln.x_size for ln in par.lines if ln.x_size > 0]
        raw = (statistics.median(xs) if xs else 12 / s) * s / X_SIZE_TO_PT * width_k
        weight = sum(len(w.text) for ln in par.lines for w in ln.words)
        # высота букв у Tesseract местами завышена (12,4 вместо 11): если ширина слов абзаца
        # говорит другое — верим ширине. Вниз — по ширине всегда (по многим словам — уже при
        # расхождении в 5 %); вверх — только если с ней согласны несколько слов (обозначение
        # «СТМ(ТК, ЗК) 14-29-2009» в штампе): в узкой ячейке с выключкой одно слово растянуто
        par_words = [w for ln in par.lines for w in ln.words]
        par_bw = _size_by_width(par_words, regular, s)
        many = sum(1 for w in par_words if w.conf >= 60 and sum(c.isalnum() for c in w.text) >= 2) >= PAR_WIDTH_MANY
        cand = raw
        if par_bw and (raw - par_bw) / par_bw > (PAR_WIDTH_TRUST_MANY if many else PAR_WIDTH_TRUST):
            cand = par_bw
        elif par_bw and (par_bw - raw) / par_bw > PAR_WIDTH_TRUST and _width_agrees(par_words, regular, s):
            cand = par_bw
        raw_sizes.append((raw, weight, cand))
    # основной кегль листа — по уточнённым (с шириной слов) кеглям абзацев: по одной высоте букв
    # он выходил 12 при тексте 11, и все абзацы в пределах 10 % тянулись к 12 — лист не помещался
    body = None
    if raw_sizes:
        buckets: dict[float, int] = {}
        for _raw, wgt, cand in raw_sizes:
            buckets[snap_size(cand)] = buckets.get(snap_size(cand), 0) + wgt
        body = max(buckets.items(), key=lambda kv: kv[1])[0]

    if ink is not None:
        ink.calibrate([(ln.words, ln.x_size) for p in res.paragraphs for ln in p.lines])

    # Текст пишется в порядке чтения; при смене цвета начинается новый TextWriter —
    # так порядок в PDF совпадает с порядком строк, и pdf2docx не переставляет фрагменты.
    state = {"tw": None, "color": None}

    def writer(color) -> pymupdf.TextWriter:
        key = color or (0, 0, 0)
        if state["tw"] is None or state["color"] != key:
            if state["tw"] is not None:
                state["tw"].write_text(page)
            state["tw"], state["color"] = pymupdf.TextWriter(page.rect, color=key), key
        return state["tw"]

    # основная надпись (штамп) — нижняя сетка у края листа: в ней известные графы
    stamp_box = None
    try:
        grids = _grid_boxes(list(h_rules), list(v_rules), max(2.0, dpi / 75) * 2)
        low = [b for b in grids if b[3] >= 0.85 * img.height and b[1] >= 0.55 * img.height]
        if low:
            stamp_box = max(low, key=lambda b: (b[2] - b[0]) * (b[3] - b[1]))
    except Exception:
        stamp_box = None
    if stamp_zone is not None:
        stamp_box = stamp_zone      # основная надпись по разметке листа (ocr.sheet_layout) надёжнее сетки
    # строки абзаца разного кегля (значение поля 10 pt и подпись под ним 8 pt) — кегль у каждой свой
    spread = {}
    for par in res.paragraphs:
        xs = [ln.x_size for ln in par.lines if ln.x_size > 0]
        spread[id(par)] = bool(xs) and max(xs) > 1.12 * min(xs)
    n_words = 0
    justify = {id(par): e for par in res.paragraphs if (e := _justified_edge(par)) is not None}
    for par, (raw, _, cand) in zip(res.paragraphs, raw_sizes):
        par_fs = body if body and abs(cand - body) / body <= 0.1 else snap_size(cand)
        for ln in par.lines:
            # значение поля и подпись под ним Tesseract относит к одному абзацу: кегль строки свой,
            # если он заметно отличается от кегля абзаца — и ширина слов строки это подтверждает
            line_raw = ln.x_size * s / X_SIZE_TO_PT * width_k
            line_bw = _size_by_width(ln.words, regular, s)
            # крупнее абзаца — только если это подтверждают несколько слов строки (обозначение
            # в штампе), а не одно растянутое слово узкой ячейки с куском эскиза рядом
            own = (line_raw > 0 and spread[id(par)] and abs(line_raw - raw) / raw > 0.05
                   and (line_bw is None or abs(line_bw - line_raw) < abs(line_bw - raw))
                   and (line_raw < raw or _width_agrees(ln.words, regular, s)))
            if own:
                # вверх по ширине — только по нескольким согласным словам (обозначение в штампе),
                # не по одному растянутому слову узкой ячейки («газорегулятор-»)
                lc = line_raw
                if line_bw and abs(line_bw - line_raw) / line_bw > PAR_WIDTH_TRUST:
                    if line_bw < line_raw or _width_agrees(ln.words, regular, s):
                        lc = line_bw
                fs = body if body and abs(lc - body) / body <= 0.1 else snap_size(lc)
            else:
                fs = par_fs
            # строка из кусков соседних ячеек («ления креплением бах коробах») — высота у Tesseract
            # завышена; ширина самих слов надёжнее: кегль, при котором слова той же ширины
            # только вниз: в строке, растянутой по ширине (выключка с разрядкой), слова шире, и
            # «кегль по ширине» раздувал её — абзац разъезжался на лишние строки
            by_width = line_bw
            if by_width and (fs - by_width) / by_width > WIDTH_SIZE_TRUST:
                fs = body if body and abs(by_width - body) / body <= 0.1 else snap_size(by_width)
            # ширина слов строки — как у основного текста: и кегль основной (в ячейках таблиц
            # высота букв у Tesseract скачет от строки к строке — 8, 9, 11 pt в одной графе)
            if body and by_width and abs(by_width - body) / body <= BODY_WIDTH_SNAP and fs != body \
                    and abs(fs - body) / body <= 0.25:
                fs = body

            # маркер списка в начале строки Tesseract читает «©» с уверенностью 55 — _clean_word
            # его бы выбросил; решает _fix_bullet (не маркер — выбрасывается ниже)
            lead = ln.words[0] if ln.words and ln.words[0].text in _BULLET_LOOKALIKES \
                and not ln.words[0].text.isalnum() else None
            words = [cw for k, w in enumerate(ln.words)
                     if (cw := _clean_word(w) or _lone_dash(ln.words, k, fs / s, v_rules)
                         or (w if w is lead else None)) is not None]
            if not words:
                continue
            cx, cy = (ln.bbox[0] + ln.bbox[2]) / 2, (ln.bbox[1] + ln.bbox[3]) / 2
            # подписи внутри графика или рисунка остаются частью картинки — по словам: строка
            # «Директор … [подпись] … Клечкин» проходит через подпись, но сама не на картинке
            words = [w for w in words if not _inside((w.x0 + w.x1) / 2, (w.y0 + w.y1) / 2, photos)]
            if not words:
                continue
            words = fix_homoglyphs(_fix_bullet(words, fs / s))
            if lead is not None and words and words[0] is lead and _clean_word(lead) is None:
                words = words[1:]
                if not words:
                    continue
            if stamp_box is not None and _inside(cx, cy, [stamp_box]):
                words = snap_stamp_words(words)

            # стиль слов: жирность по плотности «чернил», цвет по пикселям штрихов
            styles = [(False, None)] * len(words)
            italic = [False] * len(words)
            if styler is not None and family:
                try:
                    italic = styler.italic_flags(words, family)
                except Exception:
                    italic = [False] * len(words)
            if ink is not None and ink.ref:
                alnum = [any(c.isalnum() for c in w.text) for w in words]
                line_bold = ink.ratio_words(words, ln.x_size) >= BOLD_RATIO
                if line_bold:
                    # «Кадастровый номер земельного участка (при наличии) или…» — жирное начало
                    ratios = [ink.ratio(w, ln.x_size) for w in words]
                    plain = sum(1 for r, w in zip(ratios, words) if r < 1.08 and len(w.text) >= 4)
                    if plain >= 3 and plain >= 0.3 * len(words):
                        line_bold = False
                ratios = [ink.ratio(w, ln.x_size) for w in words] if not line_bold else [1.0] * len(words)
                styles = [((line_bold or (r >= BOLD_WORD_RATIO and len(w.text) >= 4)) and a, ink.color(w))
                          for w, r, a in zip(words, ratios, alnum)]

            styles = [(b, it, c) for (b, c), it in zip(styles, italic)]
            # перенос слова в конце строки абзаца («монтаж-» / «ные»): мягкий перенос — в Word
            # слово целое и переносится там, где нужно ему
            last_line = ln is par.lines[-1]
            hyphen = not last_line and _line_end_hyphen(words[-1].text, par.lines[par.lines.index(ln) + 1])
            if hyphen == "soft":
                last = words[-1]
                words[-1] = Word(last.text[:-1] + "\u00ad", last.x0, last.y0, last.x1, last.y1, last.conf)

            y = ln.baseline * s
            prev_end = -1e9
            phrases = _phrases(words, fs / s, v_rules)
            just = justify.get(id(par))
            if just is not None and not last_line and len(_phrases(words, 1e9, v_rules)) == 1:
                # строка абзаца «по ширине»: слова на своих местах, последнее — к общему правому
                # краю (иначе в PDF строки разной длины и pdf2docx ставит выравнивание влево)
                placed = _justify_line(words, styles, face_fonts, fs, s, just, bool(hyphen))
                if placed is not None:
                    for (x, text, (is_bold, is_italic, color)) in placed:
                        writer(color).append((x, y), text, font=face_fonts[(bool(is_bold), bool(is_italic))],
                                             fontsize=fs)
                    n_words += len(words)
                    continue
            idx = 0
            in_stamp = stamp_box is not None and _inside(cx, cy, [stamp_box])
            line_fs = fs
            # строка Tesseract через графы таблицы («осадочного шва» | «мируемых пока-») с одной
            # базовой линией на всех: строки соседних граф стоят вразбежку, и фрагмент другой графы
            # вставал на 8 pt выше своего места — в Word между строками ячейки зияла пустота
            ys = []
            for ph in phrases:
                bots = sorted(w.y1 for w in ph if sum(c.isalnum() for c in w.text) >= 2)
                off = bots and abs(statistics.median(bots) - ln.baseline) > PHRASE_BASE_SHIFT * max(ln.x_size, 1.0)
                ys.append(bots[0] * s if off else y)
            for phrase, y in zip(phrases, ys):
                # в штампе строка Tesseract идёт через графы, а высота букв ненадёжна (линии рядом):
                # кегль каждой графы — по ширине её слов («СТМ(ТК,ЗК) 14-29-2009» — 16 pt, «4» — 11)
                fs = line_fs
                if in_stamp:
                    pbw = _size_by_width(phrase, regular, s)
                    if pbw and abs(pbw - line_fs) / line_fs > PAR_WIDTH_TRUST:
                        fs = snap_size(pbw)
                # внутри фрагмента группируем подряд идущие слова одного стиля
                runs: list[tuple[tuple, list[Word]]] = []
                for w in phrase:
                    st = styles[idx]
                    idx += 1
                    if runs and runs[-1][0] == st:
                        runs[-1][1].append(w)
                    else:
                        runs.append((st, [w]))
                x = max(phrase[0].x0 * s, prev_end + regular.text_length(" ", fontsize=fs))
                for (is_bold, is_italic, color), ws in runs:
                    # пробел в конце каждого фрагмента: строки абзаца и ячеек не слипаются в Word;
                    # после переноса в конце строки — нет, слово продолжается на следующей
                    text = " ".join(w.text for w in ws)
                    if not (hyphen and ws[-1] is words[-1]):
                        text += " "
                    f = face_fonts[(bool(is_bold), bool(is_italic))]
                    writer(color).append((x, y), text, font=f, fontsize=fs)
                    x += f.text_length(text, fontsize=fs)
                prev_end = x
                n_words += len(phrase)
    if state["tw"] is not None:
        state["tw"].write_text(page)
    # повёрнутые надписи: строка поворачивается вокруг начала базовой линии
    for v in res.vertical:
        if _inside((v.x0 + v.x1) / 2, (v.y0 + v.y1) / 2, photos):
            continue
        # кегль — по высоте букв, но не больше ширины столбика: «слово» с мусором рядом давало
        # высоту в пол-листа, и «Инв» выходило буквами в 60 pt поперёк чертежа
        fs = snap_size(max(4.0, min(v.size_px * s / 0.95, (v.x1 - v.x0) * s / 0.8, VERT_MAX_PT)))
        if v.up:      # снизу вверх: базовая линия у правого края столбика, начало — внизу
            origin = pymupdf.Point(v.x1 * s - 0.22 * fs, v.y1 * s)
            angle = 90
        else:         # сверху вниз: базовая линия у левого края, начало — вверху
            origin = pymupdf.Point(v.x0 * s + 0.22 * fs, v.y0 * s)
            angle = -90
        length = regular.text_length(v.text, fontsize=fs)
        target = (v.y1 - v.y0) * s
        if length > target * 1.15:
            fs = max(4.0, fs * target / length)
        tw = pymupdf.TextWriter(page.rect)
        try:
            tw.append(origin, v.text, font=regular, fontsize=fs)
            tw.write_text(page, morph=(origin, pymupdf.Matrix(angle)))
            n_words += len(v.text.split())
        except Exception:
            log.debug("vertical text not written", exc_info=True)
    # печати и подписи — поверх текста, только цветные пиксели (текст под ними остаётся текстом)
    for rect in marks:
        try:
            png = _ink_png(img, rect)
        except Exception:
            continue
        if png:
            x0, y0, x1, y1 = rect
            page.insert_image(pymupdf.Rect(x0 * s, y0 * s, x1 * s, y1 * s), stream=png)
    return n_words


PHRASE_BASE_SHIFT = 0.45       # низ слов фрагмента строки дальше стольких кеглей от её базовой линии —
                               # фрагмент на своей (по низу слов)
WIDTH_SIZE_TRUST = 0.2         # кегль по высоте расходится с кеглем по ширине больше — по ширине
PAR_WIDTH_TRUST = 0.1          # то же для абзаца целиком (слов больше — оценка надёжнее)
PAR_WIDTH_TRUST_MANY = 0.05    # …а по ширине многих слов (не меньше PAR_WIDTH_MANY) — уже при таком
PAR_WIDTH_MANY = 8
BODY_WIDTH_SNAP = 0.1          # строка шириной слов в пределах 10 % от основного кегля — основным


def _size_by_width(words: list[Word], font: pymupdf.Font, s: float) -> float | None:
    """Кегль, при котором слова строки выбранным шрифтом той же ширины, что на скане (медиана)."""
    vals, chars = [], 0
    for w in words:
        if w.conf >= 60 and sum(c.isalnum() for c in w.text) >= 2:
            unit = font.text_length(w.text, fontsize=1.0)
            if unit > 0:
                vals.append((w.x1 - w.x0) * s / unit)
                chars += len(w.text)
    return statistics.median(vals) if vals and chars >= 4 else None


JUSTIFY_TOL = 0.6       # концы строк абзаца в пределах стольких «x» друг от друга — по ширине
JUSTIFY_MIN_LINES = 3   # строк в абзаце (вместе с последней)


def _justified_edge(par: Paragraph) -> float | None:
    """Абзац «по ширине»: все строки, кроме последней, кончаются на одном правом крае (переносы,
    растянутые пробелы скана). → этот край, px; иначе None."""
    lines = [ln for ln in par.lines if ln.words]
    if len(lines) < JUSTIFY_MIN_LINES:
        return None
    body = lines[:-1]
    ends = [ln.words[-1].x1 for ln in body]
    xs = [ln.x_size for ln in lines if ln.x_size > 0]
    if not xs:
        return None
    tol = JUSTIFY_TOL * statistics.median(xs)
    if max(ends) - min(ends) > tol:
        return None
    left = min(ln.words[0].x0 for ln in lines)
    if max(ends) - left < 12 * statistics.median(xs):
        return None                      # узкая колонка (ячейка): короткие строки совпадают случайно
    return statistics.median(ends)


def _justify_line(words: list[Word], styles: list, faces: dict, fs: float, s: float, edge: float,
                  hyphen: bool):
    """Слова строки «по ширине»: каждое на своём месте скана, последнее кончается на edge.
    → [(x, текст, стиль)] или None, если слова не помещаются (шрифт шире скана)."""
    sp = faces[(False, False)].text_length(" ", fontsize=fs)
    out, prev_end = [], -1e9
    for k, (w, st) in enumerate(zip(words, styles)):
        last = k == len(words) - 1
        text = w.text if (last and hyphen) else w.text + " "
        width = faces[(bool(st[0]), bool(st[1]))].text_length(text, fontsize=fs)
        if last:
            x = edge * s + sp - width        # конец видимого текста — на краю, пробел за ним
            if x < prev_end + 0.3 * sp:
                return None
        else:
            x = max(w.x0 * s, prev_end)
        out.append((x, text, st))
        prev_end = x + width
    return out


def _width_agrees(words: list[Word], font: pymupdf.Font, s: float) -> bool:
    """Кегли по ширине отдельных слов строки близки (≥ 2 слов, разброс ≤ 15 %)."""
    vals = []
    for w in words:
        if w.conf >= 60 and sum(c.isalnum() for c in w.text) >= 3:
            unit = font.text_length(w.text, fontsize=1.0)
            if unit > 0:
                vals.append((w.x1 - w.x0) * s / unit)
    return len(vals) >= 2 and max(vals) <= 1.15 * min(vals)


WIDTH_K_RANGE = (0.85, 1.12)   # поправка кегля по ширине слов — не дальше этого
WIDTH_K_MIN_WORDS = 20


def _width_factor(res: OcrResult, font: pymupdf.Font, s: float) -> float:
    """Отношение ширины слов на скане к ширине тех же слов выбранным шрифтом при кегле по высоте
    букв (медиана по уверенно прочитанным словам) или 1.0 — слов мало, разница в пределах 3 %."""
    ratios = []
    for p in res.paragraphs:
        for ln in p.lines:
            fs = ln.x_size * s / X_SIZE_TO_PT
            if fs <= 0:
                continue
            for w in ln.words:
                if w.conf >= 85 and len(w.text) >= 5 and w.text.isalpha():
                    natural = font.text_length(w.text, fontsize=fs)
                    if natural > 0:
                        ratios.append((w.x1 - w.x0) * s / natural)
    if len(ratios) < WIDTH_K_MIN_WORDS:
        return 1.0
    k = statistics.median(ratios)
    if abs(k - 1.0) < 0.03:
        return 1.0
    return min(max(k, WIDTH_K_RANGE[0]), WIDTH_K_RANGE[1])


_COMPOUND_END = re.compile(r"(?i)[нк]о$")      # «волоконно-», «технико-», «научно-»
_SUFFIX_START = re.compile(r"(?i)^ст[иьяю]")    # «плотно-» / «сти» — суффикс, а не второе слово


def _line_end_hyphen(text: str, nxt: "Line") -> str | None:
    """Строка кончается переносом слова: 'soft' — перенос по слогам («монтаж-» / «ные»: в Word
    мягкий перенос), 'hard' — дефис сложного слова («волоконно-» / «оптических»: дефис остаётся,
    пробела нет), None — не перенос (следующая строка с прописной, тире, число)."""
    if len(text) < 3 or text[-1] not in "-‐­" or not text[-2].isalpha():
        return None
    first = next((w.text for w in nxt.words if w.text.strip()), "")
    if not first or not first[0].isalpha() or not first[0].islower():
        return None
    stem = text[:-1]
    if len(stem) >= 5 and _COMPOUND_END.search(stem) and not _SUFFIX_START.match(first):
        return "hard"
    return "soft"


def _overlap(a: Rect, b: Rect) -> float:
    return max(0.0, min(a[2], b[2]) - max(a[0], b[0])) * max(0.0, min(a[3], b[3]) - max(a[1], b[1]))


def _scan_crop_png(img: Image.Image, rect: Rect) -> bytes | None:
    """Кусок скана как есть (рисунок): чёрно-белый — PNG в оттенках серого, цветной — JPEG."""
    x0, y0, x1, y1 = (int(rect[0]), int(rect[1]), int(math.ceil(rect[2])), int(math.ceil(rect[3])))
    if x1 - x0 < 2 or y1 - y0 < 2:
        return None
    crop = img.crop((x0, y0, x1, y1))
    buf = io.BytesIO()
    rgb = crop.convert("RGB")
    import numpy as np
    arr = np.asarray(rgb, dtype=np.int16)
    if int((arr.max(axis=2) - arr.min(axis=2)).max(initial=0)) < 40:
        crop.convert("L").save(buf, format="PNG", optimize=True)
    else:
        rgb.save(buf, format="JPEG", quality=88)
    return buf.getvalue()


def _ink_png(img: Image.Image, rect: Rect) -> bytes | None:
    """Вырезка печати/подписи: цветные пиксели как есть, остальное прозрачно."""
    import numpy as np
    box = tuple(int(round(v)) for v in rect)
    crop = img.convert("RGB").crop(box)
    alpha = colored_ink(crop)
    if not alpha.any():
        return None
    from PIL import ImageFilter
    a = Image.fromarray((alpha * 255).astype(np.uint8)).filter(ImageFilter.MaxFilter(3))
    rgba = crop.copy()
    rgba.putalpha(a)
    buf = io.BytesIO()
    rgba.save(buf, format="PNG", optimize=True)
    return buf.getvalue()


_LAT2CYR = str.maketrans("ABCEHKMOPTXYaceopxy", "АВСЕНКМОРТХУасеорху")
_HOMOGLYPHS = set("ABCEHKMOPTXYaceopxy")


def _is_cyr(c: str) -> bool:
    return "\u0400" <= c <= "\u04ff"


def fix_homoglyphs(words: list[Word]) -> list[Word]:
    """Латинские двойники русских букв в русской строке → кириллица («OOO» → «ООО», «B границах»
    → «В границах», «Cухаревой» → «Сухаревой»): Tesseract с rus+eng путает их, а в Word такие слова
    не находятся поиском. Слова с латинскими буквами без двойников (Bilt, MPa) не трогаем."""
    letters = [c for w in words for c in w.text if c.isalpha()]
    if not letters:
        return words
    cyr_share = sum(_is_cyr(c) for c in letters) / len(letters)
    out = []
    for w in words:
        lat = [c for c in w.text if c.isalpha() and not _is_cyr(c)]
        if lat and all(c in _HOMOGLYPHS for c in lat):
            mixed = any(_is_cyr(c) for c in w.text)
            if mixed or cyr_share >= 0.85:
                w = Word(w.text.translate(_LAT2CYR), w.x0, w.y0, w.x1, w.y1, w.conf)
        out.append(w)
    return out


_DASH_WORDS = ("—", "–", "‒", "-", "−")


def _lone_dash(words: list[Word], k: int, fs_px: float, v_rules: list[Rect]) -> Word | None:
    """Прочерк «-» один в ячейке таблицы — это «нет значения», его не выбрасываем как артефакт
    широкого пробела строки по ширине."""
    w = words[k]
    if w.text not in _DASH_WORDS:
        return None
    cy = (w.y0 + w.y1) / 2

    def apart(a: Word, b: Word) -> bool:
        ruled = any(a.x1 - 2 <= (r[0] + r[2]) / 2 <= b.x0 + 2 and r[1] <= cy <= r[3] for r in v_rules)
        return ruled or b.x0 - a.x1 > 3.0 * fs_px

    alone = len(words) == 1
    left = k == 0 or apart(words[k - 1], w)
    right = k == len(words) - 1 or apart(w, words[k + 1])
    in_cell = any(r[1] <= cy <= r[3] for r in v_rules)
    return w if (alone and in_cell) or (left and right and not alone) else None


# --------------------------------------------------------------------------- точка входа

PHOTO_PAGE_MIN = 1370.0     # pt: длинная сторона больше A3 (1191 pt) с запасом
PHOTO_MAX_PPI = 100.0       # снимок, у которого пиксель ≈ пункт листа: размер листа ничего не значит
PHOTO_LONG_IN = 842 / 72    # такой снимок — лист A4 (длинная сторона, дюймы)
PHOTO_UPSCALE = 1.5         # не увеличивать снимок больше чем в полтора раза
PHOTO_EDGE = 0.02           # доля стороны снимка у края: стол и тень за краем листа (поля листа шире)


def photo_page_inches(page: pymupdf.Page) -> tuple[float, float] | None:
    """Снимок листа с телефона (iOS «Сканировать документы», Quartz PDFContext): страница — одна
    картинка, а размер страницы равен её размеру в пикселях (72 «dpi»), 86 × 60 см вместо A4.

    По такому размеру распознавание рендерило 40 млн пикселей (2 ГБ памяти, в браузере — отказ),
    пороги в дюймах промахивались в три раза, а в Word выходил лист 86 × 60 см с текстом 30 pt.
    Возвращает настоящий размер листа в дюймах (A4 с пропорциями снимка) или None."""
    r = page.rect
    if max(r.width, r.height) < PHOTO_PAGE_MIN or page.get_text("text").strip():
        return None
    try:
        images = page.get_images(full=True)
        if len(images) != 1:
            return None
        bbox = page.get_image_bbox(images[0])
        width_px = images[0][2]
    except Exception:
        return None
    if bbox.is_empty or bbox.width * bbox.height < 0.9 * r.width * r.height:
        return None
    ppi = width_px / (bbox.width / 72)
    if ppi > PHOTO_MAX_PPI:
        return None
    long_in = PHOTO_LONG_IN
    short_in = long_in * min(r.width, r.height) / max(r.width, r.height)
    return (long_in, short_in) if r.width >= r.height else (short_in, long_in)


def render_page(page: pymupdf.Page, dpi: int) -> tuple[Image.Image, float]:
    w_in, h_in = page.rect.width / 72, page.rect.height / 72
    phys = photo_page_inches(page)
    if phys is not None:
        # рендер в пикселях настоящего листа: dpi листа → масштаб страницы, но не крупнее снимка × 1,5
        scale = min(dpi * phys[0] / w_in, PHOTO_UPSCALE * _native_ppi(page))
        pix = page.get_pixmap(dpi=max(int(scale), 1), alpha=False, colorspace=pymupdf.csRGB)
        img = Image.frombytes("RGB", (pix.width, pix.height), pix.samples)
        return img, pix.width / phys[0]
    dpi = min(dpi, int(math.sqrt(MAX_RENDER_PIXELS / max(w_in * h_in, 0.01))))
    pix = page.get_pixmap(dpi=dpi, alpha=False, colorspace=pymupdf.csRGB)
    img = Image.frombytes("RGB", (pix.width, pix.height), pix.samples)
    # фактический dpi по ширине (get_pixmap округляет размеры)
    return img, pix.width / w_in


def _native_ppi(page: pymupdf.Page) -> float:
    img = page.get_images(full=True)[0]
    return img[2] / (page.get_image_bbox(img).width / 72)


@dataclass
class PreparedScan:
    """Страница-скан, подготовленная к распознаванию."""
    img: Image.Image          # цветная, повёрнутая и выровненная
    clean: Image.Image        # серая, без линий таблиц — её распознаёт Tesseract
    dpi: float
    h_rules: list[Rect]
    v_rules: list[Rect]
    free_rules: list[Rect] = field(default_factory=list)   # линии полей формы, разделители
    marks: list[Rect] = field(default_factory=list)        # печати и подписи цветными чернилами
    combs: list[Rect] = field(default_factory=list)        # «номер в клетках»: рамки групп клеток
    geometry: "ScanGeometry | None" = None                   # как img получена из листа PDF


def flatten_light(img: Image.Image) -> Image.Image:
    """Снимок листа телефоном: свет неровный (тень от руки, серый угол, зелёный стол по краю), тонкие
    линии таблиц светлее порога «тёмного». Каждый канал делится на фон — его даёт морфологическое
    закрытие в уменьшенной копии (текст и линии тоньше окна, фон — нет): бумага становится белой,
    чернила сохраняют цвет, поле за краем листа исчезает."""
    import cv2
    import numpy as np
    arr = np.asarray(img).astype(np.float32)
    h, w = arr.shape[:2]
    f = max(1, min(h, w) // 400)
    small = cv2.resize(arr, (max(1, w // f), max(1, h // f)), interpolation=cv2.INTER_AREA)
    k = max(7, (min(small.shape[:2]) // 25) | 1)
    kernel = cv2.getStructuringElement(cv2.MORPH_ELLIPSE, (k, k))
    bg = cv2.morphologyEx(small, cv2.MORPH_CLOSE, kernel)
    bg = cv2.GaussianBlur(bg, (0, 0), k / 3)
    bg = cv2.resize(bg, (w, h), interpolation=cv2.INTER_LINEAR)
    out = np.clip(arr / np.maximum(bg, 1.0) * 255.0, 0, 255).astype(np.uint8)
    # край снимка — стол, тень, край листа: текста там нет (поля листа шире), заливаем белым
    by, bx = max(2, int(h * PHOTO_EDGE)), max(2, int(w * PHOTO_EDGE))
    out[:by], out[-by:], out[:, :bx], out[:, -bx:] = 255, 255, 255, 255
    return Image.fromarray(out)


DEWARP_MIN_SPREAD = 0.3     # градусов: наклон линий меняется по листу — бумага изогнута
DEWARP_MAX_ANGLE = 4.0


def _line_angles(dark, dpi: float, vertical: bool):
    """Длинные почти горизонтальные (или вертикальные) отрезки: (координата середины поперёк, угол)."""
    import cv2
    import numpy as np
    m = dark.T if vertical else dark
    found = cv2.HoughLinesP(np.ascontiguousarray(m), 1, np.pi / 1800, threshold=int(dpi),
                            minLineLength=int(dpi * 1.5), maxLineGap=int(dpi * 0.06))
    out = []
    if found is None:
        return out
    for x1, y1, x2, y2 in found.reshape(-1, 4).tolist():
        if x2 == x1:
            continue
        a = math.degrees(math.atan2(y2 - y1, x2 - x1))
        if abs(a) <= DEWARP_MAX_ANGLE:
            out.append(((y1 + y2) / 2, a))
    return out


def _angle_profile(samples, length: int, step: int):
    """Наклон как функция координаты: медиана по полосам, между полосами — линейно."""
    import numpy as np
    if len(samples) < 4:
        return None
    angles = [a for _, a in samples]
    if max(angles) - min(angles) < DEWARP_MIN_SPREAD:
        return None
    centers, values = [], []
    for start in range(0, length, step):
        band = [a for c, a in samples if start <= c < start + step]
        if band:
            centers.append(start + step / 2)
            values.append(float(np.median(band)))
    if len(centers) < 2:
        return None
    return np.interp(np.arange(length), centers, values)


def dewarp_photo(img: Image.Image, gray: Image.Image, dpi: float) -> tuple[Image.Image, Image.Image]:
    """Снимок изогнутого листа: линии таблицы наверху наклонены на 2°, в середине ровные, внизу —
    в другую сторону. Общий поворот этого не исправит, и линии таблиц не находились (каждая —
    «лесенка» толще допуска). Наклон горизонталей измеряется по высоте листа, вертикалей — по
    ширине, и снимок выпрямляется сдвигом строк и столбцов (cv2.remap)."""
    import cv2
    import numpy as np
    arr = np.asarray(gray)
    dark = ((arr < PHOTO_DARK) * 255).astype(np.uint8)
    h, w = arr.shape
    step = max(1, int(dpi))
    rows = _angle_profile(_line_angles(dark, dpi, False), h, step)
    cols = _angle_profile(_line_angles(dark, dpi, True), w, step)
    if rows is None and cols is None:
        return img, gray
    ys, xs = np.mgrid[0:h, 0:w].astype(np.float32)
    map_y = ys + ((xs - w / 2) * np.tan(np.radians(rows))[:, None]).astype(np.float32) if rows is not None else ys
    map_x = xs + ((ys - h / 2) * np.tan(np.radians(cols))[None, :]).astype(np.float32) if cols is not None else xs
    del ys, xs
    out_gray = cv2.remap(arr, map_x, map_y, cv2.INTER_LINEAR, borderMode=cv2.BORDER_CONSTANT, borderValue=255)
    out_img = cv2.remap(np.asarray(img), map_x, map_y, cv2.INTER_LINEAR, borderMode=cv2.BORDER_CONSTANT,
                        borderValue=(255, 255, 255))
    return Image.fromarray(out_img), Image.fromarray(out_gray)


TRACK_STEP = 8          # px: шаг отслеживания линии
TRACK_WIN = 3           # px: на сколько линия может сместиться за шаг
TRACK_DARK = 200        # средняя яркость окна на линии
TRACK_MISS = 6          # шагов подряд без линии — конец линии
TRACK_GRID = 16         # px: шаг сетки поля смещений
TRACK_MIN_SHARE = 0.35  # доля ширины листа: короче — подчёркивание, а не линия таблицы


def _track_line(arr, x: int, y: int, direction: int):
    """Проходит тёмную горизонтальную линию от (x, y) влево или вправо: [(x, y)]."""
    h, w = arr.shape
    pts, miss = [], 0
    while 0 <= x < w and miss <= TRACK_MISS:
        y0, y1 = max(0, y - TRACK_WIN), min(h, y + TRACK_WIN + 1)
        col = arr[y0:y1, max(0, x - TRACK_STEP // 2):x + TRACK_STEP // 2 + 1].mean(axis=1)
        k = int(col.argmin())
        if col[k] < TRACK_DARK:
            y, miss = y0 + k, 0
            pts.append((x, y))
        else:
            miss += 1
        x += direction * TRACK_STEP
    return pts


def curve_field(gray: Image.Image, dpi: float):
    """Поле сдвигов по вертикали, выпрямляющее изогнутые горизонтали (край листа загнут: линия
    таблицы к правому краю уходит на 20 пикселей вверх, и наклоном это не исправить). Каждая
    длинная линия прослеживается по всей длине, её точки встают на общую высоту; между линиями —
    линейно. None — линий мало."""
    import cv2
    import numpy as np
    arr = np.asarray(gray).astype(np.float32)
    h, w = arr.shape
    dark = ((arr < PHOTO_DARK) * 255).astype(np.uint8)
    seeds = sorted(_line_seeds(dark, dpi), key=lambda t: t[1])
    tracks = []
    for x, y in seeds:
        if any(abs(t_y(t, x) - y) < 8 for t in tracks):
            continue
        pts = sorted(_track_line(arr, x, y, -1) + _track_line(arr, x + TRACK_STEP, y, 1))
        if pts and pts[-1][0] - pts[0][0] >= TRACK_MIN_SHARE * w:
            tracks.append(pts)
    if len(tracks) < 3:
        return None
    gx = np.arange(0, w + TRACK_GRID, TRACK_GRID)
    gy = np.arange(0, h + TRACK_GRID, TRACK_GRID)
    rows = []
    for pts in tracks:
        xs = np.array([p[0] for p in pts], np.float32)
        ys = np.array([p[1] for p in pts], np.float32)
        ref = float(np.median(ys))
        rows.append((ref, np.interp(gx, xs, ys), xs[0], xs[-1]))
    rows.sort(key=lambda r: r[0])
    grid = np.empty((len(gy), len(gx)), np.float32)
    for j, x in enumerate(gx):
        # только линии, что доходят до этого столбца: за концом линии её высота ничего не говорит
        here = [(r[0], r[1][j]) for r in rows if r[2] - TRACK_GRID <= x <= r[3] + TRACK_GRID]
        if not here:
            grid[:, j] = gy
            continue
        refs = np.array([a for a, _ in here])
        off = np.array([b - a for a, b in here])
        grid[:, j] = gy + np.interp(gy, refs, off)
    grid = cv2.GaussianBlur(grid - gy[:, None].astype(np.float32), (0, 0), 2) + gy[:, None]
    return cv2.resize(grid.astype(np.float32), (w, h), interpolation=cv2.INTER_LINEAR)


def t_y(track, x: float) -> float:
    xs = [p[0] for p in track]
    ys = [p[1] for p in track]
    import numpy as np
    return float(np.interp(x, xs, ys))


def _line_seeds(dark, dpi: float):
    """Середины длинных почти горизонтальных отрезков — откуда отслеживать линии."""
    import cv2
    import numpy as np
    found = cv2.HoughLinesP(dark, 1, np.pi / 1800, threshold=int(dpi), minLineLength=int(dpi * 1.5),
                            maxLineGap=int(dpi * 0.06))
    out = []
    if found is None:
        return out
    for x1, y1, x2, y2 in found.reshape(-1, 4).tolist():
        if x2 != x1 and abs(y2 - y1) <= abs(x2 - x1) * 0.07:
            out.append(((x1 + x2) // 2, (y1 + y2) // 2))
    return out


def straighten_rows(img: Image.Image, gray: Image.Image, dpi: float) -> tuple[Image.Image, Image.Image]:
    import cv2
    import numpy as np
    field = curve_field(gray, dpi)
    if field is None:
        return img, gray
    h, w = field.shape
    map_x = np.tile(np.arange(w, dtype=np.float32), (h, 1))
    out_gray = cv2.remap(np.asarray(gray), map_x, field, cv2.INTER_LINEAR, borderMode=cv2.BORDER_CONSTANT,
                         borderValue=255)
    out_img = cv2.remap(np.asarray(img), map_x, field, cv2.INTER_LINEAR, borderMode=cv2.BORDER_CONSTANT,
                        borderValue=(255, 255, 255))
    return Image.fromarray(out_img), Image.fromarray(out_gray)


def prepare_scan(page: pymupdf.Page, dpi: int | None = None, detect_orientation: bool = True) -> PreparedScan:
    from PIL import ImageFilter

    img, real_dpi = render_page(page, dpi or settings.ocr_dpi)
    photo = photo_page_inches(page) is not None
    if photo:
        try:
            img = flatten_light(img)
        except Exception:
            photo = False
    gray = img.convert("L").filter(ImageFilter.MedianFilter(3))  # убирает «соль и перец» скана
    size0 = img.size
    rotation = detect_rotation(gray) if detect_orientation and tesseract_available() else 0
    if rotation:
        img = img.rotate(-rotation, expand=True)
        gray = gray.rotate(-rotation, expand=True)
    skew = estimate_skew(gray)
    if abs(skew) >= 0.1:
        img = img.rotate(skew, resample=Image.BICUBIC, fillcolor=(255, 255, 255))
        gray = gray.rotate(skew, resample=Image.BICUBIC, fillcolor=255)
    if photo:
        try:
            img, gray = dewarp_photo(img, gray, real_dpi)
            img, gray = straighten_rows(img, gray, real_dpi)
        except Exception:
            pass                         # выпрямление — улучшение, не повод терять страницу
    ink = None
    if photo:
        try:
            ink = colored_ink(img)       # серый порог снимка выше — печать и подпись сошли бы за линии
        except Exception:
            ink = None
    rules = detect_rules(gray, real_dpi, photo=photo, ignore=ink)
    if rules.erase is not None:
        import numpy as np
        arr = np.asarray(gray).copy()
        arr[rules.erase] = 255
        clean = Image.fromarray(arr)
    else:
        clean = erase_rules(gray, rules.h + rules.v + rules.free)
    if photo:
        try:
            clean = erase_line_crumbs(clean, rules.h + rules.free, real_dpi, PHOTO_DARK)
        except Exception:
            pass
    if rules.combs:
        clean = erase_comb_frames(clean, rules.combs, PHOTO_DARK if photo else 150)
    marks: list[Rect] = []
    try:
        ink = colored_ink(img)
        marks = find_ink_marks(img, real_dpi, ink)
        if marks:
            clean = _erase_ink(clean, img, ink, marks, real_dpi)
    except Exception:          # печати — улучшение, не повод терять страницу
        marks = []
    geometry = ScanGeometry(size0, rotation, skew if abs(skew) >= 0.1 else 0.0, real_dpi,
                            (page.rect.width, page.rect.height), img.size)
    return PreparedScan(img, clean, real_dpi, rules.h, rules.v, rules.free, marks, rules.combs, geometry)


@dataclass
class ScanGeometry:
    """Как подготовленная к распознаванию картинка получена из листа PDF (prepare_scan)."""
    size: tuple[int, int]               # рендер листа, px
    rotation: int                       # поворот по часовой: 0/90/180/270
    skew: float                         # выравнивание наклона, ° (Image.rotate)
    dpi: float                          # px на дюйм собранной страницы
    page: tuple[float, float]           # размер листа, pt (как показан)
    final: tuple[int, int]              # размер картинки после поворота и выравнивания, px


def scan_matrix(g: ScanGeometry) -> pymupdf.Matrix:
    """Координаты собранной из скана страницы (pt) → координаты исходного листа (pt), ось y вниз."""
    w0, h0 = g.size
    w1, h1 = (h0, w0) if g.rotation in (90, 270) else (w0, h0)
    fx, fy = w1 / max(g.final[0], 1), h1 / max(g.final[1], 1)    # снимок после выпрямления — иного размера
    th = math.radians(g.skew)
    cos, sin = math.cos(th), math.sin(th)

    def f(u: float, v: float) -> tuple[float, float]:
        x, y = u * g.dpi / 72.0 * fx, v * g.dpi / 72.0 * fy
        dx, dy = x - w1 / 2, y - h1 / 2                  # выравнивание наклона назад
        x, y = w1 / 2 + dx * cos - dy * sin, h1 / 2 + dx * sin + dy * cos
        if g.rotation == 90:                              # поворот назад
            x, y = y, h0 - 1 - x
        elif g.rotation == 180:
            x, y = w0 - 1 - x, h0 - 1 - y
        elif g.rotation == 270:
            x, y = w0 - 1 - y, x
        return x * g.page[0] / w0, y * g.page[1] / h0

    (e, ff), (x1, y1), (x2, y2) = f(0, 0), f(1000, 0), f(0, 1000)
    return pymupdf.Matrix((x1 - e) / 1000, (y1 - ff) / 1000, (x2 - e) / 1000, (y2 - ff) / 1000, e, ff)


def add_text_layer(page: pymupdf.Page, text_page: pymupdf.Page, g: ScanGeometry | None,
                   font: pymupdf.Font) -> int:
    """Невидимый текст распознанной страницы text_page поверх исходного листа page (как в
    «PDF с поиском»: лист выглядит как был, текст ищется и копируется). Возвращает число фрагментов."""
    m = scan_matrix(g) if g is not None else pymupdf.Matrix(
        page.rect.width / max(text_page.rect.width, 1), page.rect.height / max(text_page.rect.height, 1))
    tw = pymupdf.TextWriter(page.rect)
    n = 0
    for block in text_page.get_text("dict")["blocks"]:
        for line in block.get("lines", ()):
            if abs(line["dir"][1]) > 0.1 or line["dir"][0] < 0:
                continue        # вертикальная надпись: в слое — только горизонтальный текст
            for span in line["spans"]:
                text = span["text"]
                if not text.strip():
                    continue
                size = span["size"]
                width = span["bbox"][2] - span["bbox"][0]
                length = font.text_length(text, fontsize=size)
                if length > 0 and width > 0:
                    size *= max(0.5, min(2.0, width / length))     # ширина как у слова на листе
                try:
                    tw.append(span["origin"], text, font=font, fontsize=size)
                    n += 1
                except Exception:
                    continue
    if n:
        # морф TextWriter задан в координатах PDF (ось y вверх)
        up = pymupdf.Matrix(m.a, -m.b, -m.c, m.d, m.e, -m.f)
        tw.write_text(page, morph=(pymupdf.Point(0, 0), up), render_mode=3)
    return n


def erase_comb_frames(gray: Image.Image, combs: list[Rect], level: int = 150) -> Image.Image:
    """Стереть рамки клеток, оставив знаки в них: в каждой вырезке убирается самая большая связная
    область — сама рамка с перегородками."""
    import cv2
    import numpy as np
    arr = np.asarray(gray).copy()
    for x0, y0, x1, y1 in combs:
        x0, y0, x1, y1 = int(x0), int(y0), int(x1), int(y1)
        dark = (arr[y0:y1, x0:x1] < level).astype(np.uint8)
        n, labels, stats, _ = cv2.connectedComponentsWithStats(dark, connectivity=8)
        if n < 2:
            continue
        frame = 1 + int(np.argmax(stats[1:, cv2.CC_STAT_AREA]))
        grow = 3 if level <= 150 else 7          # на снимке у рамки светлая кайма — стираем шире
        ring = cv2.dilate((labels == frame).astype(np.uint8), np.ones((grow, grow), np.uint8)) > 0
        arr[y0:y1, x0:x1][ring] = 255
    return Image.fromarray(arr)


def _erase_ink(gray: Image.Image, rgb: Image.Image, ink, marks: list[Rect], dpi: float,
               black_level: int = 110) -> Image.Image:
    """Стереть печати и подписи со скана для распознавания.

    Края штрихов цветных чернил светлее и почти серые — по насыщенности их не видно, а оставшиеся
    «тени» Tesseract принимает за картинку и не читает чёрный текст под печатью («М.П.», «Дата
    выдачи»). Поэтому рядом с цветными чернилами стирается всё, кроме тёмного ненасыщенного —
    чёрного текста."""
    import cv2
    import numpy as np
    arr = np.asarray(gray).copy()
    hsv = cv2.cvtColor(np.asarray(rgb.convert("RGB")), cv2.COLOR_RGB2HSV)
    k = max(3, int(dpi * 0.012)) | 1
    near = cv2.dilate(ink.astype(np.uint8), np.ones((k, k), np.uint8)) > 0
    black = (hsv[..., 2] < black_level) & (hsv[..., 1] < 70)   # на снимке «чёрный» светлее
    for x0, y0, x1, y1 in marks:
        x0, y0, x1, y1 = int(x0), int(y0), int(x1), int(y1)
        zone = near[y0:y1, x0:x1] & ~black[y0:y1, x0:x1]
        arr[y0:y1, x0:x1][zone] = 255
        # бледные следы печати (светлее текста) во всей её рамке
        sub = arr[y0:y1, x0:x1]
        sub[(sub > 150) & ~black[y0:y1, x0:x1]] = 255
    return Image.fromarray(arr)


def scan_png(prep: PreparedScan) -> bytes:
    return _png(prep.clean)


PICTURE_MIN_WORDS = 8         # меньше осмысленных слов — распознавать нечего
PICTURE_PHOTO_SHARE = 0.5     # фото занимает полстраницы и больше…
PICTURE_PHOTO_WORDS = 40      # …а текста как на обложке, а не на странице документа
PICTURE_GARBLED_SHARE = 0.35  # осмысленных слов меньше трети (на тексте — 80–90 %)…
PICTURE_GARBLED_WORDS = 60    # …и немного: это чертёж или карта с повёрнутыми подписями


def looks_like_picture(res: OcrResult, width: float, height: float) -> bool:
    """Страница — иллюстрация (обложка, фотоколлаж), а не скан текста.

    Такую страницу нельзя заменять распознанным текстом: фото выпало бы (оно больше 60 % листа),
    а вместо него остались бы несколько слов, прочитанных с картинки.
    """
    words = [w for p in res.paragraphs for ln in p.lines for w in ln.words]
    good = sum(1 for w in words if w.conf >= 60 and sum(c.isalpha() for c in w.text) >= 2)
    if good < PICTURE_MIN_WORDS:
        return True
    # чертёж, карта, схема: «слова» — это повёрнутые подписи и штриховка, осмысленных почти нет
    meaningful = sum(1 for w in words if w.conf >= 60 and (sum(c.isalpha() for c in w.text) >= 2
                                                          or sum(c.isdigit() for c in w.text) >= 2))
    if meaningful < PICTURE_GARBLED_SHARE * len(words) and meaningful < PICTURE_GARBLED_WORDS:
        return True
    area = max(width * height, 1.0)
    photo = max(((x1 - x0) * (y1 - y0) for x0, y0, x1, y1 in res.photos), default=0.0)
    return photo / area >= PICTURE_PHOTO_SHARE and good < PICTURE_PHOTO_WORDS


# --------------------------------------------------------------------------- вертикальный текст

VERT_MIN_LEN = 2.5        # кеглей: вертикальная надпись не короче
VERT_MAX_THICK = 2.6      # кеглей: и не толще (одна-две строки)
VERT_MIN_CONF = 60
VERT_MIN_CONF_DOWN = 75
VERT_WORD_RATIO = 2.2      # «слово» горизонтального прохода выше ширины во столько раз — повёрнутое
VERT_MAX_PT = 16            # повёрнутые надписи (графы бокового штампа, заголовки) — не крупнее
VERT_MIN_CONF_LATIN = 88   # надпись без русских букв — только при такой уверенности
VERT_MAX = 40             # надписей на лист — больше не читаем (штриховка, а не текст)


def _body_char_px(res: OcrResult, dpi: float) -> float:
    sizes = [ln.x_size for p in res.paragraphs for ln in p.lines
             if ln.x_size > 0 and ln.words and statistics.mean(w.conf for w in ln.words) >= 80]
    return statistics.median(sizes) if sizes else dpi * 0.12


def vertical_candidates(prep: PreparedScan, res: OcrResult) -> list[Rect]:
    """Узкие высокие столбики чернил, не прочитанные как строки: повёрнутый текст."""
    import cv2
    import numpy as np
    dark = (np.asarray(prep.clean) < 150).astype(np.uint8)
    ch = _body_char_px(res, prep.dpi)
    text = np.zeros_like(dark)
    for p in res.paragraphs:
        for ln in p.lines:
            for w in ln.words:
                if _text_word(w) and sum(c.isalpha() for c in w.text) >= 2 and (w.y1 - w.y0) < 1.6 * ch:
                    text[max(0, int(w.y0)):int(w.y1) + 1, max(0, int(w.x0)):int(w.x1) + 1] = 1
    other = dark & (1 - text)
    # буквы повёрнутой строки — в один столбик: склеиваем вдоль строки (по вертикали) сильнее
    kv, kh = max(3, int(ch * 0.9)), max(1, int(ch * 0.25))
    grown = cv2.dilate(other, cv2.getStructuringElement(cv2.MORPH_RECT, (kh, kv)))
    for x0, y0, x1, y1 in prep.v_rules + prep.h_rules:   # графы штампа: надпись и подпись рядом — порознь
        grown[max(0, int(y0) - 1):int(y1) + 2, max(0, int(x0) - 1):int(x1) + 2] = 0
    n, lab, st, _ = cv2.connectedComponentsWithStats(grown, connectivity=8)
    out = []
    for i in range(1, n):
        x, y, w, h, _a = st[i]
        if h < VERT_MIN_LEN * ch or w > VERT_MAX_THICK * ch or w < 0.4 * ch or h < 2.5 * w:
            continue
        ink = int(other[y:y + h, x:x + w].sum())
        if ink < 0.15 * w * h * 0.25:
            continue                     # редкие точки — не текст
        out.append((float(x), float(y), float(x + w), float(y + h)))
    out.sort(key=lambda r: (r[0], r[1]))
    return out[:VERT_MAX]


# графы бокового штампа и дополнительных граф ГОСТ 2.104: на скане чертёжный шрифт читается плохо
# («Ирой. u cama»), а набор надписей известен — неуверенно прочитанная надпись заменяется ближайшей
SIDE_LABELS = ("Инв. № подл.", "Подп. и дата", "Взам. инв. №", "Инв. № дубл.", "Перв. примен.", "Справ. №",
               "Согласовано")
_LOOKALIKE = str.maketrans({"a": "а", "b": "в", "c": "с", "e": "е", "h": "н", "k": "к", "m": "м", "n": "п",
                            "o": "о", "p": "р", "u": "и", "x": "х", "y": "у", "3": "з", "6": "б", "0": "о",
                            "d": "д", "r": "г", "l": "л", "q": "д", "t": "т", "g": "д", "w": "ш", "/": "",
                            "[": "п", "|": "", "°": ""})


STAMP_LABELS = ("Изм.", "Кол.уч.", "Лист", "№ докум.", "№ док.", "докум.", "Подп.", "Подпись", "Дата", "Разраб.", "Пров.",
                "Проверил", "Т.контр.", "Н.контр.", "Нормоконтр.", "Утв.", "Лит.", "Масса", "Масштаб", "Листов",
                "Копировал", "Формат") + SIDE_LABELS
STAMP_SNAP_RATIO = 0.75
STAMP_SNAP_RATIO_LONG = 0.65
STAMP_SNAP_CONF = 85


STAMP_NGRAM_GAP = 1.0     # промежуток между словами одного названия графы — не больше высоты слов


def snap_stamp_words(words: list[Word]) -> list[Word]:
    """Графы штампа, прочитанные с ошибкой («goxym.», «/lodn», «Macca», «Aonuooban»), — к их
    названиям: сначала по три и два слова подряд — к названиям из стольких же слов («Подп. и дата»,
    «№ докум.»), затем по одному. Уверенно прочитанные русские слова (фамилии) не трогаются."""
    def sure(w: Word) -> bool:
        if w.text in STAMP_LABELS or sum(c.isdigit() for c in w.text) > 1:
            return True
        letters = [c for c in w.text if c.isalpha()]
        return w.conf >= STAMP_SNAP_CONF or (w.conf >= 75 and letters and all(_is_cyr(c) for c in letters))

    by_len = {n: [lab for lab in STAMP_LABELS if len(lab.split()) == n] for n in (1, 2, 3)}
    out, k = [], 0
    while k < len(words):
        for n in (3, 2):
            group = words[k:k + n]
            if len(group) < n or all(sure(w) for w in group):
                continue
            # слова одной графы стоят через пробел; «докум. | Подп. | Дата» — три соседние графы
            hgt = max(w.y1 - w.y0 for w in group)
            if any(b.x0 - a.x1 > STAMP_NGRAM_GAP * hgt for a, b in zip(group, group[1:])):
                continue
            text = " ".join(w.text for w in group)
            lab = snap_label(text, by_len[n], STAMP_SNAP_RATIO_LONG)
            if lab and not snap_label(group[0].text, [lab.split()[0]], 0.5):
                lab = None                         # и первое слово похоже на первое слово графы
            if lab:
                out.append(Word(lab, group[0].x0, min(w.y0 for w in group), group[-1].x1,
                                max(w.y1 for w in group), max(w.conf for w in group)))
                k += n
                break
        else:
            w = words[k]
            if not sure(w):
                need = STAMP_SNAP_RATIO if len(w.text) < 5 else STAMP_SNAP_RATIO_LONG
                lab = snap_label(w.text, STAMP_LABELS, need)    # «Neaoxym.» — это «№ докум.» одним словом
                if lab:
                    w = Word(lab, w.x0, w.y0, w.x1, w.y1, w.conf)
            out.append(w)
            k += 1
    return out


def snap_label(text: str, labels=SIDE_LABELS, min_ratio: float = 0.5) -> str | None:
    """Ближайшая графа штампа к прочитанной надписи (сходство букв без точек и пробелов) или None."""
    import difflib

    def norm(t: str) -> str:
        t = re.sub(r"(?i)(^|\s)n[°e2]\s*", r"\1№", t)       # «N°», «Ne» — знак номера
        return "".join(c for c in t.lower().translate(_LOOKALIKE) if c.isalnum() or c == "№")
    got = norm(text)
    if len(got) < 3:
        return None
    best = max(labels, key=lambda lab: difflib.SequenceMatcher(None, got, norm(lab)).ratio())
    return best if difflib.SequenceMatcher(None, got, norm(best)).ratio() >= min_ratio else None


@dataclass
class VerticalJob:
    """Повёрнутые столбики, собранные в картинки для Tesseract (по одной на направление)."""
    ch: float
    crops: list            # [(box, crop)]
    sheets: list           # [(up, Image, rows)], rows = [(k, top, rotated)]
    cands: list | None = None   # сами столбики (без полей crops)


def vertical_job(prep: PreparedScan, cands: list[Rect], ch: float) -> VerticalJob | None:
    """Все столбики, повёрнутые в строку, — в одну картинку на каждое направление (по строке на
    кандидата): так их читает один вызов Tesseract (psm 6), в том числе Tesseract.js в браузере."""
    if not cands:
        return None
    pad = int(0.3 * ch)
    crops = []
    W, H = prep.clean.size
    for x0, y0, x1, y1 in cands:
        box = (max(0, int(x0) - pad), max(0, int(y0) - pad), min(W, int(x1) + pad), min(H, int(y1) + pad))
        crops.append((box, prep.clean.crop(box)))
    sheets = []
    for up in (True, False):
        rows, y, width = [], int(ch), 0
        for k, (box, crop) in enumerate(crops):
            r = crop.rotate(-90 if up else 90, expand=True)
            rows.append((k, y, r))
            y += r.height + int(ch * 1.5)
            width = max(width, r.width)
        sheet = Image.new("L", (width + 2 * int(ch), y + int(ch)), 255)
        for k, top, r in rows:
            sheet.paste(r, (int(ch), top))
        sheets.append((up, sheet, rows))
    return VerticalJob(ch, crops, sheets, list(cands))


def vertical_from_hocr(job: VerticalJob, hocrs: list) -> list[VText]:
    """Разбор распознанных картинок vertical_job (hOCR по порядку job.sheets; None — не распознано):
    у каждого столбика — направление с лучшей уверенностью, подписи граф — к названиям ГОСТ."""
    ch = job.ch
    best: dict[int, tuple[float, list]] = {}
    for (up, _sheet, rows), hocr in zip(job.sheets, hocrs):
        if not hocr:
            continue
        words = [w for p in parse_hocr(hocr).paragraphs for ln in p.lines for w in ln.words]
        for k, top, r in rows:
            mine = [w for w in words if top - ch * 0.5 <= (w.y0 + w.y1) / 2 <= top + r.height + ch * 0.5]
            letters = sum(c.isalpha() for w in mine for c in w.text)
            if not mine or letters < 3:
                continue
            conf = sum(w.conf * len(w.text) for w in mine) / max(1, sum(len(w.text) for w in mine))
            need = VERT_MIN_CONF if up else VERT_MIN_CONF_DOWN     # сверху вниз пишут реже
            label = snap_label(" ".join(w.text for w in sorted(mine, key=lambda w: w.x0))) if up else None
            score = conf + (40 if label else 0)
            # без единой русской буквы — частая ошибка (пятно, штрих рисунка прочитан «ios!»):
            # латиницей вертикально пишут редко — только при высокой уверенности
            if not label and not any(_is_cyr(c) for w in mine for c in w.text) and conf < VERT_MIN_CONF_LATIN:
                continue
            if (conf >= need or label) and score > best.get(k, (0.0,))[0]:
                best[k] = (score, [(w, top) for w in mine], up, conf)
    out = []
    for k, (_score, mine, up, conf) in best.items():
        (bx0, by0, bx1, by1), crop = job.crops[k]
        cw, chh = crop.size
        words = sorted((w for w, _ in mine), key=lambda w: w.x0)
        top = mine[0][1]
        u0, u1 = min(w.x0 for w in words) - int(ch), max(w.x1 for w in words) - int(ch)
        v0, v1 = min(w.y0 for w in words) - top, max(w.y1 for w in words) - top
        if up:          # повёрнута по часовой: (x, y) → (chh-1-y, x)
            x0, x1, y0, y1 = v0, v1, chh - 1 - u1, chh - 1 - u0
        else:           # против часовой: (x, y) → (y, cw-1-x)
            x0, x1, y0, y1 = cw - 1 - v1, cw - 1 - v0, u0, u1
        # рамка слова у Tesseract захватывает соседние штрихи (подпись в соседней графе) — надпись
        # не выходит за свою графу, иначе в Word она попадала в соседнюю ячейку и шла по буквам
        x0, x1 = max(0, x0), min(cw, x1)
        y0, y1 = max(0, y0), min(chh, y1)
        if job.cands:           # поперёк — по самому столбику (у вырезки поля в треть кегля)
            c = job.cands[k]
            x0, x1 = max(x0, c[0] - bx0 - 2), min(x1, c[2] - bx0 + 2)
            if x1 <= x0:
                continue
        size = statistics.median([w.y1 - w.y0 for w in words])
        text = " ".join(w.text for w in words)
        if up and conf < 90:
            text = snap_label(text) or text
        out.append(VText(text, bx0 + x0, by0 + y0, bx0 + x1, by0 + y1, min(conf, 100.0), up, size))
    return _side_label_order(out)


def _side_label_order(vts: list[VText]) -> list[VText]:
    """«Инв. № подл.» в боковом штампе одна — в самой нижней графе; выше неё такая же надпись —
    это «Инв. № дубл.» (буквы «дубл»/«подл» Tesseract путает, а графы одинаковой длины)."""
    orig = [v for v in vts if v.up and v.text == "Инв. № подл."]
    if len(orig) < 2:
        return vts
    low = max(orig, key=lambda v: v.y1)
    for v in orig:
        if v is not low and abs((v.x0 + v.x1) / 2 - (low.x0 + low.x1) / 2) <= 2 * max(v.x1 - v.x0, 1):
            v.text = "Инв. № дубл."
    return vts


def read_vertical(prep: PreparedScan, cands: list[Rect], lang: str, ch: float) -> list[VText]:
    """Читает кандидатов в вертикальный текст локальным Tesseract: vertical_job → vertical_from_hocr."""
    job = vertical_job(prep, cands, ch)
    if job is None:
        return []
    hocrs = []
    for _up, sheet, _rows in job.sheets:
        try:
            hocrs.append(_run_tesseract(_png(sheet), ["-l", lang, "--dpi", str(int(prep.dpi)), "--psm", "6", "hocr"]))
        except OcrError:
            hocrs.append(None)
    return vertical_from_hocr(job, hocrs)


# --------------------------------------------------------------------------- рисунки в скане

GRAPHIC_LINE_IN = 0.25        # дюйма: прямые длиннее — линии (таблиц, рамок), не рисунок
GRAPHIC_MIN_AREA = 10.0       # площадь рисунка не меньше 10 «клеток» кегля…
GRAPHIC_MIN_SIDE = 1.5        # …и обе стороны не меньше полутора кеглей
GRAPHIC_TEXT_SHARE = 0.35     # слова-текст занимают больше трети — это строки текста, а не рисунок
GRAPHIC_GARBLED_CONF = 40     # «слова» с такой уверенностью и ниже — штрихи, подпись, штриховка
GRAPHIC_ROW_LINES = 2.5       # область в строку текста высотой…
GRAPHIC_ROW_CONF = 88         # …с уверенно прочитанными словами…
GRAPHIC_ROW_SHARE = 0.15      # …на такой доле её ширины — строка текста на подложке, не рисунок


def _text_word(w: Word) -> bool:
    t = w.text
    al = sum(c.isalnum() for c in t)
    return w.conf >= 60 and al >= 1 and al >= 0.34 * len(t)


def graphic_regions(prep: PreparedScan, res: OcrResult) -> list[Rect]:
    """Рисунки на скане (эскизы в ячейках таблиц, чертежи, подписи от руки), которые Tesseract
    читает как «слова» из случайных букв («o bc men», «SUI YH Up», «Jee Duero»): такие места
    переносятся картинкой, слова в них отбрасываются.

    Чернила, не покрытые уверенно прочитанными словами и не лежащие на длинных прямых (линии
    таблиц и рамок), собираются в пятна; пятно с соседними линиями рисунка — область. Рисунок —
    область заметного размера, в которой мало строк текста, или область «слов»-мусора."""
    import cv2
    import numpy as np
    dark = (np.asarray(prep.clean) < 150).astype(np.uint8)
    dpi = prep.dpi
    sizes = [ln.x_size for p in res.paragraphs for ln in p.lines
             if ln.x_size > 0 and ln.words and statistics.mean(w.conf for w in ln.words) >= 80]
    ch = statistics.median(sizes) if sizes else dpi * 0.12
    long_px = max(15, int(dpi * GRAPHIC_LINE_IN))
    lines = (cv2.morphologyEx(dark, cv2.MORPH_OPEN, cv2.getStructuringElement(cv2.MORPH_RECT, (long_px, 1)))
             | cv2.morphologyEx(dark, cv2.MORPH_OPEN, cv2.getStructuringElement(cv2.MORPH_RECT, (1, long_px))))
    resid = dark & (1 - cv2.dilate(lines, np.ones((3, 3), np.uint8)))
    words = [w for p in res.paragraphs for ln in p.lines for w in ln.words]
    text = np.zeros_like(resid)
    for w in words:
        if _text_word(w):
            text[max(0, int(w.y0)):int(w.y1) + 1, max(0, int(w.x0)):int(w.x1) + 1] = 1
    for v in res.vertical:
        text[max(0, int(v.y0)):int(v.y1) + 1, max(0, int(v.x0)):int(v.x1) + 1] = 1
    other = resid & (1 - text)
    n, lab, st, _ = cv2.connectedComponentsWithStats(other, connectivity=8)
    if n <= 1:
        return []
    keep = np.zeros(n, np.uint8)
    keep[1:] = st[1:, cv2.CC_STAT_AREA] >= max(6, int((dpi / 300) ** 2 * 12))   # пыль скана
    other = keep[lab]
    k = max(3, int(ch * 0.8))
    grown = cv2.dilate(other, cv2.getStructuringElement(cv2.MORPH_RECT, (k, k)))
    n, lab, st, _ = cv2.connectedComponentsWithStats(grown, connectivity=8)
    seeds = []
    for i in range(1, n):
        x, y, w, h, _a = st[i]
        sub = (lab[y:y + h, x:x + w] == i) & (other[y:y + h, x:x + w] > 0)
        ink = int(sub.sum())
        if ink < 0.5 * ch * ch * 0.15 or (w < 1.2 * ch and h < 1.2 * ch):
            continue
        ys, xs = np.nonzero(sub)
        seeds.append([x + int(xs.min()), y + int(ys.min()), x + int(xs.max()) + 1, y + int(ys.max()) + 1])
    if not seeds:
        return []
    # линии самого рисунка (трубы, стенки) — к его области: связные штрихи, задевающие пятно
    n2, lab2, st2, _ = cv2.connectedComponentsWithStats(dark, connectivity=8)
    page_area = dark.shape[0] * dark.shape[1]
    straight = np.bincount(lab2[lines > 0], minlength=n2)          # пиксели на длинных прямых
    for r in seeds:
        x0, y0, x1, y1 = r
        ids = np.unique(lab2[y0:y1, x0:x1])
        area = max((x1 - x0) * (y1 - y0), 1)
        for i in ids[ids > 0]:
            cx, cy, cw, chh, ca = st2[i]
            if cw * chh > 6 * area or cw * chh > 0.3 * page_area:
                continue                        # рамка, сетка таблицы — не часть рисунка
            ox = max(0, min(x1, cx + cw) - max(x0, cx)) * max(0, min(y1, cy + chh) - max(y0, cy))
            if straight[i] > 0.5 * ca and ox < 0.5 * cw * chh:
                continue                        # линии сетки, задевшие рисунок краем
            r[0], r[1] = min(r[0], int(cx)), min(r[1], int(cy))
            r[2], r[3] = max(r[2], int(cx + cw)), max(r[3], int(cy + chh))
    # соседние и перекрывающиеся области — одна
    gap = 0.5 * ch
    merged = True
    while merged:
        merged = False
        out: list[list[int]] = []
        for r in seeds:
            for o in out:
                if r[0] <= o[2] + gap and o[0] <= r[2] + gap and r[1] <= o[3] + gap and o[1] <= r[3] + gap:
                    o[0], o[1], o[2], o[3] = min(o[0], r[0]), min(o[1], r[1]), max(o[2], r[2]), max(o[3], r[3])
                    merged = True
                    break
            else:
                out.append(list(r))
        seeds = out
    # область не переходит через линии таблицы: рисунок — в своей ячейке (подписи в штампе)
    pieces = []
    for r in seeds:
        pieces += _cut_by_rules(r, prep.h_rules, prep.v_rules, other, ch)
    seeds = pieces
    regions = []
    for x0, y0, x1, y1 in seeds:
        w_ch, h_ch = (x1 - x0) / ch, (y1 - y0) / ch
        def cut(w: Word) -> float:
            return max(0.0, min(w.x1, x1) - max(w.x0, x0)) * max(0.0, min(w.y1, y1) - max(w.y0, y0))
        inside = [w for w in words if cut(w) > 0.3 * (w.x1 - w.x0) * (w.y1 - w.y0)]
        area = max((x1 - x0) * (y1 - y0), 1)
        # слова, задевающие область, — тоже текст: пятно на краю строки («•», хвост буквы) не рисунок
        text_area = sum(cut(w) for w in inside
                        if _text_word(w) and sum(c.isalpha() for c in w.text) >= 3 and (w.y1 - w.y0) <= 1.6 * ch)
        big = w_ch * h_ch >= GRAPHIC_MIN_AREA and min(w_ch, h_ch) >= GRAPHIC_MIN_SIDE
        garbled = (h_ch >= GRAPHIC_MIN_SIDE and inside
                   and all(w.conf <= GRAPHIC_GARBLED_CONF or not _text_word(w) for w in inside))
        # строка таблицы на серой (растровой) подложке: точки фона — «чернила вне слов», но слова
        # в ней прочитаны уверенно — это текст, картинкой он бы пропал из таблицы
        sure_w = sum(min(w.x1, x1) - max(w.x0, x0) for w in inside
                     if w.conf >= GRAPHIC_ROW_CONF and sum(c.isalpha() for c in w.text) >= 3)
        if h_ch <= GRAPHIC_ROW_LINES and sure_w >= GRAPHIC_ROW_SHARE * (x1 - x0) and not garbled:
            continue
        if (big and text_area < GRAPHIC_TEXT_SHARE * area) or garbled:
            regions.append((float(x0), float(y0), float(x1), float(y1)))
    try:
        regions = _regions_to_cells(regions, prep, words, ch)
    except Exception:
        log.debug("graphic regions not fitted to cells", exc_info=True)
    return regions


GRAPHIC_CELL_TEXT = 0.10      # в ячейке с рисунком слов-текста меньше этой доли — ячейка-эскиз


def _grid_lines(prep: PreparedScan, m: float) -> tuple[list[Rect], list[Rect]]:
    """Линии сетки таблиц: оба конца упираются в поперечные линии (прямые эскиза — нет)."""
    H_, V_ = list(prep.h_rules), list(prep.v_rules)

    def hy(r):
        return (r[1] + r[3]) / 2

    def vx(r):
        return (r[0] + r[2]) / 2
    hs = [r for r in H_ if any(abs(vx(v) - r[0]) <= m and v[1] - m <= hy(r) <= v[3] + m for v in V_)
          and any(abs(vx(v) - r[2]) <= m and v[1] - m <= hy(r) <= v[3] + m for v in V_)]
    vs = [r for r in V_ if any(abs(hy(h) - r[1]) <= m and h[0] - m <= vx(r) <= h[2] + m for h in H_)
          and any(abs(hy(h) - r[3]) <= m and h[0] - m <= vx(r) <= h[2] + m for h in H_)]
    return hs, vs


def _cell_groups(regions: list[Rect], prep: PreparedScan, ch: float) -> tuple[dict, list[Rect]]:
    """Области по ячейкам таблиц: {внутренность ячейки: [области]}, и области вне таблиц."""
    m = max(2.0, 0.3 * ch)
    hs, vs = _grid_lines(prep, m)
    W, H = prep.img.size

    def hy(r):
        return (r[1] + r[3]) / 2

    def vx(r):
        return (r[0] + r[2]) / 2

    def cell(r: Rect):
        ups = [h for h in hs if h[0] <= r[0] + m and h[2] >= r[2] - m and hy(h) <= r[1] + m]
        downs = [h for h in hs if h[0] <= r[0] + m and h[2] >= r[2] - m and hy(h) >= r[3] - m]
        if not ups or not downs:
            return None
        up, down = max(ups, key=hy), min(downs, key=hy)
        lefts = [v for v in vs if v[1] <= hy(up) + m and v[3] >= hy(down) - m and vx(v) <= r[0] + m]
        rights = [v for v in vs if v[1] <= hy(up) + m and v[3] >= hy(down) - m and vx(v) >= r[2] - m]
        if not lefts or not rights:
            return None
        left, right = max(lefts, key=vx), min(rights, key=vx)
        # внутренность — по кромкам линий: сама линия в картинку не попадает и остаётся границей
        return (left[2], up[3], right[0], down[1])

    groups: dict[Rect, list[Rect]] = {}
    rest = []
    for r in regions:
        c = cell(r)
        if c is None or c[2] <= c[0] or c[3] <= c[1] or (c[2] - c[0]) * (c[3] - c[1]) > 0.25 * W * H:
            rest.append(r)
            continue
        groups.setdefault(c, []).append(r)
    return groups, rest


def _regions_to_cells(regions: list[Rect], prep: PreparedScan, words: list[Word], ch: float) -> list[Rect]:
    """Эскиз в ячейке таблицы — картинкой всей ячейки (по чернилам в ней): прямые самого эскиза
    (трубы, стенки) находятся как линии и, оставшись векторными, делили ячейку в Word на части —
    строка таблицы разваливалась и текст её пропадал. Куски одного эскиза — одна картинка."""
    import numpy as np
    groups, rest = _cell_groups(regions, prep, ch)
    if not groups:
        return regions
    gray = np.asarray(prep.img.convert("L")) < 140
    t = max(2, int(prep.dpi / 75))
    out = list(rest)
    for (cx0, cy0, cx1, cy1), rs in groups.items():
        txt = [w for w in words if _text_word(w)
               and cx0 < (w.x0 + w.x1) / 2 < cx1 and cy0 < (w.y0 + w.y1) / 2 < cy1
               and not any(_inside((w.x0 + w.x1) / 2, (w.y0 + w.y1) / 2, [r]) for r in rs)]
        # «ячейка» без линии между графами (в строке таблицы её нет, только в шапке): текст соседней
        # графы слева или справа от эскиза — не часть картинки, граница — по нему
        px0, px1 = min(r[0] for r in rs), max(r[2] for r in rs)
        cx0 = max([cx0] + [w.x1 + t for w in txt if w.x1 <= px0 + t])
        cx1 = min([cx1] + [w.x0 - t for w in txt if w.x0 >= px1 - t])
        area = max(cx1 - cx0, 1) * (cy1 - cy0)
        text = sum((w.x1 - w.x0) * (w.y1 - w.y0) for w in txt if cx0 < (w.x0 + w.x1) / 2 < cx1)
        if cx1 - cx0 < 4 or text > GRAPHIC_CELL_TEXT * area:
            out += rs              # в ячейке и текст: рисунок — только своими кусками
            continue
        ix0, iy0, ix1, iy1 = int(math.ceil(cx0)) + t, int(math.ceil(cy0)) + t, int(cx1) - t, int(cy1) - t
        if ix1 - ix0 < 4 or iy1 - iy0 < 4:
            out += rs
            continue
        sub = gray[iy0:iy1, ix0:ix1]
        ys, xs = np.nonzero(sub)
        if not len(xs):
            out += rs
            continue
        out.append((float(ix0 + xs.min()), float(iy0 + ys.min()), float(ix0 + xs.max() + 1), float(iy0 + ys.max() + 1)))
    return out


FLOAT_MAX_LINES = 6       # подпись поверх одной строки — не выше стольких строк
FLOAT_BESIDE_LINES = 2    # строк текста рядом с рисунком — рисунок «за текстом»


def floating_graphics(prep: PreparedScan, res: OcrResult, graphics: list[Rect], drawing=None) -> list[Rect]:
    """Рисунки поверх строк текста (подпись от руки через строку «Директор … Клечкин В. С.»,
    размашистая виза над «Утверждаю»): картинка в потоке ломала строку — pdf2docx раскидывал её
    слова по странице и лист расползался на два. Такой рисунок — «за текстом» на своём месте.
    Рисунки в ячейках таблиц и тело чертежа остаются на месте."""
    if not graphics:
        return []
    lines = [ln for p in res.paragraphs for ln in p.lines if ln.words]
    heights = [ln.bbox[3] - ln.bbox[1] for ln in lines if any(_text_word(w) for w in ln.words)]
    if not heights:
        return []
    lh = statistics.median(heights)
    _, rest = _cell_groups([g for g in graphics if g != drawing], prep, lh)
    out = []
    for g in rest:
        crossing = beside = 0
        for ln in lines:
            outside = [w for w in ln.words if _text_word(w)
                       and not _inside((w.x0 + w.x1) / 2, (w.y0 + w.y1) / 2, [g])]
            if not outside:
                continue
            x0, y0, x1, y1 = ln.bbox
            dy = min(y1, g[3]) - max(y0, g[1])
            if dy >= 0.3 * (y1 - y0) and min(x1, g[2]) > max(x0, g[0]):
                crossing += 1
            # строка текста рядом с рисунком (слева или справа, на его высоте)
            side = [w for w in outside if sum(c.isalpha() for c in w.text) >= 2
                    and (w.x0 >= g[2] - 2 or w.x1 <= g[0] + 2)]
            if len(side) >= 2:
                sy0, sy1 = min(w.y0 for w in side), max(w.y1 for w in side)
                if min(sy1, g[3]) - max(sy0, g[1]) >= 0.5 * (sy1 - sy0):
                    beside += 1
        # рисунок с текстом сбоку (фото, справа абзац): в потоке pdf2docx ставил его в строку
        # с одной из строк абзаца, а остальные строки — под ним вперемешку
        if crossing >= 2 or (crossing == 1 and g[3] - g[1] <= FLOAT_MAX_LINES * lh) or beside >= FLOAT_BESIDE_LINES:
            out.append(g)
    return out


PICBOX_NEAR_IN = 0.03     # дюйма: линия у края рисунка — не дальше…
PICBOX_EXT_IN = 0.05      # …и выходит за его края не больше чем на столько


def drop_picture_boxes(prep: PreparedScan, pictures: list[Rect]) -> int:
    """Края фото, прижатого к рамке листа («СИЛОТЕРМ»: ведро слева у рамки, справа абзац), — не
    линии таблицы. Три стороны фото — короткие линии ровно по нему, четвёртая — рамка листа: из
    них pdf2docx строил таблицу во весь лист с непрямоугольной «ячейкой» справа от фото, и абзац
    там пропадал. Такие края убираются (у отдельного фото в рамке — четыре своих стороны — нет).
    → число убранных линий."""
    W, H = prep.img.size
    near, ext = PICBOX_NEAR_IN * prep.dpi, PICBOX_EXT_IN * prep.dpi
    drop = set()
    for p in pictures:
        x0, y0, x1, y1 = p
        if (x1 - x0) * (y1 - y0) > 0.3 * W * H:
            continue

        def hside(y):
            at = [r for r in prep.h_rules if abs((r[1] + r[3]) / 2 - y) <= near and r[2] >= x0 and r[0] <= x1]
            return [r for r in at if r[0] >= x0 - ext and r[2] <= x1 + ext], [r for r in at if r[0] < x0 - ext or r[2] > x1 + ext]

        def vside(x):
            at = [r for r in prep.v_rules if abs((r[0] + r[2]) / 2 - x) <= near and r[3] >= y0 and r[1] <= y1]
            return [r for r in at if r[1] >= y0 - ext and r[3] <= y1 + ext], [r for r in at if r[1] < y0 - ext or r[3] > y1 + ext]
        sides = [hside(y0), hside(y1), vside(x0), vside(x1)]
        own = [k for k, (mine, longer) in enumerate(sides) if mine and not longer]
        framed = [k for k, (mine, longer) in enumerate(sides) if longer]
        if len(own) == 3 and len(framed) == 1:
            for k in own:
                drop.update(id(r) for r in sides[k][0])
    if drop:
        prep.h_rules = [r for r in prep.h_rules if id(r) not in drop]
        prep.v_rules = [r for r in prep.v_rules if id(r) not in drop]
    return len(drop)


def _overlay_png(img: Image.Image, rect: Rect) -> bytes | None:
    """Кусок скана с прозрачным фоном: «за текстом» белый фон закрывал бы соседние линии."""
    import numpy as np
    x0, y0, x1, y1 = (int(rect[0]), int(rect[1]), int(math.ceil(rect[2])), int(math.ceil(rect[3])))
    if x1 - x0 < 2 or y1 - y0 < 2:
        return None
    rgb = np.asarray(img.crop((x0, y0, x1, y1)).convert("RGB"), dtype=np.uint8)
    gray = rgb.mean(axis=2)
    alpha = np.clip((235.0 - gray) * 255.0 / 135.0, 0, 255).astype(np.uint8)   # светлее 235 — фон
    out = Image.fromarray(np.dstack([rgb, alpha]), "RGBA")
    buf = io.BytesIO()
    out.save(buf, format="PNG", optimize=True)
    return buf.getvalue()


SKETCH_MAJOR_H = 0.25    # линия строки таблицы — не короче этой доли ширины листа
SKETCH_MAJOR_V = 0.15    # линия столбца — не короче этой доли высоты
SKETCH_MIN_LINES = 3     # столько коротких прямых в ячейке без текста — эскиз (лоток, короб)


def sketch_cells(prep: PreparedScan, res: OcrResult, left: float = 0.0) -> list[Rect]:
    """Эскиз из прямых (кабельный лоток, короб — прямоугольники) в ячейке таблицы: его прямые
    находились как линии таблицы, и pdf2docx строил из них вложенную таблицу — строка разъезжалась,
    подписи «31», «31А» читались мусором. Ячейка основной сетки (длинные линии), где есть короткие
    прямые и нет слов текста, — картинка целиком; её прямые из линий таблицы убираются.
    → прямоугольники-картинки (prep.h_rules / v_rules правятся на месте)."""
    import numpy as np
    W, H = prep.img.size
    major_h = [r for r in prep.h_rules if r[2] - r[0] >= SKETCH_MAJOR_H * W]
    major_v = [r for r in prep.v_rules if r[3] - r[1] >= SKETCH_MAJOR_V * H]
    minor = [("h", r) for r in prep.h_rules if r[2] - r[0] < SKETCH_MAJOR_H * W] + \
            [("v", r) for r in prep.v_rules if r[3] - r[1] < SKETCH_MAJOR_V * H]
    if not major_h or not major_v or len(minor) < SKETCH_MIN_LINES:
        return []
    t = max(2.0, prep.dpi / 75)

    def cell(cx: float, cy: float):
        ups = [r for r in major_h if r[0] - t <= cx <= r[2] + t and (r[1] + r[3]) / 2 <= cy]
        downs = [r for r in major_h if r[0] - t <= cx <= r[2] + t and (r[1] + r[3]) / 2 >= cy]
        lefts = [r for r in major_v if r[1] - t <= cy <= r[3] + t and (r[0] + r[2]) / 2 <= cx]
        rights = [r for r in major_v if r[1] - t <= cy <= r[3] + t and (r[0] + r[2]) / 2 >= cx]
        if not (ups and downs and lefts and rights):
            return None
        up = max(ups, key=lambda r: r[1])
        down = min(downs, key=lambda r: r[1])
        left = max(lefts, key=lambda r: r[0])
        right = min(rights, key=lambda r: r[0])
        return (left[2], up[3], right[0], down[1])

    cells: dict[Rect, list] = {}
    for kind, r in minor:
        c = cell((r[0] + r[2]) / 2, (r[1] + r[3]) / 2)
        # поле подшивки (боковой штамп) — не таблица с эскизами
        if c is not None and c[0] >= left - t and c[2] > c[0] and c[3] > c[1] and (c[2] - c[0]) * (c[3] - c[1]) <= 0.2 * W * H:
            cells.setdefault(c, []).append((kind, r))
    words = [w for p in res.paragraphs for ln in p.lines for w in ln.words]
    gray = None
    out, gone = [], set()
    for (x0, y0, x1, y1), items in cells.items():
        if len(items) < SKETCH_MIN_LINES:
            continue
        inside = [w for w in words if x0 < (w.x0 + w.x1) / 2 < x1 and y0 < (w.y0 + w.y1) / 2 < y1]
        if any(_stamp_word_sure(w, False) and sum(c.isalpha() for c in w.text) >= 3 for w in inside):
            continue           # в ячейке текст: прямые — её внутренняя сетка
        if gray is None:
            gray = np.asarray(prep.img.convert("L")) < 140
        ix0, iy0, ix1, iy1 = int(math.ceil(x0 + t)), int(math.ceil(y0 + t)), int(x1 - t), int(y1 - t)
        if ix1 - ix0 < 4 or iy1 - iy0 < 4:
            continue
        ys, xs = np.nonzero(gray[iy0:iy1, ix0:ix1])
        if not len(xs):
            continue
        out.append((float(ix0 + xs.min()), float(iy0 + ys.min()), float(ix0 + xs.max() + 1), float(iy0 + ys.max() + 1)))
        gone.update(id(r) for _, r in items)
    if gone:
        prep.h_rules = [r for r in prep.h_rules if id(r) not in gone]
        prep.v_rules = [r for r in prep.v_rules if id(r) not in gone]
    return out


def photos_to_cells(prep: PreparedScan, res: OcrResult, graphics: list[Rect]) -> list[Rect]:
    """«Фото» Tesseract (эскизы в таблице он тоже так находит), лежащие в ячейках таблицы или
    перекрывающие её линии, — по ячейкам, вместе с рисунками (_regions_to_cells): кусок фото
    через линию строки убирал эту линию, и строки таблицы в Word сливались."""
    if not res.photos or not prep.h_rules or not prep.v_rules:
        return graphics
    sizes = [ln.x_size for p in res.paragraphs for ln in p.lines if ln.x_size > 0]
    ch = statistics.median(sizes) if sizes else prep.dpi * 0.12
    m = max(2.0, 0.3 * ch)
    hs, vs = _grid_lines(prep, m)
    keep, moved = [], []
    for p in res.photos:
        x0, y0, x1, y1 = p
        ys = sorted({(h[1] + h[3]) / 2 for h in hs if h[0] <= x0 + m and h[2] >= x1 - m
                     and y0 + m < (h[1] + h[3]) / 2 < y1 - m})
        xs = sorted({(v[0] + v[2]) / 2 for v in vs if v[1] <= y0 + m and v[3] >= y1 - m
                     and x0 + m < (v[0] + v[2]) / 2 < x1 - m})
        by, bx = [y0] + ys + [y1], [x0] + xs + [x1]
        pieces = [(bx[a], by[b], bx[a + 1], by[b + 1]) for a in range(len(bx) - 1) for b in range(len(by) - 1)]
        groups, rest = _cell_groups(pieces, prep, ch)
        if not groups:
            keep.append(p)
            continue
        moved += [r for rs in groups.values() for r in rs]
        keep += rest
    if not moved:
        return graphics
    res.photos = keep
    words = [w for p in res.paragraphs for ln in p.lines for w in ln.words]
    return _regions_to_cells(list(graphics) + moved, prep, words, ch)


def _cut_by_rules(r, h_rules, v_rules, ink, ch: float) -> list[list[int]]:
    """Область, через которую проходят линии таблицы, — по ячейкам; остаются куски с чернилами
    рисунка (ink — маска чернил вне слов и линий), подрезанные по этим чернилам."""
    import numpy as np
    x0, y0, x1, y1 = r
    m = 0.3 * ch
    # режут только линии, проходящие область насквозь: граница ячейки; линии самого рисунка
    # (трубы, размерные) начинаются и кончаются внутри него
    xs = sorted({int((a[0] + a[2]) / 2) for a in v_rules
                 if x0 + m < (a[0] + a[2]) / 2 < x1 - m and a[1] <= y0 + m and a[3] >= y1 - m})
    ys = sorted({int((a[1] + a[3]) / 2) for a in h_rules
                 if y0 + m < (a[1] + a[3]) / 2 < y1 - m and a[0] <= x0 + m and a[2] >= x1 - m})
    if not xs and not ys:
        return [r]
    out = []
    bx = [x0] + xs + [x1]
    by = [y0] + ys + [y1]
    for i in range(len(bx) - 1):
        for j in range(len(by) - 1):
            a0, a1, b0, b1 = bx[i], bx[i + 1], by[j], by[j + 1]
            sub = ink[b0:b1, a0:a1]
            if int(sub.sum()) < 0.15 * ch * ch:
                continue
            yy, xx = np.nonzero(sub)
            out.append([a0 + int(xx.min()), b0 + int(yy.min()), a0 + int(xx.max()) + 1, b0 + int(yy.max()) + 1])
    return out


DRAWING_SHARE = 0.30          # рисунки занимают столько тела листа…
DRAWING_TEXT = 0.13           # …и текста не больше этой доли — лист-чертёж
DRAWING_SHARE_SPARSE = 0.15   # или рисунков поменьше, но текста почти нет
DRAWING_TEXT_SPARSE = 0.06
STAMP_MIN_LABELS = 2          # граф штампа («Изм.», «Лист», «Подп.»…) в нижней сетке хотя бы столько


def sheet_layout(prep: PreparedScan, res: OcrResult) -> dict | None:
    """Лист по ГОСТ на скане: рамка (длинные линии у краёв) и основная надпись у её низа (сетка с
    графами «Изм.», «Лист», «Подп.»…). → {"frame", "stamp_top", "body"} в пикселях или None."""
    W, H = prep.img.size
    t = prep.dpi * 0.1
    hs = [r for r in prep.h_rules if r[2] - r[0] >= 0.7 * W]
    vs = [r for r in prep.v_rules if r[3] - r[1] >= 0.6 * H]
    if len(hs) < 2 or not vs:
        return None
    top, bottom = min(hs, key=lambda r: r[1]), max(hs, key=lambda r: r[3])
    if len(vs) >= 2:
        left, right = min(vs, key=lambda r: r[0]), max(vs, key=lambda r: r[2])
    else:
        # одна сторона рамки на скане прервана (растровая подложка, перегиб листа) — её место
        # по концам верхней и нижней линий; вторая сторона должна стоять у их другого конца
        ext0, ext1 = min(top[0], bottom[0]), max(top[2], bottom[2])
        v = vs[0]
        if abs(v[0] - ext0) <= t:
            left, right = v, (ext1 - 2, v[1], ext1, v[3])
        elif abs(v[2] - ext1) <= t:
            left, right = (ext0, v[1], ext0 + 2, v[3]), v
        else:
            return None
    fx0, fy0, fx1, fy1 = left[0], top[1], right[2], bottom[3]
    if fx1 - fx0 < 0.7 * W or fy1 - fy0 < 0.7 * H or fy0 > 0.12 * H or H - fy1 > 0.12 * H:
        return None
    # верх штампа: самая верхняя длинная горизонталь в нижней трети рамки, доходящая до её правого края
    # и от которой к низу рамки идут вертикали граф (таблица над штампом с ним не связана)
    def grid_to_bottom(r: Rect) -> bool:
        y = (r[1] + r[3]) / 2
        return any(abs(v[1] - y) <= 2 * t and v[3] >= fy1 - 2 * t and r[0] + t < (v[0] + v[2]) / 2 < r[2] - t
                   for v in prep.v_rules)
    cands = [r for r in prep.h_rules if (r[1] + r[3]) / 2 >= fy0 + 0.6 * (fy1 - fy0) and r[3] < fy1 - t
             and r[2] >= fx1 - t and r[2] - r[0] >= 0.4 * (fx1 - fx0) and grid_to_bottom(r)]
    if not cands:
        return None
    stamp_top = min((r[1] + r[3]) / 2 for r in cands)
    labels = 0
    for p in res.paragraphs:
        for ln in p.lines:
            if (ln.bbox[1] + ln.bbox[3]) / 2 > stamp_top:
                labels += sum(1 for w in snap_stamp_words(ln.words) if w.text in STAMP_LABELS)
    # графы бокового штампа у низа рамки, прочитанные вторым (вертикальным) проходом: их буквы
    # из горизонтального текста уже убраны, а графы основной надписи на чертеже часто нечитаемы
    labels += sum(1 for v in getattr(res, "vertical", ()) or ()
                  if (v.y0 + v.y1) / 2 > stamp_top and v.x1 <= fx0 + 2 * t and snap_label(v.text, SIDE_LABELS, 0.75))
    if labels < STAMP_MIN_LABELS:
        return None
    # тело — по внутренним кромкам линий рамки и верха штампа: сами линии остаются векторными
    # (по ним штамп и рамка уходят в колонтитулы), картинкой — только то, что между ними
    m = max(2.0, prep.dpi / 100)
    stamp_line = min(cands, key=lambda r: (r[1] + r[3]) / 2)
    return {"frame": (fx0, fy0, fx1, fy1), "stamp_top": stamp_top,
            "axes": ((left[0] + left[2]) / 2, (top[1] + top[3]) / 2, (right[0] + right[2]) / 2, (bottom[1] + bottom[3]) / 2),
            "stamp_inner": (left[2] + m, stamp_line[3] + m, right[0] - m, bottom[1] - m),
            "body": (left[2] + m, top[3] + m, right[0] - m, stamp_line[1] - m)}


STAMP_TEXT_CONF = 80          # уверенно прочитанное слово штампа — текстом
STAMP_WORD_CONF = 30          # русское слово (фамилия, наименование) — текстом и при меньшей уверенности…
STAMP_WORD_CONF_CAD = 60      # …на листе-чертеже (шрифт САПР Tesseract читает хуже) — построже
STAMP_TEXT_CONF_CAD = 85
STAMP_JUNK_CONF = 20
STAMP_NUMBER_CONF = 70
STAMP_WHOLE_SHARE = 0.5       # столько граф штампа САПР картинками — весь штамп одной картинкой
STAMP_IMAGE_SHARE = 0.5       # в графе столько «мусора» (по буквам) — вся графа картинкой


def _plain_case(letters: str) -> bool:
    return letters.islower() or letters.isupper() or (letters[0].isupper() and letters[1:].islower())


def _stamp_word_sure(w: Word, cad: bool) -> bool:
    """Слово штампа прочитано верно: название графы, высокая уверенность, русское слово обычного
    написания или число/дата. Иначе («doxum», «ПРУбНЫХ», «АлЛечкии») — это картинка."""
    t = w.text.strip()
    if cad:
        # шрифт САПР: верим только почти безошибочному чтению русских слов и чисел
        letters = "".join(c for c in t if c.isalpha())
        return w.conf >= STAMP_TEXT_CONF_CAD and (not letters or all(_is_cyr(c) for c in letters))
    if t in STAMP_LABELS or w.conf >= STAMP_TEXT_CONF:
        return True
    letters = "".join(c for c in t if c.isalpha())
    if letters and len(letters) >= 3 and all(_is_cyr(c) for c in letters) and _plain_case(letters):
        return w.conf >= (STAMP_WORD_CONF_CAD if cad else STAMP_WORD_CONF)
    return False


def cells_job(prep: PreparedScan, boxes: list[Rect]):
    """Графы штампа — каждая отдельной строкой одной картинки (для одного вызова Tesseract, psm 6).
    → (картинка, строки [(графа, верх, кусок)])."""
    gap = int(prep.dpi * 0.15)
    crops = [(b, prep.clean.crop(tuple(int(v) for v in b))) for b in boxes]
    width = max(c.width for _, c in crops) + 2 * gap
    rows, y = [], gap
    for b, c in crops:
        rows.append((b, y, c))
        y += c.height + gap
    sheet = Image.new("L", (width, y), 255)
    for _, top, c in rows:
        sheet.paste(c, (gap, top))
    return sheet, rows


def cells_from_hocr(prep: PreparedScan, rows: list, hocr) -> list[list[Word]]:
    """Слова каждой графы cells_job (в координатах листа)."""
    gap = int(prep.dpi * 0.15)
    words = [w for p in parse_hocr(hocr).paragraphs for ln in p.lines for w in ln.words] if hocr else []
    out = []
    for b, top, c in rows:
        dx, dy = int(b[0]) - gap, int(b[1]) - top
        out.append([Word(w.text, w.x0 + dx, w.y0 + dy, w.x1 + dx, w.y1 + dy, w.conf) for w in words
                    if top - gap / 2 <= (w.y0 + w.y1) / 2 <= top + c.height + gap / 2])
    return out


def read_cells(prep: PreparedScan, boxes: list[Rect], lang: str) -> list[list[Word]]:
    """Графы штампа заново, каждая отдельной строкой: на всём листе Tesseract склеивает номер
    листа «13» со строкой крупного обозначения рядом и теряет «1». Все графы — одной картинкой,
    за один вызов. → слова каждой графы (в координатах листа)."""
    sheet, rows = cells_job(prep, boxes)
    hocr = _run_tesseract(_png(sheet), ["-l", lang, "--dpi", str(int(prep.dpi)), "--psm", "6", "hocr"])
    return cells_from_hocr(prep, rows, hocr)


# --------------------------------------------------------------------------- перечитывание кусков

REREAD_TALL = 1.5        # «слово» выше стольких обычных строк — склейка двух строк соседних граф
REREAD_MIN_TALL = 1      # таких «слов» в куске не меньше
REREAD_CONF = 70         # новое чтение куска принимается: уверенность слов не ниже…
REREAD_GAIN = 2          # …и уверенных слов на столько больше, чем было
REREAD_MAX_SHARE = 0.25  # кусок больше такой доли листа — это чертёж, не текст графы


def _sure_letters(w: Word) -> bool:
    return _text_word(w) and w.conf >= REREAD_CONF and sum(c.isalpha() for c in w.text) >= 3


def reread_boxes(prep: PreparedScan, res: OcrResult) -> list[Rect]:
    """Куски текста, которые Tesseract прочитал мусором, склеив строки соседних граф таблицы
    (в строке таблицы нет линий между графами, а строки граф стоят вразбежку): «aa bene рой»
    высотой в две строки вместо «ходка трубных / проводок через». Такой кусок — графа целиком
    (столбик слов над и под «мусором») — читается заново отдельно (read_reread): psm 6 на одной
    графе строки не путает. → прямоугольники кусков, px."""
    words = [w for p in res.paragraphs for ln in p.lines for w in ln.words]
    hs = [w.y1 - w.y0 for w in words if _sure_letters(w)]
    if len(hs) < 10:
        return []
    lh = statistics.median(hs)
    W, H = prep.img.size
    tall = [w for w in words if (w.y1 - w.y0) > REREAD_TALL * lh and (w.y1 - w.y0) <= VERT_WORD_RATIO * (w.x1 - w.x0)
            and (w.conf < 60 or not _text_word(w)) and any(c.isalnum() for c in w.text)]
    boxes: list[list[float]] = []
    for w in sorted(tall, key=lambda w: (w.y0, w.x0)):
        for b in boxes:
            if w.x0 <= b[2] + lh and b[0] <= w.x1 + lh and w.y0 <= b[3] + lh and b[1] <= w.y1 + lh:
                b[0], b[1], b[2], b[3] = min(b[0], w.x0), min(b[1], w.y0), max(b[2], w.x1), max(b[3], w.y1)
                b[4] += 1
                break
        else:
            boxes.append([w.x0, w.y0, w.x1, w.y1, 1])
    # строки листа — кусками по графам (по линиям таблицы и «столбцовым» промежуткам)
    segs = []
    for p in res.paragraphs:
        for ln in p.lines:
            ws = sorted(ln.words, key=lambda w: w.x0)
            for ph in (_phrases(ws, lh, prep.v_rules) if ws else []):
                if all((w.y1 - w.y0) <= 3 * lh for w in ph):
                    segs.append((min(w.x0 for w in ph), min(w.y0 for w in ph), max(w.x1 for w in ph), max(w.y1 for w in ph)))
    out = []
    for b in boxes:
        if b[4] < REREAD_MIN_TALL:
            continue
        # графа над и под «мусором»: куски строк того же столбика, строка за строкой (не через линии)
        x0, y0, x1, y1 = b[:4]
        grown = True
        while grown:
            grown = False
            for g in segs:
                if g[0] >= x0 and g[2] <= x1 and g[1] >= y0 and g[3] <= y1:
                    continue
                if g[0] >= x1 or g[2] <= x0 or g[3] < y0 - 1.2 * lh or g[1] > y1 + 1.2 * lh:
                    continue
                if any(min(x1, g[2]) <= (r[0] + r[2]) / 2 <= max(x0, g[0]) and r[1] <= max(y0, g[1]) and r[3] >= min(y1, g[3])
                       for r in prep.v_rules):
                    continue
                if any(r[0] <= max(x0, g[0]) and r[2] >= min(x1, g[2])
                       and min(y1, g[3]) <= (r[1] + r[3]) / 2 <= max(y0, g[1]) for r in prep.h_rules):
                    continue
                x0, y0, x1, y1 = min(x0, g[0]), min(y0, g[1]), max(x1, g[2]), max(y1, g[3])
                grown = True
        m = 0.25 * lh
        box = (max(0.0, x0 - m), max(0.0, y0 - m), min(float(W), x1 + m), min(float(H), y1 + m))
        for k, o in enumerate(out):          # два «мусорных» слова одной графы — один кусок
            if box[0] < o[2] and o[0] < box[2] and box[1] < o[3] and o[1] < box[3]:
                out[k] = box = (min(o[0], box[0]), min(o[1], box[1]), max(o[2], box[2]), max(o[3], box[3]))
                break
        else:
            out.append(box)
    return [b for b in out if (b[2] - b[0]) * (b[3] - b[1]) <= REREAD_MAX_SHARE * W * H]


def reread_from_hocr(prep: PreparedScan, rows: list, hocr) -> list[list[Line]]:
    """Строки каждого куска cells_job (в координатах листа)."""
    gap = int(prep.dpi * 0.15)
    got = parse_hocr(hocr) if hocr else OcrResult([], [])
    out = []
    for b, top, c in rows:
        dx, dy = int(b[0]) - gap, int(b[1]) - top
        lines = []
        for p in got.paragraphs:
            for ln in p.lines:
                if top - gap / 2 <= (ln.bbox[1] + ln.bbox[3]) / 2 <= top + c.height + gap / 2:
                    lines.append(Line((ln.bbox[0] + dx, ln.bbox[1] + dy, ln.bbox[2] + dx, ln.bbox[3] + dy),
                                      ln.baseline + dy, ln.x_size,
                                      [Word(w.text, w.x0 + dx, w.y0 + dy, w.x1 + dx, w.y1 + dy, w.conf) for w in ln.words]))
        out.append(lines)
    return out


def read_reread(prep: PreparedScan, boxes: list[Rect], lang: str) -> list[list[Line]]:
    sheet, rows = cells_job(prep, boxes)
    hocr = _run_tesseract(_png(sheet), ["-l", lang, "--dpi", str(int(prep.dpi)), "--psm", "6", "hocr"])
    return reread_from_hocr(prep, rows, hocr)


def apply_reread(res: OcrResult, boxes: list[Rect], lines: list[list[Line]]) -> int:
    """Заменяет слова кусков reread_boxes новым чтением, если оно заметно лучше. → число кусков."""
    hs = [w.y1 - w.y0 for p in res.paragraphs for ln in p.lines for w in ln.words if _sure_letters(w)]
    lh = statistics.median(hs) if hs else None
    done = 0
    for box, new_lines in zip(boxes, lines):
        new = [w for ln in new_lines for w in ln.words]
        if not new or lh is None:
            continue

        def mine(w: Word) -> bool:
            return box[0] <= (w.x0 + w.x1) / 2 <= box[2] and box[1] <= (w.y0 + w.y1) / 2 <= box[3]
        old = [w for p in res.paragraphs for ln in p.lines for w in ln.words if mine(w)]
        conf = sum(w.conf * len(w.text) for w in new) / max(1, sum(len(w.text) for w in new))
        sure_new, sure_old = sum(map(_sure_letters, new)), sum(map(_sure_letters, old))
        junk_new = sum(1 for w in new if not _text_word(w) and any(c.isalnum() for c in w.text))
        junk_old = sum(1 for w in old if not _text_word(w) and any(c.isalnum() for c in w.text))
        better = sure_new >= sure_old + REREAD_GAIN or (sure_new >= sure_old and junk_new < junk_old)
        if conf < REREAD_CONF or any((w.y1 - w.y0) > REREAD_TALL * lh for w in new if len(w.text) > 1) or not better:
            continue
        first = None
        for k, p in enumerate(res.paragraphs):
            for ln in p.lines:
                kept = [w for w in ln.words if not mine(w)]
                if len(kept) != len(ln.words):
                    first = k if first is None else first
                    ln.words = kept
            p.lines = [ln for ln in p.lines if ln.words]
        res.paragraphs.insert(first if first is not None else len(res.paragraphs),
                              Paragraph(sorted(new_lines, key=lambda ln: ln.bbox[1])))
        res.paragraphs = [p for p in res.paragraphs if p.lines]
        done += 1
    return done


_NUMBER = re.compile(r"[\d.,/\-]+")


def margin_scribbles(res: OcrResult, sheet: dict) -> list[Rect]:
    """Поле подшивки левее рамки — боковой штамп: подписи граф там вертикальные (read_vertical),
    а «горизонтальные слова» — это номер подлинника и даты от руки, прочитанные как «POG»: такие
    слова — кусками скана, а не крупным текстом-мусором в колонтитуле."""
    fx0 = sheet["frame"][0]
    out, drop = [], set()
    for p in res.paragraphs:
        for ln in p.lines:
            for w in ln.words:
                if (w.x0 + w.x1) / 2 < fx0 and not _stamp_word_sure(w, False):
                    drop.add(id(w))
                    if any(c.isalnum() for c in w.text):
                        out.append((w.x0, w.y0, min(w.x1, fx0 - 1), w.y1))
    if drop:
        for p in res.paragraphs:
            for ln in p.lines:
                ln.words = [w for w in ln.words if id(w) not in drop]
            p.lines = [ln for ln in p.lines if ln.words]
        res.paragraphs = [p for p in res.paragraphs if p.lines]
    return [r for r in out if r[2] - r[0] >= 3 and r[3] - r[1] >= 3]


def _stamp_cell_fn(prep: PreparedScan, sheet: dict):
    """Графа основной надписи по точке: ближайшие линии слева, справа, сверху и снизу (края зоны
    штампа — если линий нет). → (функция, зона штампа)."""
    fx0, _fy0, fx1, _fy1 = sheet["frame"]
    zone = (fx0, sheet["stamp_top"], fx1, float(prep.img.size[1]))
    hs = [(r[0], (r[1] + r[3]) / 2, r[2]) for r in prep.h_rules]
    vs = [((r[0] + r[2]) / 2, r[1], r[3]) for r in prep.v_rules]

    def cell(cx: float, cy: float) -> Rect:
        left = max([x for x, a, b in vs if a - 2 <= cy <= b + 2 and x <= cx], default=zone[0])
        right = min([x for x, a, b in vs if a - 2 <= cy <= b + 2 and x >= cx], default=zone[2])
        up = max([y for a, y, b in hs if a - 2 <= cx <= b + 2 and y <= cy], default=zone[1])
        down = min([y for a, y, b in hs if a - 2 <= cx <= b + 2 and y >= cy], default=zone[3])
        return (left, up, right, down)
    return cell, zone


def _number_cell(c: Rect, words: list[Word], t: float) -> bool:
    """Графа с одним коротким числом (лист, листов) — её стоит перечитать отдельно."""
    return (bool(words) and all(_NUMBER.fullmatch(w.text) for w in words)
            and sum(len(w.text) for w in words) <= 4 and c[2] - c[0] > 4 * t and c[3] - c[1] > 4 * t)


def stamp_number_boxes(prep: PreparedScan, res: OcrResult) -> list[Rect]:
    """Графы штампа с номерами — заранее, до сборки листа (браузер: их распознаёт Tesseract.js
    вместе с повёрнутыми надписями, ответы по тем же графам берёт stamp_images)."""
    sheet = sheet_layout(prep, res)
    if sheet is None:
        return []
    cell, _zone = _stamp_cell_fn(prep, sheet)
    fx0, _fy0, fx1, _fy1 = sheet["frame"]
    t = max(2, int(prep.dpi / 75))
    cells: dict[Rect, list] = {}
    for p in res.paragraphs:
        for ln in p.lines:
            if (ln.bbox[1] + ln.bbox[3]) / 2 <= sheet["stamp_top"] or not fx0 <= (ln.bbox[0] + ln.bbox[2]) / 2 <= fx1:
                continue
            for w in ln.words:
                cells.setdefault(cell((w.x0 + w.x1) / 2, (w.y0 + w.y1) / 2), []).append(w)
    return [(c[0] + t, c[1] + t, c[2] - t, c[3] - t) for c, ws in cells.items() if _number_cell(c, ws, t)]


def stamp_images(res: OcrResult, prep: PreparedScan, sheet: dict, cad: bool,
                 graphics: list[Rect] = (), reader=None) -> list[Rect]:
    """Основная надпись листа: что Tesseract прочёл неуверенно (шрифт САПР, подписи, даты от руки),
    остаётся куском скана — в графе, где такого большинство, картинкой вся графа, иначе только
    неуверенные слова; названия граф приводятся к своим (snap_stamp_words). → прямоугольники-картинки."""
    import numpy as np
    fx0, fy0, fx1, fy1 = sheet["frame"]
    top = sheet["stamp_top"]
    cell, zone = _stamp_cell_fn(prep, sheet)
    cells: dict[Rect, list] = {}
    # рисунки в штампе (подписи, даты от руки) — картинкой всей графы, в которую попали: кусок,
    # задевший соседнюю графу, лёг бы на её линию и линия пропала бы из таблицы
    whole = set()
    for g in graphics:
        if not (zone[0] <= (g[0] + g[2]) / 2 <= zone[2] and (g[1] + g[3]) / 2 > top):
            continue
        step = max(4.0, prep.dpi / 30)
        # только часть рисунка в зоне штампа: рисунок, заходящий в штамп сверху, иначе давал
        # «графы» над штампом — куски чертежа вместе с текстом над ним уходили в картинки
        y = max(g[1], top + 1) + step / 2
        while y < g[3]:
            x = max(g[0], zone[0]) + step / 2
            while x < min(g[2], zone[2]):
                c = cell(x, y)
                if c[1] >= top - 2:
                    whole.add(c)
                x += step
            y += step
    for c in whole:
        cells.setdefault(c, [])
    for p in res.paragraphs:
        for ln in p.lines:
            cy = (ln.bbox[1] + ln.bbox[3]) / 2
            if cy <= top or not fx0 <= (ln.bbox[0] + ln.bbox[2]) / 2 <= fx1:
                continue
            if not cad:
                # названия граф по похожести — только для обычного шрифта: прочитанное из шрифта
                # САПР слишком далеко от верного («Икомтр» стало бы «Т.контр.» вместо «Н.контр.»)
                ln.words = snap_stamp_words(ln.words)
            for w in ln.words:
                c = cell((w.x0 + w.x1) / 2, (w.y0 + w.y1) / 2)
                cells.setdefault(c, []).append((ln, w, _stamp_word_sure(w, cad)))
    if not cells:
        return []
    t = max(2, int(prep.dpi / 75))      # отступ от линий графы
    if reader is not None:
        # номера (лист, листов) — перечитать по графе: короткое число рядом с крупной надписью
        nums = [c for c, items in cells.items() if _number_cell(c, [w for _, w, _ in items], t)]
        try:
            got = reader([(c[0] + t, c[1] + t, c[2] - t, c[3] - t) for c in nums]) if nums else []
        except Exception:
            log.debug("stamp numbers not re-read", exc_info=True)
            got = []
        for c, new in zip(nums, got):
            text = "".join(w.text for w in new)
            if not new or not _NUMBER.fullmatch(text) or min(w.conf for w in new) < STAMP_NUMBER_CONF:
                continue
            old = cells[c]
            if text == "".join(w.text for _, w, _ in old):
                continue
            ln = old[0][0]
            word = Word(text, min(w.x0 for w in new), min(w.y0 for w in new), max(w.x1 for w in new),
                        max(w.y1 for w in new), min(w.conf for w in new))
            gone = {id(w) for _, w, _ in old}
            for p in res.paragraphs:
                for line in p.lines:
                    line.words = [w for w in line.words if id(w) not in gone]
            ln.words = sorted(ln.words + [word], key=lambda w: w.x0)
            cells[c] = [(ln, word, _stamp_word_sure(word, cad))]
        for p in res.paragraphs:
            p.lines = [line for line in p.lines if line.words]
        res.paragraphs = [p for p in res.paragraphs if p.lines]
    dark = np.asarray(prep.clean) < 140
    out, drop = [], set()
    whole_stamp = None
    if cad:
        # шрифт САПР: если картинкой выходит большинство граф, штамп — одной картинкой (таблица из
        # десятков граф-картинок в Word разъезжается), рамка и линия над штампом — линиями
        inner = sheet["stamp_inner"]
        own = [c for c in cells if c[1] < inner[3]]
        bad_cells = [c for c in own if c in whole or any(not ok for _, _, ok in cells[c])]
        if own and len(bad_cells) >= STAMP_WHOLE_SHARE * len(own):
            whole_stamp = inner
            out.append(inner)
    for (cx0, cy0, cx1, cy1), items in cells.items():
        if whole_stamp is not None and cy0 < whole_stamp[3]:
            drop.update(id(w) for _, w, _ in items)
            continue
        bad = sum(len(w.text) for _, w, ok in items if not ok)
        total = sum(len(w.text) for _, w, _ in items) or 1
        ix0, iy0, ix1, iy1 = int(cx0) + t, int(cy0) + t, int(cx1) - t, int(cy1) - t
        in_whole = (cx0, cy0, cx1, cy1) in whole
        if (bad == 0 and not in_whole) or ix1 - ix0 < 4 or iy1 - iy0 < 4:
            continue
        # явный мусор («—оо0» вместо «ООО») — тоже вся графа картинкой: текст и картинка в одной
        # строке графы в Word наезжают друг на друга
        junk = any(not ok and w.conf < STAMP_JUNK_CONF and sum(c.isalnum() for c in w.text) >= 3
                   for _, w, ok in items)
        if in_whole or junk or bad >= (STAMP_IMAGE_SHARE if not cad else 1e-9) * total:
            sub = dark[iy0:iy1, ix0:ix1]
            ys, xs = np.nonzero(sub)
            if len(xs):
                pad = t
                out.append((max(ix0, ix0 + int(xs.min()) - pad), max(iy0, iy0 + int(ys.min()) - pad),
                            min(ix1, ix0 + int(xs.max()) + 1 + pad), min(iy1, iy0 + int(ys.max()) + 1 + pad)))
            drop.update(id(w) for _, w, _ in items)
            continue
        # графа в основном прочитана: неуверенные слова остаются текстом, без букв и цифр — долой
        drop.update(id(w) for _, w, ok in items if not ok and not any(c.isalnum() for c in w.text))
    for p in res.paragraphs:
        for ln in p.lines:
            ln.words = [w for w in ln.words if id(w) not in drop]
        p.lines = [ln for ln in p.lines if ln.words]
    res.paragraphs = [p for p in res.paragraphs if p.lines]
    keep = [g for g in graphics if not (zone[0] <= (g[0] + g[2]) / 2 <= zone[2] and (g[1] + g[3]) / 2 > top)]
    return keep + [r for r in out if r[2] - r[0] >= 3 and r[3] - r[1] >= 3]


GARBLED_MEDIAN_CONF = 75      # лист в чертёжном шрифте САПР: медиана уверенности слов тела ниже…
GARBLED_SURE_SHARE = 0.55     # …и верно похожих на слова меньше этой доли — Tesseract его не читает
GARBLED_PAGE_GRAPHICS = 0.25  # лист без штампа: рисунки занимают столько — и текст «мусор» → картинкой


def body_garbled(sheet: dict, res: OcrResult) -> bool:
    """Тело листа прочитано «мусором» («600C-CL-60-U» вместо «ТМ14-29-12-2009», «X6» вместо «ПСП6х6»):
    чертёжный шрифт САПР. Такой лист честнее перенести картинкой (как чертёж), чем текстом-абракадаброй.
    На текстовых листах и в таблицах медиана уверенности 92–96, доля «верных» слов — от 0,9."""
    b = sheet["body"]
    ws = [w for p in res.paragraphs for ln in p.lines for w in ln.words
          if b[0] < (w.x0 + w.x1) / 2 < b[2] and b[1] < (w.y0 + w.y1) / 2 < b[3]
          and sum(c.isalnum() for c in w.text) >= 2]
    if len(ws) < 10:
        return False
    sure = sum(_stamp_word_sure(w, False) for w in ws) / len(ws)
    return statistics.median(w.conf for w in ws) < GARBLED_MEDIAN_CONF and sure < GARBLED_SURE_SHARE


def is_drawing_sheet(sheet: dict, graphics: list[Rect], res: OcrResult) -> bool:
    """Тело листа — чертёж: рисунки занимают его заметную часть, а текста (примечаний) мало;
    таблица с эскизами в графе остаётся таблицей — текста в её ячейках больше."""
    x0, y0, x1, y1 = sheet["body"]
    body = max((x1 - x0) * (y1 - y0), 1.0)

    def covered(rects) -> float:
        return sum(max(0.0, min(r[2], x1) - max(r[0], x0)) * max(0.0, min(r[3], y1) - max(r[1], y0))
                   for r in rects) / body
    g = covered(graphics)
    t = covered([(w.x0, w.y0, w.x1, w.y1) for p in res.paragraphs for ln in p.lines for w in ln.words
                 if _text_word(w)])
    return (g >= DRAWING_SHARE and t <= DRAWING_TEXT) or (g >= DRAWING_SHARE_SPARSE and t <= DRAWING_TEXT_SPARSE)


NOTES_MIN_LINES = 3        # примечания под чертежом — не меньше стольких строк текста подряд
NOTES_LINE_WORDS = 3       # строка текста — столько уверенно прочитанных слов
NOTES_UPPER_MIN = 0.25     # чертёж над примечаниями — не ниже такой доли тела листа…
NOTES_UPPER_GRAPHICS = 0.35  # …рисунки занимают его не меньше этой доли…
NOTES_UPPER_TEXT = 0.10    # …а текста в нём не больше этой


def drawing_over_notes(sheet: dict, graphics: list[Rect], res: OcrResult) -> Rect | None:
    """Лист-чертёж с примечаниями под ним («1. Размеры А и А1 — расчётные…»): тело не целиком
    чертёж (текста много), но и не текст — подписи на чертеже («А-А», «Опорные конструкции»,
    перевёрнутое обозначение) Tesseract читает мусором, а куски рисунка разносили примечания
    по двум колонкам. Чертёж над примечаниями — одной картинкой. → его прямоугольник или None."""
    x0, y0, x1, y1 = sheet["body"]
    bh = y1 - y0
    lines = [ln for p in res.paragraphs for ln in p.lines
             if x0 < (ln.bbox[0] + ln.bbox[2]) / 2 < x1 and y0 < (ln.bbox[1] + ln.bbox[3]) / 2 < y1]
    text = sorted((ln for ln in lines if sum(1 for w in ln.words if _sure_letters(w) and w.conf >= 80) >= NOTES_LINE_WORDS),
                  key=lambda ln: ln.bbox[1])
    if len(text) < NOTES_MIN_LINES:
        return None
    lh = statistics.median(ln.bbox[3] - ln.bbox[1] for ln in text)
    # примечания — нижняя группа строк подряд (промежутки не больше полутора строк)
    top = text[-1].bbox[1]
    run = 1
    for a, b in zip(reversed(text[:-1]), reversed(text[1:])):
        if b.bbox[1] - a.bbox[3] > 1.5 * lh:
            break
        top = a.bbox[1]
        run += 1
    if run < NOTES_MIN_LINES:
        return None
    upper = (x0, y0, x1, top - 0.5 * lh)
    ua = max((upper[2] - upper[0]) * (upper[3] - upper[1]), 1.0)
    if upper[3] - upper[1] < NOTES_UPPER_MIN * bh:
        return None

    def covered(rects) -> float:
        return sum(max(0.0, min(r[2], upper[2]) - max(r[0], upper[0])) * max(0.0, min(r[3], upper[3]) - max(r[1], upper[1]))
                   for r in rects) / ua
    g = covered(graphics)
    t = covered([(w.x0, w.y0, w.x1, w.y1) for ln in lines for w in ln.words if _text_word(w)])
    if g < NOTES_UPPER_GRAPHICS or t > NOTES_UPPER_TEXT:
        return None
    return upper


def add_cell_dashes(res: OcrResult, prep: PreparedScan) -> int:
    """Прочерки «-» в пустых ячейках таблиц: Tesseract на всей странице такие одиночные штрихи
    не выдаёт, а в таблице это «нет значения» (ГПЗУ: строка «- | - | -»)."""
    import cv2
    import numpy as np
    if not prep.h_rules or not prep.v_rules:
        return 0
    dpi = prep.dpi
    tables = _grid_boxes(prep.h_rules, prep.v_rules, max(4, dpi / 37))
    if not tables:
        return 0
    words = [w for p in res.paragraphs for ln in p.lines for w in ln.words]
    sizes = [ln.x_size for p in res.paragraphs for ln in p.lines if ln.x_size > 0]
    x_size = statistics.median(sizes) if sizes else dpi * 10 / 72 * X_SIZE_TO_PT
    dark = (np.asarray(prep.clean) < 140).astype(np.uint8)
    n, _, stats, _ = cv2.connectedComponentsWithStats(dark, connectivity=8)
    added = 0
    for k in range(1, n):
        x, y, w, h, area = (int(v) for v in stats[k])
        if not (dpi * 0.025 <= w <= dpi * 0.15 and h <= dpi * 0.025 and w >= 2.5 * h and area >= 0.6 * w * h):
            continue
        cx, cy = x + w / 2, y + h / 2
        if not any(t[0] < cx < t[2] and t[1] < cy < t[3] for t in tables):
            continue
        if any(wd.x0 - 2 <= cx <= wd.x1 + 2 and wd.y0 - 2 <= cy <= wd.y1 + 2 for wd in words):
            continue
        near = dpi * 0.045
        if any(r[0] - 2 <= cx <= r[2] + 2 and abs((r[1] + r[3]) / 2 - cy) < near for r in prep.h_rules) \
                or any(t[0] < cx < t[2] and min(abs(cy - t[1]), abs(cy - t[3])) < near for t in tables):
            continue                      # огрызок стёртой линии таблицы у самой границы ячейки
        em = x_size / X_SIZE_TO_PT
        word = Word("-", float(x), cy - 0.3 * em, float(x + w), cy + 0.1 * em, 90.0)
        line = Line((word.x0, word.y0, word.x1, word.y1), cy + 0.25 * em, x_size, [word])
        res.paragraphs.append(Paragraph([line]))
        added += 1
    return added


COMB_CHARS = "0123456789АБВГДЕЖЗИКЛМНОПРСТУФХЦЧШЩЭЮЯ"
_COMB_DIGITS = str.maketrans({"О": "0", "о": "0", "З": "3", "з": "3", "Б": "6", "Ч": "4"})


def _comb_clean(text: str) -> str:
    text = re.sub(r"[^0-9A-ZА-ЯЁ]", "", text.upper())
    if any(c.isdigit() for c in text) or (text and set(text) <= set("ОЗ")):
        text = text.translate(_COMB_DIGITS)
    return text


def _comb_cells(rect: Rect) -> int | None:
    ratio = (rect[2] - rect[0]) / max(rect[3] - rect[1], 1)
    return round(ratio) if abs(ratio - round(ratio)) <= 0.3 else None


def read_combs(prep: PreparedScan, lang: str) -> dict[Rect, list[str]]:
    """Каждая группа клеток («[5][9]», «[2][0][2][6]») читается отдельно, как одно слово, —
    несколькими способами (слово/строка, 1× и 2×); выбор — в put_combs голосованием вместе с общим
    проходом.

    Знаки в клетках стоят вразрядку, и на снимке Tesseract по всей странице читал их со стенками и
    разрывами («[519]», «92/904)»), а на скане общий проход бывает верен, а отдельное чтение
    ошибается («00» → «60»). Только с локальным Tesseract (в браузере группы читает общий проход)."""
    out: dict[Rect, list[str]] = {}
    for rect in prep.combs:
        x0, y0, x1, y1 = rect
        inset = max(3, int((y1 - y0) * 0.08))
        crop = prep.clean.crop((int(x0) + inset, int(y0) + inset, int(x1) - inset, int(y1) - inset))
        bw = crop.point(lambda v: 0 if v < 170 else 255)
        found = []
        for psm, scale in (("8", 1), ("8", 2), ("7", 1), ("7", 2)):
            im = bw.resize((bw.width * scale, bw.height * scale), Image.LANCZOS) if scale > 1 else bw
            pad = Image.new("L", (im.width + 40, im.height + 40), 255)
            pad.paste(im, (20, 20))
            try:
                raw = _run_tesseract(_png(pad), ["-l", lang, "--dpi", str(int(prep.dpi * scale)), "--psm", psm,
                                                 "-c", f"tessedit_char_whitelist={COMB_CHARS}"])
            except Exception:
                continue
            found.append(_comb_clean(raw.decode("utf-8", "ignore")))
        out[rect] = found
    return out


COMB_PRIMARY = 3          # общий проход и чтение «словом» (1× и 2×); «строкой» — запасное:
                          # оно чаще путает последнюю цифру («0076» → «0070»)


def vote_comb(rect: Rect, candidates: list[str]) -> str | None:
    """Чтение группы: самое частое из прочтений с числом знаков, равным числу клеток (при равенстве —
    раньше в списке: общий проход, затем «слово 1×»); прочтения «строкой» — только если среди
    основных подходящих нет."""
    cells = _comb_cells(rect)

    def fits(c: str) -> bool:
        return bool(c) and (cells is None or len(c) == cells)

    for group in (candidates[:COMB_PRIMARY], candidates):
        good = [c for c in group if fits(c)]
        if good:
            return max(good, key=lambda c: (good.count(c), -good.index(c)))
    rest = [c for c in candidates if c]
    return rest[0] if rest else None


def comb_dashes(prep: PreparedScan) -> list[Rect]:
    """Чёрточки между группами клеток («РФ - 59 - 2»): короткий тёмный штрих посередине промежутка."""
    import numpy as np
    arr = np.asarray(prep.clean)
    out = []
    rows: list[list[Rect]] = []
    for r in sorted(prep.combs, key=lambda r: r[0]):
        for row in rows:
            if abs((row[-1][1] + row[-1][3]) / 2 - (r[1] + r[3]) / 2) < 0.4 * (r[3] - r[1]):
                row.append(r)
                break
        else:
            rows.append([r])
    for row in rows:
        for a, b in zip(row, row[1:]):
            gx0, gx1 = int(a[2]) + 2, int(b[0]) - 2
            if gx1 - gx0 < 4 or gx1 - gx0 > 3 * (a[3] - a[1]):
                continue
            gy0, gy1 = int(max(a[1], b[1])), int(min(a[3], b[3]))
            dark = arr[gy0:gy1, gx0:gx1] < 170
            ys, xs = np.nonzero(dark)
            if len(xs) < 4:
                continue
            w, hgt = xs.max() - xs.min() + 1, ys.max() - ys.min() + 1
            if w >= 1.5 * hgt and hgt <= 0.25 * (gy1 - gy0):
                out.append((gx0 + xs.min(), gy0 + ys.min(), gx0 + xs.max() + 1, gy0 + ys.max() + 1))
    return out


def put_combs(res: OcrResult, combs: dict[Rect, list[str] | str]) -> None:
    """Слова, распознанные внутри групп клеток, заменяются прочитанными по группам (голосование
    отдельных прочтений и общего прохода); «-» между группами — как есть."""
    if not combs:
        return

    def within(w: Word, r: Rect) -> bool:
        cx, cy = (w.x0 + w.x1) / 2, (w.y0 + w.y1) / 2
        return r[0] - 4 <= cx <= r[2] + 4 and r[1] - 4 <= cy <= r[3] + 4

    words = [w for p in res.paragraphs for ln in p.lines for w in ln.words]
    boxes = [r for r, c in combs.items() if not isinstance(c, str)]
    # общий проход: слово «-59-2-00-0-» на несколько групп делится по чёрточкам между группами
    full: dict[Rect, str] = {}
    for w in sorted(words, key=lambda w: w.x0):
        cy = (w.y0 + w.y1) / 2
        over = sorted((r for r in boxes if r[1] - 4 <= cy <= r[3] + 4 and min(w.x1, r[2]) - max(w.x0, r[0]) > 0),
                      key=lambda r: r[0])
        if not over:
            continue
        parts = [p for p in re.split(r"[^0-9A-Za-zА-Яа-яЁё]+", w.text) if p]
        if len(over) == 1:
            full[over[0]] = full.get(over[0], "") + "".join(parts)
        elif len(parts) == len(over):
            for r, part in zip(over, parts):
                full[r] = full.get(r, "") + part
    chosen: dict[Rect, str] = {}
    for r, cand in combs.items():
        if isinstance(cand, str):
            chosen[r] = cand
            continue
        text = vote_comb(r, [_comb_clean(full.get(r, ""))] + list(cand))
        if text:
            chosen[r] = text
    combs = chosen
    if not combs:
        return
    rects = list(combs)

    def inside(w: Word) -> bool:
        """Слово внутри группы или поперёк нескольких групп («-2-0О-»)."""
        cy = (w.y0 + w.y1) / 2
        over = [min(w.x1, r[2]) - max(w.x0, r[0]) for r in rects if r[1] - 4 <= cy <= r[3] + 4]
        over = [o for o in over if o > 0]
        return any(within(w, r) for r in rects) or len(over) >= 2 or sum(over) >= 0.4 * max(w.x1 - w.x0, 1)

    placed = set()
    for para in res.paragraphs:
        for ln in para.lines:
            hit = [r for r in rects if r not in placed and min(ln.bbox[3], r[3]) - max(ln.bbox[1], r[1]) > 0.4 * (r[3] - r[1])]
            ln.words = [w for w in ln.words if not inside(w)]
            for r in hit:
                ln.words.append(Word(combs[r], r[0], r[1], r[2], r[3], 95.0))
                placed.add(r)
            if hit:
                ln.words.sort(key=lambda w: w.x0)
    left = [r for r in rects if r not in placed]
    if left:                                   # строку номера Tesseract мог не найти совсем
        y0, y1 = min(r[1] for r in left), max(r[3] for r in left)
        words = [Word(combs[r], r[0], r[1], r[2], r[3], 95.0) for r in sorted(left)]
        res.paragraphs.append(Paragraph([Line((min(r[0] for r in left), y0, max(r[2] for r in left), y1),
                                              y1, (y1 - y0) * 0.5, words)]))


MARK_MIN_CONF = 70        # под печатью и подписью неуверенное слово — обрывки штрихов («Pte,», «axe»)


def drop_unsure_in_marks(res: OcrResult, marks: list[Rect]) -> None:
    if not marks:
        return
    for para in res.paragraphs:
        for ln in para.lines:
            ln.words = [w for w in ln.words if w.conf >= MARK_MIN_CONF or not _inside(
                (w.x0 + w.x1) / 2, (w.y0 + w.y1) / 2, marks)]


def apply_hocr(doc: pymupdf.Document, index: int, prep: PreparedScan, hocr: bytes | str,
               combs: dict | None = None, vertical: list[VText] | None = None,
               stats: dict | None = None, lang: str | None = None, reader=None, reread=None,
               stroke_r: float | None = None) -> int:
    """Заменяет страницу index на собранную из hOCR. Возвращает число слов;
    0 — страница оказалась иллюстрацией и оставлена как есть (картинкой).
    vertical — повёрнутые надписи (read_vertical); reread — (куски, их строки): read_reread."""
    res = parse_hocr(hocr)
    if reread:
        try:
            apply_reread(res, *reread)
        except Exception:
            log.warning("re-read text not applied", exc_info=True)
    res.vertical = list(vertical or [])
    if res.vertical:
        # «слова» горизонтального прохода поверх повёрнутой надписи — её буквы, прочитанные поперёк
        for p in res.paragraphs:
            for ln in p.lines:
                ln.words = [w for w in ln.words if not any(
                    v.x0 - 2 <= (w.x0 + w.x1) / 2 <= v.x1 + 2 and v.y0 - 2 <= (w.y0 + w.y1) / 2 <= v.y1 + 2
                    for v in res.vertical)]
            p.lines = [ln for ln in p.lines if ln.words]
        res.paragraphs = [p for p in res.paragraphs if p.lines]
    # «слова» высотой во много раз больше ширины — повёрнутая надпись, прочитанная поперёк
    # (графы бокового штампа, которые второй проход не взял): кегль у них выходил в 60 pt — это
    # кусок скана, а не горизонтальный текст
    tall = []
    for p in res.paragraphs:
        keep = []
        for ln in p.lines:
            stay = []
            # и «строка» столбиком: буквы повёрнутой надписи Tesseract сложил в строку высотой
            # 146 pt шириной 10 — её кегль выходил 160 pt
            column = (ln.bbox[3] - ln.bbox[1]) > VERT_WORD_RATIO * (ln.bbox[2] - ln.bbox[0]) and len(ln.words) >= 2
            for w in ln.words:
                if column or ((w.y1 - w.y0) > VERT_WORD_RATIO * (w.x1 - w.x0) and sum(c.isalnum() for c in w.text) >= 2):
                    if any(c.isalnum() for c in w.text):
                        tall.append((w.x0, w.y0, w.x1, w.y1))
                else:
                    stay.append(w)
            ln.words = stay
            if stay:
                keep.append(ln)
        p.lines = keep
    res.paragraphs = [p for p in res.paragraphs if p.lines]
    try:
        put_combs(res, combs or {})
    except Exception:
        pass
    drop_unsure_in_marks(res, prep.marks)
    picture = looks_like_picture(res, prep.img.width, prep.img.height)
    sheet = None
    try:
        sheet = sheet_layout(prep, res)
    except Exception:
        log.warning("sheet layout not found", exc_info=True)
    if picture and sheet is None:
        return 0
    try:
        add_cell_dashes(res, prep)
    except Exception:
        pass
    try:
        graphics = graphic_regions(prep, res)
    except Exception:
        log.warning("graphic regions not found", exc_info=True)
        graphics = []
    graphics += [t for t in tall if not any(v.x0 - 2 <= (t[0] + t[2]) / 2 <= v.x1 + 2
                                            and v.y0 - 2 <= (t[1] + t[3]) / 2 <= v.y1 + 2 for v in res.vertical)]
    try:
        graphics = photos_to_cells(prep, res, graphics)
    except Exception:
        log.warning("photos not fitted to table cells", exc_info=True)
    if sheet is None:
        # чертёж без узнаваемого штампа (шрифт САПР не читается): много рисунков и текст —
        # «мусор» — лист остаётся как был, картинкой; разобранный на таблицы, он рассыпался
        W, H = prep.img.size
        whole = {"body": (0.0, 0.0, float(W), float(H))}
        share = sum((g[2] - g[0]) * (g[3] - g[1]) for g in graphics) / float(W * H)
        if share >= GARBLED_PAGE_GRAPHICS and body_garbled(whole, res):
            return 0
    drawing = upper = None
    if sheet is not None and (picture or is_drawing_sheet(sheet, graphics, res) or body_garbled(sheet, res)):
        # лист-чертёж: тело внутри рамки — картинкой скана, штамп и боковой штамп — текстом
        drawing = sheet["body"]
        graphics = [drawing] + [g for g in graphics if _overlap(g, drawing) < 0.5 * (g[2] - g[0]) * (g[3] - g[1])]
    elif sheet is not None:
        # чертёж с примечаниями под ним: чертёж — одной картинкой, примечания — текстом
        try:
            upper = drawing_over_notes(sheet, graphics, res)
        except Exception:
            log.warning("drawing over notes not checked", exc_info=True)
        if upper is not None:
            graphics = [upper] + [g for g in graphics if _overlap(g, upper) < 0.5 * (g[2] - g[0]) * (g[3] - g[1])]
    if drawing is None and upper is None:
        # эскизы из прямых в ячейках таблиц (лист-чертёж и так целиком картинкой)
        try:
            sketches = sketch_cells(prep, res, sheet["frame"][0] if sheet else 0.11 * prep.img.width)
        except Exception:
            log.warning("sketch cells not checked", exc_info=True)
            sketches = []
        if sketches:
            graphics = [g for g in graphics if not _inside((g[0] + g[2]) / 2, (g[1] + g[3]) / 2, sketches)] + sketches
    if sheet is not None:
        try:
            graphics = graphics + margin_scribbles(res, sheet)
        except Exception:
            log.warning("binding margin not checked", exc_info=True)
        try:
            if reader is None and lang:
                reader = lambda boxes: read_cells(prep, boxes, lang)      # noqa: E731
            graphics = stamp_images(res, prep, sheet, drawing is not None or upper is not None, graphics, reader)
        except Exception:
            log.warning("stamp words not checked", exc_info=True)
    if stats is not None:
        # для решения «лист-чертёж» (converter): доля рисунков и число прочитанных слов
        page_area = max(prep.img.width * prep.img.height, 1)
        s = 72.0 / prep.dpi
        stats[index] = {
            "graphics": [(r[0] * s, r[1] * s, r[2] * s, r[3] * s) for r in graphics],
            "graphic_share": sum((r[2] - r[0]) * (r[3] - r[1]) for r in graphics) / page_area,
            "words": sum(1 for p in res.paragraphs for ln in p.lines for w in ln.words if _text_word(w)),
            "text": [(w.x0 * s, w.y0 * s, w.x1 * s, w.y1 * s) for p in res.paragraphs for ln in p.lines
                     for w in ln.words if _text_word(w)],
            "drawing": tuple(v * s for v in drawing) if drawing else None,
            # рамка (по осям её линий) и верх основной надписи — для колонтитулов (converter)
            "sheet": None if sheet is None else {
                "frame": tuple(v * s for v in sheet["axes"]), "stamp_top": sheet["stamp_top"] * s},
        }
    try:
        drop_picture_boxes(prep, [g for g in graphics + list(res.photos) if g != drawing and g != upper])
    except Exception:
        log.warning("picture boxes not checked", exc_info=True)
    floats = []
    try:
        # и «фото» Tesseract (иллюстрации вне таблиц): рядом с текстом — тоже «за текстом»
        area = prep.img.width * prep.img.height
        photos = [ph for ph in res.photos if 0.004 * area <= (ph[2] - ph[0]) * (ph[3] - ph[1]) <= 0.6 * area]
        floats = floating_graphics(prep, res, graphics + photos, drawing)
    except Exception:
        log.warning("floating graphics not found", exc_info=True)
    if floats:
        graphics = [g for g in graphics if g not in floats]
        res.photos = [ph for ph in res.photos if ph not in floats]
        if stats is not None and index in stats:
            s = 72.0 / prep.dpi
            stats[index]["floats"] = [(tuple(v * s for v in r), png) for r in floats
                                      if (png := _overlay_png(prep.img, r))]
    tmp = pymupdf.open()
    ink = InkAnalyzer(prep.clean, prep.img)
    ink.fallback_r = stroke_r
    n = build_text_page(tmp, res, prep.img, prep.dpi, prep.h_rules, prep.v_rules, ink,
                        free_rules=prep.free_rules, marks=prep.marks, graphics=graphics, floats=floats,
                        stamp_zone=None if sheet is None else
                        (sheet["frame"][0], sheet["stamp_top"], sheet["frame"][2], float(prep.img.size[1])))
    if stats is not None and index in stats:
        # толщина обычного текста (converter): (по листу, мало строк, по документу при сборке)
        stats[index]["ink"] = (ink.ref_r, ink.weak, ink.fallback_r)
    doc.insert_pdf(tmp, start_at=index)
    doc.delete_page(index + 1)
    return n


def ocr_replace_page(doc: pymupdf.Document, index: int, lang: str, dpi: int | None = None,
                     geometry: dict | None = None, stats: dict | None = None,
                     stroke_r: float | None = None, src: pymupdf.Page | None = None) -> int:
    """Распознаёт страницу локальным Tesseract и заменяет её. Возвращает число слов.
    geometry — сюда кладётся ScanGeometry страницы (для текстового слоя PDF: add_text_layer);
    stroke_r — толщина обычного текста по документу (InkAnalyzer.fallback_r); src — исходный
    лист, если doc[index] уже заменён (повторная сборка)."""
    prep = prepare_scan(src if src is not None else doc[index], dpi)
    if geometry is not None and prep.geometry is not None:
        geometry[index] = prep.geometry
    hocr = _run_tesseract(scan_png(prep), ["-l", lang, "--dpi", str(int(prep.dpi)), "--psm", "3", "hocr"])
    try:
        combs = read_combs(prep, lang) if prep.combs else {}
        if combs:
            for dash in comb_dashes(prep):
                combs[dash] = "-"
    except Exception:
        combs = {}
    vertical, reread = [], None
    try:
        res = parse_hocr(hocr)
        cands = vertical_candidates(prep, res)
        if cands:
            vertical = read_vertical(prep, cands, lang, _body_char_px(res, prep.dpi))
    except Exception:
        log.warning("vertical text not read", exc_info=True)
    try:
        boxes = reread_boxes(prep, parse_hocr(hocr))
        if boxes:
            reread = (boxes, read_reread(prep, boxes, lang))
    except Exception:
        log.warning("text blocks not re-read", exc_info=True)
    return apply_hocr(doc, index, prep, hocr, combs, vertical, stats, lang, reread=reread, stroke_r=stroke_r)


# --------------------------------------------------------------------------- номера страниц

PAGE_ZONE = 0.09            # доля высоты листа у верхнего и нижнего края, где ищется номер
PAGE_MARK_MAX = 30          # символов в надписи с номером
PAGE_MARK_GAP = 6.5         # pt от текста листа (furniture.MIN_BAND_GAP — 6)
_PAGE_WORDS = re.compile(r"(?i)\b(?:стр|страница|лист|листов|из|page|of|с)\b\.?")
_NUMBERS = re.compile(r"\d+")


@dataclass
class PageMark:
    """Надпись с номером страницы у края распознанного листа."""
    page: int
    rect: tuple[float, float, float, float]
    text: str
    numbers: list[int]
    digits: str
    size: float
    top: bool


def page_mark_candidates(page: pymupdf.Page, index: int) -> list[PageMark]:
    """Короткие строки из цифр и знаков («- 4/9 -», «19», «Стр. 3») у верхнего и нижнего края."""
    H = page.rect.height
    out = []
    for b in page.get_text("dict")["blocks"]:
        for ln in b.get("lines", ()):
            spans = [sp for sp in ln["spans"] if sp["text"].strip()]
            if not spans:
                continue
            text = " ".join(" ".join(sp["text"].split()) for sp in spans).strip()
            x0, y0, x1, y1 = ln["bbox"]
            top, bottom = y1 <= PAGE_ZONE * H, y0 >= (1 - PAGE_ZONE) * H
            if not (top or bottom) or len(text) > PAGE_MARK_MAX:
                continue
            rest = _PAGE_WORDS.sub("", text)
            if not any(c.isdigit() for c in rest) or any(c.isalpha() for c in rest):
                continue
            nums = [int(v) for v in _NUMBERS.findall(rest)]
            out.append(PageMark(index, (x0, y0, x1, y1), text, nums, "".join(_NUMBERS.findall(rest)),
                                max(sp["size"] for sp in spans), top))
    return out


def plan_page_marks(cands: dict[int, list[PageMark]], width: dict[int, float],
                    height: dict[int, float]) -> dict | None:
    """Общий вид номера страницы по большинству листов: шаблон «- #/# -», сдвиг нумерации, всего
    листов, место. Номер, прочитанный с ошибкой («19» вместо «1/9»), узнаётся по цифрам."""
    from collections import Counter
    pages = sorted(cands)
    if len(pages) < 3:
        return None
    totals = Counter(m.numbers[1] for ms in cands.values() for m in ms if len(m.numbers) == 2)
    total = totals.most_common(1)[0][0] if totals and totals.most_common(1)[0][1] >= 2 else None
    offsets = Counter(m.numbers[0] - (i + 1) for i, ms in cands.items() for m in ms if m.numbers)
    if not offsets:
        return None
    shift = offsets.most_common(1)[0][0]

    def matches(m: PageMark, i: int) -> bool:
        n = i + 1 + shift
        if m.numbers and m.numbers[0] == n and (total is None or len(m.numbers) == 1 or m.numbers[1] == total):
            return True
        return total is not None and m.digits == f"{n}{total}"

    found = {i: next((m for m in cands[i] if matches(m, i)), None) for i in pages}
    hits = [m for m in found.values() if m is not None]
    if len(hits) < max(3, 0.6 * len(pages)):
        return None
    want = 2 if total is not None else 1
    forms = Counter(_NUMBERS.sub("#", m.text) for m in hits if len(m.numbers) == want)
    if not forms:
        return None
    form = forms.most_common(1)[0][0]
    top = Counter(m.top for m in hits).most_common(1)[0][0]
    hits = [m for m in hits if m.top == top]
    right = [width[m.page] - m.rect[2] for m in hits]
    left = [m.rect[0] for m in hits]
    center = [(m.rect[0] + m.rect[2]) / 2 - width[m.page] / 2 for m in hits]
    spread = {k: max(v) - min(v) for k, v in (("right", right), ("left", left), ("center", center))}
    align = min(spread, key=spread.get)
    edge = (statistics.median(m.rect[3] for m in hits) if top
            else statistics.median(height[m.page] - m.rect[3] for m in hits))
    return {"found": found, "form": form, "shift": shift, "total": total, "top": top, "align": align,
            "pos": statistics.median({"right": right, "left": left, "center": center}[align]),
            "edge": edge, "size": statistics.median(m.size for m in hits)}


def normalize_page_numbers(doc: pymupdf.Document, pages: list[int]) -> int:
    """Номера страниц распознанных листов («- 1/9 -» вверху справа) — одной надписью в одном месте.

    На сканах они стоят с разбросом в несколько пунктов и читаются с ошибками («- 19», «-20-»),
    поэтому повтор на соседних листах не находился и номер оставался текстом страницы. После
    выравнивания его находит общий поиск колонтитулов, а номер становится полем PAGE.
    Возвращает число листов с номером."""
    cands = {i: page_mark_candidates(doc[i], i) for i in pages}
    plan = plan_page_marks(cands, {i: doc[i].rect.width for i in pages}, {i: doc[i].rect.height for i in pages})
    if plan is None:
        return 0
    size = plan["size"]
    # от текста листа — не ближе 6,5 pt, иначе это не колонтитул, а первая строка (furniture)
    edge = plan["edge"]
    for i in pages:
        mark = plan["found"][i]
        H = doc[i].rect.height
        words = [w for w in doc[i].get_text("words")
                 if mark is None or not pymupdf.Rect(w[:4]).intersects(pymupdf.Rect(mark.rect))]
        if plan["top"]:
            below = [w[1] for w in words if w[1] >= (mark.rect[1] if mark else 0) and w[1] < 0.2 * H]
            if below:
                edge = min(edge, min(below) - PAGE_MARK_GAP)
        else:
            above = [H - w[3] for w in words if w[3] <= (mark.rect[3] if mark else H) and w[3] > 0.8 * H]
            if above:
                edge = min(edge, min(above) - PAGE_MARK_GAP)
    if edge < size + 2:
        return 0
    plan["edge"] = edge
    done = 0
    for i in pages:
        page = doc[i]
        font = pymupdf.Font(fontfile=ocr_font_file())     # один Font на несколько страниц не встраивается
        mark = plan["found"][i]
        if mark is None and any(m.top == plan["top"] for m in cands[i]):
            continue                      # у края что-то похожее, но не номер — не трогаем
        if mark is not None:
            page.add_redact_annot(pymupdf.Rect(mark.rect) + (-0.5, -0.5, 0.5, 0.5))
            page.apply_redactions(images=pymupdf.PDF_REDACT_IMAGE_NONE,
                                  graphics=pymupdf.PDF_REDACT_LINE_ART_NONE)
        n = i + 1 + plan["shift"]
        numbers = iter([n, plan["total"]])
        text = re.sub("#", lambda _: str(next(numbers)), plan["form"])
        W, H = page.rect.width, page.rect.height
        w = font.text_length(text, fontsize=size)
        x = {"right": W - plan["pos"] - w, "left": plan["pos"], "center": W / 2 + plan["pos"] - w / 2}[plan["align"]]
        bottom = plan["edge"] if plan["top"] else H - plan["edge"]
        tw = pymupdf.TextWriter(page.rect)
        tw.append((x, bottom - 0.22 * size), text, font=font, fontsize=size)
        tw.write_text(page)
        done += 1
    return done
