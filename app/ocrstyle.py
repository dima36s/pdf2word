"""Гарнитура и курсив распознанного текста по форме букв на скане.

Tesseract не сообщает ни гарнитуру, ни начертание. Слово скана сравнивается с тем же словом,
отрисованным эталонными шрифтами (Liberation Serif / Sans — метрические копии Times New Roman и
Arial), прямым и курсивом: картинки приводятся к одному размеру, размываются и сравниваются
корреляцией. Засечки и наклон дают разницу, которую не скрывают ни разрешение, ни ошибки
распознавания отдельных букв: гарнитура определяется по листу целиком, курсив — по группам слов
(у курсива иная форма строчных: «и» как «u», «т» как «m», «п» как «n»).
"""
from __future__ import annotations

import logging
import os
from dataclasses import dataclass
from functools import lru_cache
from pathlib import Path

log = logging.getLogger(__name__)

_FAMILY_FILES = {
    "serif": {"regular": ["LiberationSerif-Regular.ttf", "DejaVuSerif.ttf", "times.ttf"],
              "bold": ["LiberationSerif-Bold.ttf", "DejaVuSerif-Bold.ttf", "timesbd.ttf"],
              "italic": ["LiberationSerif-Italic.ttf", "DejaVuSerif-Italic.ttf", "timesi.ttf"],
              "bolditalic": ["LiberationSerif-BoldItalic.ttf", "DejaVuSerif-BoldItalic.ttf", "timesbi.ttf"]},
    "sans": {"regular": ["LiberationSans-Regular.ttf", "DejaVuSans.ttf", "arial.ttf"],
             "bold": ["LiberationSans-Bold.ttf", "DejaVuSans-Bold.ttf", "arialbd.ttf"],
             "italic": ["LiberationSans-Italic.ttf", "DejaVuSans-Oblique.ttf", "ariali.ttf"],
             "bolditalic": ["LiberationSans-BoldItalic.ttf", "DejaVuSans-BoldOblique.ttf", "arialbi.ttf"]},
}
_FONT_DIRS = ["/usr/share/fonts/truetype/liberation", "/usr/share/fonts/truetype/liberation2",
              "/usr/share/fonts/liberation-serif", "/usr/share/fonts/liberation-sans",
              "/usr/share/fonts/liberation", "/usr/share/fonts/truetype/dejavu", "/usr/share/fonts/dejavu",
              "C:/Windows/Fonts", "/Library/Fonts"]


def _dirs() -> list[Path]:
    out = []
    from . import ocr
    try:
        out.append(Path(ocr.ocr_font_file()).parent)     # рядом с основным (браузер: /fonts)
    except Exception:
        pass
    env = os.environ.get("OCR_FONT_DIR")
    if env:
        out.insert(0, Path(env))
    out += [Path(d) for d in _FONT_DIRS]
    return out


@lru_cache(maxsize=16)
def font_file(family: str, face: str) -> str | None:
    """Файл шрифта гарнитуры family ('serif'/'sans') и начертания face или None."""
    for name in _FAMILY_FILES[family][face]:
        for d in _dirs():
            p = d / name
            if p.is_file():
                return str(p)
    return None


def faces(family: str) -> dict[str, str]:
    """Начертания гарнитуры, которые есть на машине: regular обязательно, остальные — при наличии
    (нет курсива — пишем прямым, нет жирного — регулярным)."""
    from . import ocr
    reg = font_file(family, "regular")
    if reg is None:
        family, reg = "serif", ocr.ocr_font_file()
    out = {"regular": reg}
    bold = font_file(family, "bold") or (ocr.ocr_bold_font_file() if family == "serif" else None)
    out["bold"] = bold or reg
    out["italic"] = font_file(family, "italic") or reg
    out["bolditalic"] = font_file(family, "bolditalic") or (out["italic"] if out["italic"] != reg else out["bold"])
    return out


# --------------------------------------------------------------------------- сравнение форм

TEMPLATE_PX = 64                # кегль отрисовки эталона, px
FAMILY_MIN_GAP = 0.04           # средняя корреляция одной гарнитуры выше другой — выбираем её
FAMILY_SAMPLE = 60              # слов на лист для выбора гарнитуры
WORD_MIN_CONF = 75
ITALIC_STRONG = 0.25            # одно слово с такой разницей — курсив
ITALIC_GROUP = 0.10             # группа из 2+ слов со средней разницей не меньше — курсив
ITALIC_MIN_LETTERS = 3          # слово короче — признак курсива не считается
ITALIC_BREAK = -0.06            # слово с разницей ниже — прямое, группа рвётся


@dataclass
class _Word:
    text: str
    box: tuple[int, int, int, int]


class ShapeStyler:
    """Гарнитура листа и курсив слов по маске тёмных пикселей скана (dark: bool H×W)."""

    def __init__(self, dark):
        import numpy as np
        self.np = np
        self.dark = dark
        self._fonts: dict = {}
        self._cache: dict = {}

    def _font(self, path: str):
        from PIL import ImageFont
        if path not in self._fonts:
            self._fonts[path] = ImageFont.truetype(path, TEMPLATE_PX)
        return self._fonts[path]

    def _blur(self, arr):
        from PIL import Image, ImageFilter
        img = Image.fromarray((arr * 255).astype("uint8"))
        return self.np.asarray(img.filter(ImageFilter.GaussianBlur(1)), dtype=self.np.float32) / 255

    def _scan(self, box):
        np = self.np
        x0, y0, x1, y1 = box
        m = self.dark[max(0, y0):y1, max(0, x0):x1]
        if m.size == 0:
            return None
        ys, xs = np.nonzero(m)
        if ys.size < 30:
            return None
        m = m[ys.min():ys.max() + 1, xs.min():xs.max() + 1]
        if m.shape[0] < 8 or m.shape[1] < 8:
            return None
        return self._blur(m.astype(np.float32))

    def _template(self, text: str, path: str, shape):
        from PIL import Image, ImageDraw
        np = self.np
        key = (text, path, shape)
        if key in self._cache:
            return self._cache[key]
        f = self._font(path)
        left, top, right, bottom = f.getbbox(text)
        if right <= left or bottom <= top:
            return None
        img = Image.new("L", (right - left + 4, bottom - top + 4), 0)
        ImageDraw.Draw(img).text((2 - left, 2 - top), text, font=f, fill=255)
        arr = np.asarray(img, dtype=np.float32) / 255
        ys, xs = np.nonzero(arr > 0.3)
        if ys.size == 0:
            return None
        arr = arr[ys.min():ys.max() + 1, xs.min():xs.max() + 1]
        t = np.asarray(Image.fromarray((arr * 255).astype("uint8")).resize((shape[1], shape[0]), Image.BILINEAR),
                       dtype=np.float32) / 255
        t = self._blur(t)
        self._cache[key] = t
        return t

    def _corr(self, a, b) -> float:
        a = a - a.mean()
        b = b - b.mean()
        den = float(self.np.sqrt((a * a).sum() * (b * b).sum()))
        return float((a * b).sum()) / den if den else 0.0

    def scores(self, text: str, box, paths: dict[str, str]) -> dict[str, float] | None:
        scan = self._scan(box)
        if scan is None:
            return None
        out = {}
        for key, path in paths.items():
            t = self._template(text, path, scan.shape)
            if t is None:
                return None
            out[key] = self._corr(scan, t)
        return out

    # ----------------------------------------------------------------- гарнитура листа

    def family(self, words) -> str | None:
        """'sans' / 'serif' по словам листа (w.text, w.x0…y1, w.conf) или None — не определить."""
        paths = {}
        for fam in ("serif", "sans"):
            p = font_file(fam, "regular")
            if p is None:
                return None
            paths[fam] = p
        good = [w for w in words if w.conf >= WORD_MIN_CONF and sum(c.isalpha() for c in w.text) >= 4]
        good.sort(key=lambda w: -len(w.text))
        tot = {"serif": 0.0, "sans": 0.0}
        n = 0
        for w in good[:FAMILY_SAMPLE]:
            s = self.scores(w.text, _box(w), paths)
            if s is None:
                continue
            n += 1
            for k in tot:
                tot[k] += s[k]
        if n < 5:
            return None
        gap = (tot["sans"] - tot["serif"]) / n
        if abs(gap) < FAMILY_MIN_GAP:
            return None
        return "sans" if gap > 0 else "serif"

    # ----------------------------------------------------------------- курсив

    def italic_delta(self, w, family: str) -> float | None:
        reg, ita = font_file(family, "regular"), font_file(family, "italic")
        # по цифрам, датам и коротким словам («и», «от», «2.10.2001г.») наклон не различить: они
        # курсивом — только вместе с курсивными соседями
        if not reg or not ita or sum(c.isalpha() for c in w.text) < ITALIC_MIN_LETTERS:
            return None
        s = self.scores(w.text, _box(w), {"r": reg, "i": ita})
        return None if s is None else s["i"] - s["r"]

    def italic_flags(self, words, family: str) -> list[bool]:
        """Курсив для слов строки: группы соседних слов без явного «прямого» признака, где есть
        сильный признак курсива (одно слово) или в среднем умеренный (два слова и больше)."""
        deltas = [self.italic_delta(w, family) for w in words]
        flags = [False] * len(words)
        k = 0
        while k < len(words):
            if deltas[k] is not None and deltas[k] < ITALIC_BREAK:
                k += 1
                continue
            j = k
            while j < len(words) and (deltas[j] is None or deltas[j] >= ITALIC_BREAK):
                j += 1
            vals = [d for d in deltas[k:j] if d is not None]
            if vals and (max(vals) >= ITALIC_STRONG
                         or (len(vals) >= 2 and sum(vals) / len(vals) >= ITALIC_GROUP)):
                for t in range(k, j):
                    flags[t] = True
            k = j
        return flags


def _box(w) -> tuple[int, int, int, int]:
    import math
    return int(w.x0), int(w.y0), int(math.ceil(w.x1)), int(math.ceil(w.y1))
