"""Сканы проектной документации (СТМ 14-29): линии с наклоном, рисунки, вертикальный текст, штампы,
гарнитура и курсив, переносы. Без Tesseract, кроме отдельно помеченных проверок."""
from __future__ import annotations

import io
import numpy as np
import pymupdf
import pytest
from docx import Document
from PIL import Image, ImageDraw, ImageFont

from app import ocr
from app.ocr import Line, OcrResult, Paragraph, Word

SANS = "/usr/share/fonts/truetype/liberation/LiberationSans-Regular.ttf"
SANS_I = "/usr/share/fonts/truetype/liberation/LiberationSans-Italic.ttf"
SERIF = "/usr/share/fonts/truetype/liberation/LiberationSerif-Regular.ttf"


def _w(text, x0=0.0, y0=0.0, x1=10.0, y1=10.0, conf=90.0):
    return Word(text, x0, y0, x1, y1, conf)


# --------------------------------------------------------------------------- переносы

def test_line_end_hyphen_kinds():
    nxt = Line((0, 0, 10, 10), 10, 10, [_w("ные"), _w("чертежи")])
    assert ocr._line_end_hyphen("монтаж-", nxt) == "soft"
    comp = Line((0, 0, 10, 10), 10, 10, [_w("оптических")])
    assert ocr._line_end_hyphen("волоконно-", comp) == "hard"
    assert ocr._line_end_hyphen("плотно-", Line((0, 0, 1, 1), 1, 1, [_w("сти")])) == "soft"
    assert ocr._line_end_hyphen("ГОСТ-", Line((0, 0, 1, 1), 1, 1, [_w("Р")])) is None
    assert ocr._line_end_hyphen("слово", nxt) is None


def test_soft_hyphen_becomes_word_element():
    from app.docxfix import soft_hyphens, w
    d = Document()
    d.add_paragraph("монтаж­ные чертежи")
    assert soft_hyphens(d.element.body) == 1
    r = d.paragraphs[0].runs[0]._r
    assert r.find(w("softHyphen")) is not None
    assert "".join(t.text for t in r.iter(w("t"))) == "монтажные чертежи"


# --------------------------------------------------------------------------- линии с наклоном

def _slanted_table(angle_deg: float, size=(1600, 1000)):
    img = Image.new("L", size, 255)
    dr = ImageDraw.Draw(img)
    tan = np.tan(np.radians(angle_deg))
    x0, x1 = 100, 1500
    for y in (100, 300, 500, 700):                     # строки, наклонены на angle
        dr.line([(x0, y), (x1, y + (x1 - x0) * tan)], fill=0, width=3)
    for x in (100, 600, 1000, 1500):                   # столбцы — тем же поворотом
        top = 100 + (x - x0) * tan
        dr.line([(x, top), (x - 600 * tan, top + 600)], fill=0, width=3)
    return img


def test_slanted_table_lines_found_and_snapped():
    # вклеенная таблица повёрнута на 0,7°: ступенька «лесенки» каждые 80 px, прежде линии не находились
    img = _slanted_table(0.7)
    rules = ocr.detect_rules(img, 300.0)
    assert len(rules.h) == 4 and len(rules.v) == 4
    assert all(r[3] - r[1] < 6 for r in rules.h), rules.h            # прямые, а не полосы
    assert rules.erase is not None and rules.erase.sum() > 0
    # концы вертикалей сходятся с горизонталями (иначе Word не собирал ячейки)
    ys = sorted({round((h[1] + h[3]) / 2, 1) for h in rules.h})
    for v in rules.v:
        assert min(abs(v[1] - y) for y in ys) < 0.5 and min(abs(v[3] - y) for y in ys) < 0.5
    clean = np.asarray(img).copy()
    clean[rules.erase] = 255
    assert (clean < 150).sum() < 0.05 * (np.asarray(img) < 150).sum()   # линии стёрты по пикселям


def test_straight_scan_lines_still_found():
    rules = ocr.detect_rules(_slanted_table(0.0), 300.0)
    assert len(rules.h) == 4 and len(rules.v) == 4


# --------------------------------------------------------------------------- рисунки

def _prep(img, h=(), v=()):
    return ocr.PreparedScan(img.convert("RGB"), img, 300.0, list(h), list(v))


def test_sketch_in_cell_is_picture_and_text_is_not():
    img = Image.new("L", (1200, 900), 255)
    dr = ImageDraw.Draw(img)
    # эскиз: штриховка и окружности, которые Tesseract читает как «o bc men»
    for k in range(0, 300, 18):
        dr.line([(100 + k, 100), (100 + k + 120, 300)], fill=0, width=3)
    dr.ellipse((150, 150, 260, 260), outline=0, width=4)
    font = ImageFont.truetype(SANS, 40)
    dr.text((600, 150), "Изолированные провода", font=font, fill=0)
    words = [Word("Изолированные", 600, 155, 900, 195, 95), Word("провода", 910, 155, 1060, 195, 95),
             Word("o", 120, 120, 160, 160, 20), Word("men", 180, 200, 260, 240, 15)]
    res = OcrResult([Paragraph([Line((600, 150, 1060, 200), 195, 40, words[:2])]),
                     Paragraph([Line((100, 100, 300, 300), 240, 40, words[2:])])], [])
    regions = ocr.graphic_regions(_prep(img), res)
    assert len(regions) == 1
    x0, y0, x1, y1 = regions[0]
    assert x0 <= 110 and y1 >= 290 and x1 < 600            # эскиз целиком, текст справа — не рисунок


def test_region_cut_by_crossing_table_rule():
    # подпись от руки переходит через границу графы штампа — картинка в каждой графе своя
    img = Image.new("L", (1000, 400), 255)
    dr = ImageDraw.Draw(img)
    for k in range(6):
        dr.arc((200 + k * 60, 120, 320 + k * 60, 220), 0, 300, fill=0, width=4)
    v_rule = (498, 50, 502, 350)
    ink = (np.asarray(img) < 150).astype(np.uint8)
    pieces = ocr._cut_by_rules([200, 120, 620, 220], [], [v_rule], ink, 40.0)
    assert len(pieces) == 2 and pieces[0][2] <= 500 <= pieces[1][0]


# --------------------------------------------------------------------------- вертикальный текст и штамп

def test_side_stamp_labels_snapped():
    assert ocr.snap_label("830M ине №") == "Взам. инв. №"
    assert ocr.snap_label("Инв № nodn") == "Инв. № подл."
    assert ocr.snap_label("[loch и dama") == "Подп. и дата"
    assert ocr.snap_label("YOOU oi GHY") is None


def test_stamp_words_snapped_but_names_kept():
    line = [_w("Изм", conf=60), _w("Лист", conf=96), _w("Neaoxym.", conf=40), _w("[loan.", conf=30), _w("Дата")]
    assert [w.text for w in ocr.snap_stamp_words(line)] == ["Изм.", "Лист", "№ докум.", "Подп.", "Дата"]
    assert [w.text for w in ocr.snap_stamp_words([_w("Рябов", conf=85), _w("Клечкин", conf=88)])] == \
        ["Рябов", "Клечкин"]
    assert [w.text for w in ocr.snap_stamp_words([_w("Aonuooban", conf=40)])] == ["Копировал"]


def test_vertical_candidates_found_beside_frame():
    img = Image.new("L", (800, 1200), 255)
    tmp = Image.new("L", (400, 60), 255)
    ImageDraw.Draw(tmp).text((5, 5), "Инв. № подл.", font=ImageFont.truetype(SANS, 40), fill=0)
    img.paste(tmp.rotate(90, expand=True), (100, 600))          # снизу вверх, как в боковом штампе
    res = OcrResult([Paragraph([Line((300, 100, 700, 140), 140, 36, [_w("Текст", 300, 100, 420, 140),
                                                                      _w("листа", 430, 100, 560, 140)])])], [])
    cands = ocr.vertical_candidates(_prep(img), res)
    assert len(cands) == 1
    x0, y0, x1, y1 = cands[0]
    assert 95 <= x0 <= 115 and y1 - y0 > 250


@pytest.mark.skipif(not (ocr.tesseract_available() and ocr.available_languages()), reason="нет Tesseract")
def test_vertical_text_read():
    img = Image.new("L", (800, 1200), 255)
    tmp = Image.new("L", (420, 60), 255)
    ImageDraw.Draw(tmp).text((5, 5), "Подп. и дата", font=ImageFont.truetype(SANS, 40), fill=0)
    img.paste(tmp.rotate(90, expand=True), (100, 600))
    prep = _prep(img)
    got = ocr.read_vertical(prep, [(100.0, 600.0, 160.0, 1020.0)], ocr.resolve_lang("rus"), 40.0)
    assert len(got) == 1 and got[0].up and got[0].text == "Подп. и дата"


# --------------------------------------------------------------------------- гарнитура и курсив

def _render_words(words, path, size=40):
    font = ImageFont.truetype(path, size)
    img = Image.new("L", (1800, 120 * len(words) + 50), 255)
    dr = ImageDraw.Draw(img)
    out = []
    for k, text in enumerate(words):
        x, y = 40, 30 + 120 * k
        dr.text((x, y), text, font=font, fill=0)
        l, t, r, b = dr.textbbox((x, y), text, font=font)
        out.append(Word(text, l - 2, t - 2, r + 2, b + 2, 95))
    return np.asarray(img) < 140, out


def test_family_and_italic_from_letter_shapes():
    from app.ocrstyle import ShapeStyler
    words = ["монтажные", "чертежи", "конструкции", "проходок", "автоматизации", "перегородки",
             "строительные", "огнестойкости"]
    dark, ws = _render_words(words, SANS)
    assert ShapeStyler(dark).family(ws) == "sans"
    dark, ws = _render_words(words, SERIF)
    assert ShapeStyler(dark).family(ws) == "serif"
    dark, ws = _render_words(["Кабельная", "проходка", "это", "изделие"], SANS_I)
    assert all(ShapeStyler(dark).italic_flags(ws, "sans"))
    dark, ws = _render_words(["Кабельная", "проходка", "это", "изделие"], SANS)
    assert not any(ShapeStyler(dark).italic_flags(ws, "sans"))


def test_size_by_word_width():
    font = pymupdf.Font(fontfile=SANS)
    s = 72 / 300
    # слова шириной как у Arial 11 pt — кегль 11, хотя высота букв «расплылась» до 12
    words = []
    x = 0.0
    for t in ("Сборник", "типовых", "монтажных", "чертежей"):
        wpx = font.text_length(t, fontsize=11) / s
        words.append(Word(t, x, 0, x + wpx, 40, 95))
        x += wpx + 20
    assert abs(ocr._size_by_width(words, font, s) - 11) < 0.05


# --------------------------------------------------------------------------- сборка документа

def test_failed_page_rolled_back_and_replaced_by_picture():
    from docx.enum.section import WD_SECTION

    from app.converter import _body_mark, _body_rollback, _picture_page
    d = Document()
    d.add_paragraph("лист 1")
    mark = _body_mark(d)
    d.add_section(WD_SECTION.NEW_PAGE)            # недоделанный лист
    d.add_paragraph("обрывок")
    _body_rollback(d, mark)
    assert [p.text for p in d.paragraphs] == ["лист 1"] and len(d.sections) == 1
    doc = pymupdf.open()
    page = doc.new_page(width=595, height=842)
    page.insert_text((72, 100), "Лист PDF")
    _picture_page(d, page)
    assert len(d.sections) == 2
    assert d.sections[1].page_width.pt == pytest.approx(595, abs=1)
    assert len(d.inline_shapes) == 1


def test_band_edge_line_does_not_keep_frame_sides():
    from app.regionfix import Spec, _on_band_edge
    spec = Spec(frame=(32, 38, 540, 815), bottom_limit=721.0)
    assert _on_band_edge(spec, (33, 721.5), (541, 721.5))
    assert not _on_band_edge(spec, (33, 500), (541, 500))


def test_scan_frame_with_uneven_corners():
    from app import furniture as fu
    doc = pymupdf.open()
    page = doc.new_page(width=595, height=842)
    for a, b in (((34.8, 39.4), (542.3, 39.4)), ((29.0, 817.9), (538.9, 817.9)),
                 ((33.2, 36.0), (33.2, 819.4)), ((538.5, 42.5), (538.5, 775.0))):   # правая обрывается у штампа
        page.draw_line(a, b, width=0.8)
    page.insert_text((60, 100), "Текст листа")
    f = fu.find_frame(fu.elements_from_fitz(page))
    assert f is not None and abs(f[0] - 33.2) < 1 and abs(f[3] - 817.9) < 1


# --------------------------------------------------------------------------- рамка, штамп и эскизы (волна 8)

def test_full_span_line_does_not_make_frame_a_table():
    # двойной верх рамки на скане: вторая линия от стороны до стороны — не таблица из всего листа
    from app.regionfix import _frame_border, _frame_double
    frame = (28, 35, 537, 809)
    second = ((28, 45), (537, 45))
    left = ((28, 35), (28, 809))
    assert _frame_double(frame, *second)
    assert not _frame_border(frame, *left, [second])
    # таблица во всю ширину рамки: сквозные строки и столбцы между ними — стороны рамки нужны
    rows = [((28, y), (537, y)) for y in (300, 330, 360)]
    cols = [((200, 300), (200, 360))]
    assert _frame_border(frame, *left, rows + cols)
    assert not _frame_border(frame, *left, rows)


def test_stamp_line_left_in_body_dropped_unless_table_border():
    from app.regionfix import Spec, filter_shapes, regions
    doc = pymupdf.open()
    page = doc.new_page(width=595, height=842)
    spec = Spec(exclude=[(28, 624, 595, 842)], bottom_limit=623.0)
    stamp_top = {"start": (28, 622.5), "end": (537, 622.5), "width": 1.0}
    col = {"start": (200, 500), "end": (200, 622.5), "width": 1.0}
    with regions(doc, {0: spec}):
        out, _ = filter_shapes(page, [stamp_top], [])
        assert out == []                                    # у текста — не граница абзаца
        out, _ = filter_shapes(page, [dict(stamp_top), col], [])
        assert len(out) == 2                                # низ таблицы спецификации — остаётся


def _grid_prep(size, hs, vs, draw=None):
    img = Image.new("L", size, 255)
    dr = ImageDraw.Draw(img)
    for x0, y, x1 in hs:
        dr.line([(x0, y), (x1, y)], fill=0, width=3)
    for x, y0, y1 in vs:
        dr.line([(x, y0), (x, y1)], fill=0, width=3)
    if draw:
        draw(dr)
    h = [(x0, y - 2, x1, y + 2) for x0, y, x1 in hs]
    v = [(x - 2, y0, x + 2, y1) for x, y0, y1 in vs]
    return _prep(img, h, v), img


def test_sketch_lines_do_not_split_cell_and_photo_split_by_row():
    # эскиз в ячейке: его прямые нашлись как линии; картинка — вся ячейка, прямые внутри неё
    hs = [(100, 100, 1100), (100, 400, 1100), (100, 700, 1100), (450, 250, 700)]   # последняя — эскиза
    vs = [(100, 100, 700), (400, 100, 700), (800, 100, 700), (1100, 100, 700), (600, 100, 330)]

    def sketch(dr):
        dr.ellipse((450, 150, 560, 260), outline=0, width=4)
        dr.ellipse((470, 470, 700, 650), outline=0, width=4)
    prep, _ = _grid_prep((1200, 800), hs, vs, sketch)
    regions = ocr._regions_to_cells([(450, 150, 562, 262)], prep, [], 40.0)
    assert len(regions) == 1
    x0, y0, x1, y1 = regions[0]
    assert 400 < x0 <= 450 and 100 < y0 <= 150 and x1 >= 600 and y1 < 400   # ячейка, а не кусок до прямой
    # «фото» Tesseract через линию строки — по ячейкам, линия строки остаётся вне картинок
    res = OcrResult([], [(440, 140, 720, 660)])
    graphics = ocr.photos_to_cells(prep, res, [])
    assert res.photos == [] and len(graphics) == 2
    assert all(not (g[1] < 400 < g[3]) for g in graphics)


def test_shaded_table_row_is_text_not_picture():
    # строка таблицы на растровой серой подложке: точки фона — не рисунок, слова прочитаны уверенно
    rng = np.random.default_rng(1)
    img = Image.new("L", (2000, 200), 255)
    arr = np.asarray(img).copy()
    ys, xs = rng.integers(60, 140, 4000), rng.integers(50, 1950, 4000)
    for y, x in zip(ys, xs):
        arr[y:y + 4, x:x + 4] = 0
    img = Image.fromarray(arr)
    ImageDraw.Draw(img).text((80, 75), "Разбавитель", font=ImageFont.truetype(SANS, 40), fill=0)
    words = [Word("Разбавитель", 80, 80, 330, 120, 95), Word("вода", 1000, 80, 1100, 120, 96)]
    res = OcrResult([Paragraph([Line((80, 80, 1100, 120), 120, 40, words)])], [])
    assert ocr.graphic_regions(_prep(img), res) == []


def _sheet_prep(stamp_rows, extra_h=()):
    """Лист A4 по ГОСТ, 100 dpi в px: рамка, основная надпись (сетка до низа рамки)."""
    W, H = 827, 1169
    fx0, fy0, fx1, fy1 = 80, 20, 810, 1150
    hs = [(fx0, fy0, fx1), (fx0, fy1, fx1)] + [(fx0, y, fx1) for y in stamp_rows] + list(extra_h)
    vs = [(fx0, fy0, fy1), (fx1, fy0, fy1), (300, stamp_rows[0], fy1), (500, stamp_rows[0], fy1)]
    img = Image.new("L", (W, H), 255)
    dr = ImageDraw.Draw(img)
    for x0, y, x1 in hs:
        dr.line([(x0, y), (x1, y)], fill=0, width=2)
    for x, y0, y1 in vs:
        dr.line([(x, y0), (x, y1)], fill=0, width=2)
    h = [(x0, y - 1, x1, y + 1) for x0, y, x1 in hs]
    v = [(x - 1, y0, x + 1, y1) for x, y0, y1 in vs]
    return ocr.PreparedScan(img.convert("RGB"), img, 100.0, h, v), img


def test_sheet_stamp_top_is_grid_reaching_frame_bottom():
    # таблица над штампом (линии до правого края рамки, но без столбцов до низа) — не штамп
    prep, _ = _sheet_prep([1000, 1060, 1100], extra_h=[(80, 900, 810), (80, 940, 810)])
    words = [Word("Изм.", 100, 1110, 140, 1125, 95), Word("Лист", 150, 1110, 190, 1125, 95)]
    res = OcrResult([Paragraph([Line((100, 1110, 190, 1125), 1125, 12, words)])], [])
    sheet = ocr.sheet_layout(prep, res)
    assert sheet is not None and abs(sheet["stamp_top"] - 1000) <= 2
    assert sheet["body"][3] < 1000 and sheet["body"][1] > 20


def test_stamp_cells_garbage_to_pictures_text_kept():
    prep, img = _sheet_prep([1000, 1060, 1100])
    font = ImageFont.truetype(SANS, 20)
    dr = ImageDraw.Draw(img)
    for x, t in ((100, "ООО НОРМА"), (320, "Чудинов"), (520, "Рябов"), (320, "IM&-29")):
        dr.text((x, 1015 if t != "IM&-29" else 1070), t, font=font, fill=0)
    sheet = ocr.sheet_layout(prep, OcrResult([Paragraph([Line((100, 1110, 190, 1125), 1125, 12, [
        Word("Изм.", 100, 1110, 140, 1125, 95), Word("Лист", 150, 1110, 190, 1125, 95)])])], []))
    good = [Word("Чудинов", 320, 1015, 420, 1040, 70), Word("Рябов", 520, 1015, 600, 1040, 92)]
    junk = [Word("—оо0", 100, 1015, 160, 1040, 3), Word("НОРМА", 170, 1015, 280, 1040, 90)]
    res = OcrResult([Paragraph([Line((100, 1015, 600, 1040), 1040, 20, junk + good)])], [])
    pics = ocr.stamp_images(res, prep, sheet, cad=False)
    texts = [w.text for p in res.paragraphs for ln in p.lines for w in ln.words]
    assert "Чудинов" in texts and "Рябов" in texts
    assert "—оо0" not in texts and "НОРМА" not in texts            # графа с мусором — картинкой целиком
    assert len(pics) == 1 and pics[0][0] > 80 and pics[0][2] < 300
    # чертёж из САПР: почти всё неуверенно — штамп одной картинкой между рамкой и линией над ним
    res = OcrResult([Paragraph([Line((100, 1015, 600, 1040), 1040, 20, [
        Word("IM&-29", 100, 1015, 160, 1040, 8), Word("Pоаpad", 320, 1015, 420, 1040, 40),
        Word("Дата", 520, 1015, 600, 1040, 92)])])], [])
    pics = ocr.stamp_images(res, prep, sheet, cad=True)
    assert len(pics) == 1 and pics[0][1] > 1000 and pics[0][3] < 1150 and pics[0][0] > 80
    assert not [w for p in res.paragraphs for ln in p.lines for w in ln.words]


def test_scan_sheet_footer_from_ocr_layout():
    # штамп листа-чертежа не узнан по графам (шрифт САПР) — колонтитул по разметке ocr.sheet_layout
    from app.converter import Conversion
    from app.furniture import Furniture, PageElems
    conv = Conversion.__new__(Conversion)
    conv.scan_stats = {0: {"sheet": {"frame": (70, 43, 577, 827), "stamp_top": 677.0}}}
    pe = PageElems(595.0, 842.0, [])
    f = Furniture(frame=(69, 43, 577, 827), footer=(0, 828, 595, 842))   # только подпись под рамкой
    conv._scan_sheet_bands(0, pe, f)
    assert f.footer[1] == pytest.approx(676.25) and f.body_footer[1] == pytest.approx(677.75)
    f = Furniture(frame=(69, 43, 577, 827), footer=(68, 700, 595, 842))  # штамп уже найден — не трогаем
    conv._scan_sheet_bands(0, pe, f)
    assert f.footer[1] == 700


def test_signature_over_text_line_floats_behind_text():
    # «Директор ООО … [подпись] … Клечкин В. С.»: подпись — за текстом, строка — целиком текстом
    img = Image.new("L", (2400, 1200), 255)
    prep = _prep(img)
    line = Line((400, 500, 2100, 560), 555, 40, [Word("Директор", 400, 510, 600, 555, 96),
                                                  Word("ЕР:", 1100, 505, 1180, 555, 30),
                                                  Word("Клечкин", 1800, 510, 2000, 555, 95)])
    res = OcrResult([Paragraph([line])], [])
    sig = (1000.0, 470.0, 1500.0, 600.0)
    figure = (300.0, 650.0, 1500.0, 1150.0)               # рисунок, к которому строка лишь прилегает
    assert ocr.floating_graphics(prep, res, [sig, figure]) == [sig]
    png = ocr._overlay_png(img.convert("RGB"), sig)
    assert Image.open(__import__("io").BytesIO(png)).mode == "RGBA"
    # слова строки вне подписи остаются на странице, «слово» на подписи — нет
    doc = pymupdf.open()
    ocr.build_text_page(doc, res, img.convert("RGB"), 300.0, floats=[sig], shapes=False)
    text = doc[0].get_text()
    assert "Директор" in text and "Клечкин" in text and "ЕР:" not in text
    assert not doc[0].get_images()                          # подпись — не на странице, она «за текстом»


def test_broken_table_grid_does_not_drop_page():
    from pdf2docx.table.TableStructure import TableStructure

    from app import textfix
    textfix.install_patches()

    class Bad(TableStructure):
        def __init__(self):
            self.cells = [[]]                     # строка без ячеек: прежде IndexError в x_cols
    t = Bad().parse(None)
    assert t.cells == []


def test_side_stamp_without_frame_takes_value_column():
    # титульный лист без рамки: боковой штамп — подписи граф и столбец значений (номер от руки)
    from app import furniture as fu
    doc = pymupdf.open()
    page = doc.new_page(width=595, height=842)
    for y in (371, 463, 554, 628, 702, 772):
        page.draw_line((30, y), (65, y), width=0.6)
    for x in (30, 50, 65):
        page.draw_line((x, 371), (x, 772), width=0.6)
    for y0, label in ((450, "Подп. и дата"), (545, "Инв. № дубл."), (700, "Инв. № подл.")):
        page.insert_text((44, y0), label, fontsize=6, rotate=90)
    page.insert_text((150, 300), "Проходки проводок через ограждающие конструкции", fontsize=14)
    pe = fu.elements_from_fitz(page)
    sides = fu.find_sides(pe, None)
    assert len(sides) == 1 and sides[0][2] >= 64


def test_inflated_line_height_keeps_paragraph_size(monkeypatch):
    # Tesseract местами завышает высоту букв строки (13 вместо 11): ширина слов — та же, что у
    # соседних строк, значит и кегль тот же; заголовок штампа крупнее и по ширине — свой кегль
    font = pymupdf.Font(fontfile=ocr.ocr_font_file())
    dpi, s = 300.0, 72.0 / 300.0

    def line(text, y, size, x_size_pt):
        words, x = [], 200.0
        for t in text.split():
            wpx = font.text_length(t, fontsize=size) / s
            words.append(Word(t, x, y - 40, x + wpx, y, 95))
            x += wpx + font.text_length(" ", fontsize=size) / s
        return Line((200, y - 40, x, y + 10), y, x_size_pt * ocr.X_SIZE_TO_PT / s, words)
    body = "Кабели расположенные внутри проходки должны быть отделены друг от друга"
    lines = [line(body, 300 + 60 * k, 11, 13.2 if k == 1 else 11) for k in range(4)]
    title = line("СТМ(ТК,ЗК) 14-29-2009", 1000, 16, 11.4)
    small = line("Изм Лист докум Подп Дата", 1060, 9, 9)
    res = OcrResult([Paragraph(lines), Paragraph([small, title, small])], [])
    monkeypatch.setattr(ocr, "refine_sizes", lambda res: 0)     # высоты «букв» тут условные
    doc = pymupdf.open()
    ocr.build_text_page(doc, res, Image.new("RGB", (2480, 3508), "white"), dpi, shapes=False)
    sizes = {}
    for b in doc[0].get_text("dict")["blocks"]:
        for ln in b.get("lines", []):
            for sp in ln["spans"]:
                sizes.setdefault(round(sp["size"]), []).append(sp["text"])
    assert set(sizes) >= {11, 16} and 13 not in sizes
    assert any("14-29" in t for t in sizes[16])


def test_garbled_cad_sheet_and_margin_scribbles():
    sheet = {"frame": (280, 70, 2260, 3400), "body": (290, 80, 2250, 3000)}
    good = [Word(t, 400 + 120 * k, 500, 500 + 120 * k, 540, 95)
            for k, t in enumerate("Кабели расположенные внутри проходки должны быть отделены друг от друга".split())]
    cad = [Word(t, 400 + 120 * k, 500, 500 + 120 * k, 540, c)
           for k, (t, c) in enumerate([("600C-CL-60-U", 30), ("W1", 40), ("X6", 55), ("M6X6", 47), ("XE", 30),
                                        ("Bud", 60), ("пРУд", 50), ("ПСП6х6", 62), ("14", 70), ("8х6", 41),
                                        ("ТУ", 92), ("4218-012", 64)])]
    assert not ocr.body_garbled(sheet, OcrResult([Paragraph([Line((400, 500, 1800, 540), 540, 40, good)])], []))
    assert ocr.body_garbled(sheet, OcrResult([Paragraph([Line((400, 500, 1900, 540), 540, 40, cad)])], []))
    # «POG» в поле подшивки (номер подлинника от руки) — кусок скана, «Подп.» — остаётся
    margin = [Word("POG", 150, 3100, 260, 3140, 31), Word("Подп.", 150, 3200, 260, 3240, 95)]
    res = OcrResult([Paragraph([Line((150, 3100, 260, 3240), 3240, 40, margin)])], [])
    pics = ocr.margin_scribbles(res, sheet)
    assert len(pics) == 1 and pics[0][0] == 150
    assert [w.text for p in res.paragraphs for ln in p.lines for w in ln.words] == ["Подп."]


def test_sketch_of_straight_lines_in_cell_becomes_picture():
    # лоток/короб, нарисованный прямоугольниками, в ячейке «Пример»: его прямые — не таблица
    W, H = 2480, 3508
    hs = [(200, 900, 2300), (200, 1200, 2300), (200, 1500, 2300)]
    vs = [(200, 900, 1500), (800, 900, 1500), (2300, 900, 1500)]
    sketch_h = [(260, 950, 420), (260, 1150, 420), (460, 950, 620), (460, 1150, 620)]
    sketch_v = [(260, 950, 1150), (420, 950, 1150), (460, 950, 1150), (620, 950, 1150)]
    # во второй строке — короткие линии рядом с текстом (внутренняя сетка ячейки), их не трогаем
    grid_h = [(220, 1350, 780)]
    grid_v = [(500, 1210, 1490)]

    def draw(dr):
        for x0, y, x1 in sketch_h + grid_h:
            dr.line([(x0, y), (x1, y)], fill=0, width=3)
        for x, y0, y1 in sketch_v + grid_v:
            dr.line([(x, y0), (x, y1)], fill=0, width=3)
    prep, _ = _grid_prep((W, H), hs + sketch_h + grid_h, vs + sketch_v + grid_v, draw)
    words = [Word("Изолированные", 230, 1250, 480, 1290, 95), Word("провода", 520, 1250, 700, 1290, 94),
             Word("31", 300, 1160, 330, 1190, 40)]
    res = OcrResult([Paragraph([Line((230, 1160, 700, 1290), 1290, 40, words)])], [])
    n_before = len(prep.h_rules) + len(prep.v_rules)
    pics = ocr.sketch_cells(prep, res)
    assert len(pics) == 1
    x0, y0, x1, y1 = pics[0]
    assert 200 < x0 <= 260 and 900 < y0 <= 950 and 620 <= x1 < 800 and 1150 <= y1 < 1200
    assert len(prep.h_rules) + len(prep.v_rules) == n_before - 8      # прямые эскиза ушли в картинку


def test_table_outline_under_header_is_not_a_frame():
    # большая таблица под шапкой (E110, лист 313): углы с допуском сходятся, но это не рамка листа
    from app import furniture as fu
    doc = pymupdf.open()
    page = doc.new_page(width=595, height=842)
    page.draw_line((60, 78), (560, 78), width=0.7)          # верх таблицы продлён влево
    page.draw_line((71, 800), (552, 800), width=0.7)
    page.draw_line((71, 84), (71, 800), width=0.7)          # стороны начинаются чуть ниже верха
    page.draw_line((552, 84), (552, 800), width=0.7)
    page.insert_text((80, 120), "Федеральный закон от 30.03.1999 № 52-ФЗ", fontsize=9)
    assert fu.find_frame(fu.elements_from_fitz(page)) is None
    # рамка скана у краёв листа с теми же неровными углами — рамка
    doc2 = pymupdf.open()
    p2 = doc2.new_page(width=595, height=842)
    p2.draw_line((40, 36), (575, 36), width=0.7)
    p2.draw_line((68, 819), (575, 819), width=0.7)
    p2.draw_line((68, 42), (68, 819), width=0.7)
    p2.draw_line((575, 36), (575, 819), width=0.7)
    p2.insert_text((90, 120), "Текст листа", fontsize=9)
    assert fu.find_frame(fu.elements_from_fitz(p2)) is not None


@pytest.mark.skipif(not (ocr.tesseract_available() and ocr.available_languages()), reason="нет Tesseract")
def test_browser_flow_reads_vertical_text(tmp_path):
    # браузер: Tesseract.js даёт только hOCR страницы; повёрнутые надписи — вторым проходом
    # (apply_ocr → картинки → apply_ocr_more), как у локального Tesseract на сервере
    from app.converter import Conversion, ConvertOptions
    img = Image.new("L", (2480, 3508), 255)
    dr = ImageDraw.Draw(img)
    font = ImageFont.truetype(SANS, 42)
    for k, line in enumerate(["Проходки проводок через ограждающие строительные конструкции",
                              "Сборник типовых монтажных чертежей содержит монтажные чертежи",
                              "трубных, электрических и волоконно-оптических проводок"]):
        dr.text((400, 400 + 90 * k), line, font=font, fill=0)
    tmp = Image.new("L", (520, 70), 255)
    ImageDraw.Draw(tmp).text((5, 5), "Подп. и дата", font=font, fill=0)
    img.paste(tmp.rotate(90, expand=True), (120, 2000))
    buf = io.BytesIO()
    img.save(buf, format="PNG")
    doc = pymupdf.open()
    page = doc.new_page(width=595.28, height=841.89)
    page.insert_image(page.rect, stream=buf.getvalue())
    src = tmp_path / "scan.pdf"
    doc.save(src)
    conv = Conversion(src, ConvertOptions(), external_ocr=True)
    lang = ocr.resolve_lang("rus")
    assert conv.ocr_todo == [0]
    png = conv.prepare_ocr(0)
    jobs = conv.apply_ocr(0, ocr._run_tesseract(png, ["-l", lang, "--dpi", "300", "--psm", "3", "hocr"]))
    assert jobs                                               # повёрнутая надпись — второй проход
    conv.apply_ocr_more(0, [ocr._run_tesseract(j, ["-l", lang, "--dpi", "300", "--psm", "6", "hocr"]) for j in jobs])
    assert conv.ocr_done == [0]
    text = conv.work[0].get_text()
    assert "Подп. и дата" in text and "ограждающие" in text


# --------------------------------------------------------------------------- 14.12: выравнивание, подложка, мусор

def test_justified_paragraph_lines_end_on_one_edge(monkeypatch):
    # абзац «по ширине»: концы строк скана совпадают — в PDF строки тоже кончаются на одном крае,
    # и pdf2docx ставит выравнивание по ширине (раньше — «влево» с рваным краем)
    font = pymupdf.Font(fontfile=ocr.ocr_font_file())
    s = 72.0 / 300.0
    texts = ["Сборник типовых монтажных чертежей содержит монтаж-",
             "ные чертежи типовые конструкции и чертежи закладных",
             "конструкций для выполнения проходок проводок систем",
             "автоматизации."]
    edge = 2200.0
    lines = []
    for k, t in enumerate(texts):
        y = 400 + 60 * k
        ws, x = [], 300.0
        parts = t.split()
        natural = sum(font.text_length(p, fontsize=11) / s for p in parts)
        gap = (edge - 300 - natural) / max(1, len(parts) - 1) if k < 3 else font.text_length(" ", fontsize=11) / s
        for p in parts:
            wpx = font.text_length(p, fontsize=11) / s
            ws.append(Word(p, x, y - 35, x + wpx, y, 95))
            x += wpx + gap
        lines.append(Line((300, y - 35, ws[-1].x1, y + 8), y, 11 * ocr.X_SIZE_TO_PT / s, ws))
    par = Paragraph(lines)
    assert abs(ocr._justified_edge(par) - edge) < 2
    monkeypatch.setattr(ocr, "refine_sizes", lambda res: 0)
    doc = pymupdf.open()
    ocr.build_text_page(doc, OcrResult([par], []), Image.new("RGB", (2480, 3508), "white"), 300.0, shapes=False)
    rows: dict[int, float] = {}
    for x0, y0, x1, y1, text, *_ in doc[0].get_text("words"):
        key = round(y1 / 5)
        rows[key] = max(rows.get(key, 0.0), x1)        # видимый конец строки (без пробела)
    ends = [rows[k] for k in sorted(rows)]
    # строки абзаца — до одного края (строка с переносом — на ширину пробела дальше: в PDF у прочих
    # строк за последним словом стоит пробел, и для pdf2docx концы строк совпадают)
    assert len(ends) == 4 and abs(ends[1] - ends[2]) <= 1.0 and 0 <= ends[0] - ends[1] <= 3.5
    assert ends[3] < ends[0] - 100                                     # последняя — короткая


def test_halftone_dots_are_not_table_lines():
    # строка паспорта материала на серой растровой подложке: столбики точек — не линии таблицы
    img = Image.new("L", (1200, 400), 255)
    arr = np.asarray(img).copy()
    for y in range(150, 230, 4):
        for x in range(100, 1100, 4):
            arr[y:y + 2, x:x + 2] = 0
    img = Image.fromarray(arr)
    rules = ocr.detect_rules(img, 300.0)
    short_v = [r for r in rules.v if r[3] - r[1] < 120]
    assert short_v == []


def test_stamp_label_snap_does_not_join_neighbour_cells():
    # «№ докум. | Подп. | ata» — соседние графы, не «Подп. и дата»
    words = [Word("№", 129, 770, 138, 778, 88), Word("докум.", 141, 770, 170, 778, 91),
             Word("Подп.", 181, 770, 205, 778, 90), Word("ata", 222, 770, 236, 778, 84)]
    got = [w.text for w in ocr.snap_stamp_words(words)]
    assert got == ["№", "докум.", "Подп.", "Дата"]
    joined = [Word("Подгп.", 485, 780, 510, 788, 38), Word("и", 513, 780, 517, 788, 96),
              Word("дата", 520, 780, 539, 788, 96)]
    assert [w.text for w in ocr.snap_stamp_words(joined)] == ["Подп. и дата"]


def test_scan_junk_marks_and_short_noise_dropped():
    assert ocr._clean_word(Word("‚", 41, 592, 44, 598, 71)) is None
    assert ocr._clean_word(Word("И", 450, 640, 456, 648, 27)) is None
    assert ocr._clean_word(Word("и", 450, 640, 456, 648, 96)) is not None
    assert ocr._clean_word(Word("—", 450, 640, 470, 648, 96)) is not None
    assert ocr._clean_word(Word("7", 293, 599, 298, 607, 52)) is not None


def test_digits_and_short_words_not_italic_alone():
    from app.ocrstyle import ShapeStyler
    dark, ws = _render_words(["2.10.2001г.", "и", "от"], SANS)
    st = ShapeStyler(dark)
    assert all(st.italic_delta(w, "sans") is None for w in ws)


def test_vertical_text_read_across_is_not_giant_horizontal_text():
    # Tesseract сложил буквы повёрнутой графы «Инв. № дубл.» в «строку» 10×146 pt: её кегль
    # выходил 160 pt («Инв» буквами в пол-листа поверх чертежа). Такая строка — кусок скана.
    W, H = 2480, 3508
    img = Image.new("L", (W, H), 255)
    col = Line((160, 2190, 210, 2720), 2720, 600, [Word("Инв", 160, 2360, 215, 2430, 74),
                                                   Word("№", 165, 2310, 205, 2330, 87),
                                                   Word("библ", 160, 2190, 215, 2275, 58)])
    text = "Текст листа сборника типовых монтажных чертежей проходок".split()
    body = [Line((600, 400 + 70 * k, 2200, 450 + 70 * k), 450 + 70 * k, 40,
                 [Word(t, 600 + 200 * j, 400 + 70 * k, 780 + 200 * j, 450 + 70 * k, 95) for j, t in enumerate(text)])
            for k in range(8)]
    dr = ImageDraw.Draw(img)
    for ln in body:
        for w in ln.words:
            dr.rectangle((w.x0, w.y0 + 10, w.x1, w.y1), fill=0)
    doc = pymupdf.open()
    doc.new_page(width=595.28, height=841.89)
    prep = _prep(img)
    hocr_res = OcrResult([Paragraph(body), Paragraph([col])], [])
    import app.ocr as mod
    real = mod.parse_hocr
    try:
        mod.parse_hocr = lambda h: hocr_res
        mod.apply_hocr(doc, 0, prep, "<html/>")
    finally:
        mod.parse_hocr = real
    sizes = [sp["size"] for b in doc[0].get_text("dict")["blocks"] for ln in b.get("lines", []) for sp in ln["spans"]]
    assert sizes and max(sizes) < 20
    assert "Текст" in doc[0].get_text() and "библ" not in doc[0].get_text()


def test_drawing_reaching_into_stamp_does_not_turn_sheet_into_pictures():
    # рисунок, задевающий штамп сверху: картинками становятся только графы штампа, не лист над ним
    prep, img = _sheet_prep([1000, 1060, 1100])
    dr = ImageDraw.Draw(img)
    dr.rectangle((150, 300, 700, 1030), outline=0, width=3)       # чертёж заходит в штамп
    dr.text((100, 600), "Примечание к чертежу", font=ImageFont.truetype(SANS, 30), fill=0)
    sheet = ocr.sheet_layout(prep, OcrResult([Paragraph([Line((100, 1110, 190, 1125), 1125, 12, [
        Word("Изм.", 100, 1110, 140, 1125, 95), Word("Лист", 150, 1110, 190, 1125, 95)])])], []))
    note = Line((100, 600, 500, 640), 640, 30, [Word("Примечание", 100, 600, 300, 640, 95),
                                                Word("к", 310, 600, 330, 640, 95),
                                                Word("чертежу", 340, 600, 500, 640, 95)])
    res = OcrResult([Paragraph([note])], [])
    pics = ocr.stamp_images(res, prep, sheet, cad=False, graphics=[(150.0, 300.0, 700.0, 1030.0)])
    new = [p for p in pics if p != (150.0, 300.0, 700.0, 1030.0)]
    assert all(p[1] >= 995 for p in new)                        # ни одной «графы» над штампом
    assert "Примечание" in [w.text for p in res.paragraphs for ln in p.lines for w in ln.words]


# --------------------------------------------------------------------------- 9-я волна (СТМ, дек. 14)

def _col_res(tall=True):
    """Графа таблицы: строки «Открытая про- / … / осадочного шва»; в середине Tesseract склеил две
    строки в «слова»-мусор высотой в две строки."""
    lines = [Line((600, 1780, 900, 1820), 1815, 40, [Word("Открытая", 600, 1783, 800, 1820, 93),
                                                    Word("про-", 820, 1790, 880, 1820, 92)])]
    if tall:
        lines.append(Line((600, 1845, 960, 1925), 1900, 40, [Word("aa", 618, 1845, 720, 1924, 28),
                                                            Word("bene", 729, 1846, 828, 1924, 32)]))
    for k, y in enumerate((1950, 2005, 2060)):
        lines.append(Line((600, y, 900, y + 40), y + 35, 40, [Word("родки", 600, y, 760, y + 38, 91),
                                                             Word("без", 780, y, 860, y + 38, 92)]))
    lines.append(Line((600, 2110, 940, 2145), 2140, 40, [Word("осадочного", 600, 2111, 838, 2143, 92),
                                                        Word("шва", 856, 2112, 938, 2137, 96)]))
    body = [Line((1700, 1500 + 60 * k, 2200, 1540 + 60 * k), 1535 + 60 * k, 40,
                 [Word("Проходки", 1700, 1500 + 60 * k, 1900, 1540 + 60 * k, 95),
                  Word("одиночных", 1950, 1500 + 60 * k, 2200, 1540 + 60 * k, 95)]) for k in range(6)]
    return OcrResult([Paragraph(lines), Paragraph(body)], [])


def test_reread_box_is_whole_column_around_merged_lines():
    img = Image.new("L", (2480, 3508), 255)
    prep = _prep(img, v=[(1500, 1500, 1503, 2400)])
    boxes = ocr.reread_boxes(prep, _col_res())
    assert len(boxes) == 1
    x0, y0, x1, y1 = boxes[0]
    assert x0 < 600 and x1 > 938 and y0 < 1783 and y1 > 2143 and x1 < 1500   # графа целиком, не соседняя
    assert ocr.reread_boxes(prep, _col_res(tall=False)) == []


def test_reread_replaces_garbage_only_when_better():
    res = _col_res()
    box = (580, 1770, 980, 2160)
    good = [Line((600, 1850, 900, 1890), 1885, 40, [Word("ходка", 600, 1850, 720, 1890, 91),
                                                    Word("трубных", 730, 1850, 900, 1890, 96)]),
            Line((600, 1905, 900, 1945), 1940, 40, [Word("проводок", 600, 1905, 780, 1945, 95),
                                                    Word("через", 790, 1905, 900, 1945, 96)])]
    keep = [ln for ln in _col_res(tall=False).paragraphs[0].lines]
    good = keep[:1] + good + keep[1:]                       # новое чтение — вся графа
    bad = [Line((600, 1850, 900, 1890), 1885, 40, [Word("ee", 600, 1850, 720, 1890, 30)])]
    assert ocr.apply_reread(_col_res(), [box], [bad]) == 0
    assert ocr.apply_reread(res, [box], [good]) == 1
    texts = [w.text for p in res.paragraphs for ln in p.lines for w in ln.words]
    assert "aa" not in texts and "трубных" in texts and "Проходки" in texts


def test_phrase_far_from_line_baseline_sits_on_its_own_words():
    # строка Tesseract через графы с одной базовой линией: фрагмент правой графы — по низу своих слов
    img = Image.new("L", (1200, 600), 255)
    words = [Word("осадочного", 100, 200, 300, 232, 95), Word("шва", 320, 202, 400, 226, 96),
             Word("мируемых", 800, 230, 990, 265, 95), Word("пока-", 1000, 229, 1100, 254, 95)]
    res = OcrResult([Paragraph([Line((100, 200, 1100, 265), 226, 40, words)])], [])
    out = pymupdf.open()
    ocr.build_text_page(out, res, img, 300.0, v_rules=[(700, 150, 703, 400)], shapes=False)
    spans = {s["text"].strip(): s["origin"][1] for b in out[0].get_text("dict")["blocks"]
             for ln in b.get("lines", []) for s in ln["spans"]}
    s = 72 / 300
    assert abs(spans["осадочного шва"] - 226 * s) < 1.0
    assert abs(spans["мируемых пока-"] - 254 * s) < 1.0


def test_side_stamp_labels_count_for_sheet_and_duplicate_original_is_dubl():
    prep, _ = _sheet_prep([1000, 1060, 1100])
    res = OcrResult([Paragraph([Line((320, 1110, 400, 1125), 1125, 12, [Word("Дата", 320, 1110, 360, 1125, 95)])])], [])
    assert ocr.sheet_layout(prep, res) is None
    res.vertical = [ocr.VText("Инв. № подл.", 40, 1010, 60, 1140, 90, True, 12)]
    assert ocr.sheet_layout(prep, res) is not None
    vts = [ocr.VText("Инв. № подл.", 40, 700, 60, 820, 80, True, 12), ocr.VText("Инв. № подл.", 40, 1010, 60, 1140, 90, True, 12)]
    assert [v.text for v in ocr._side_label_order(vts)] == ["Инв. № дубл.", "Инв. № подл."]


def test_drawing_with_notes_below_is_one_picture_over_text():
    sheet = {"body": (100.0, 100.0, 2300.0, 3000.0)}
    notes = [Line((150, 1800 + 60 * k, 2200, 1840 + 60 * k), 1835 + 60 * k, 40,
                  [Word(t, 150 + 300 * j, 1800 + 60 * k, 400 + 300 * j, 1840 + 60 * k, 95)
                   for j, t in enumerate(("Уплотнение", "проема", "произвести", "раствором"))]) for k in range(6)]
    junk = [Line((300, 300, 900, 380), 370, 60, [Word("6006-1", 300, 300, 700, 380, 40)])]
    res = OcrResult([Paragraph(junk), Paragraph(notes)], [])
    graphics = [(200.0, 200.0, 1500.0, 1200.0), (1600.0, 300.0, 2200.0, 1500.0)]
    up = ocr.drawing_over_notes(sheet, graphics, res)
    assert up is not None and up[3] < 1800 and up[1] == 100.0
    assert ocr.drawing_over_notes(sheet, [], res) is None          # рисунков нет — это текст


def test_photo_with_paragraph_beside_it_floats():
    img = Image.new("L", (2480, 3508), 255)
    prep = _prep(img)
    photo = (280.0, 1900.0, 900.0, 2380.0)
    lines = [Line((960, 1900 + 50 * k, 2300, 1940 + 50 * k), 1935 + 50 * k, 40,
                  [Word("пожарную", 960, 1900 + 50 * k, 1200, 1940 + 50 * k, 95),
                   Word("безопасность", 1220, 1900 + 50 * k, 1550, 1940 + 50 * k, 95)]) for k in range(6)]
    res = OcrResult([Paragraph(lines)], [])
    assert ocr.floating_graphics(prep, res, [photo]) == [photo]


def test_empty_filler_row_paragraph_is_one_point():
    from app import docxfix
    from docx.oxml.ns import qn
    d = Document()
    t = d.add_table(rows=1, cols=1)
    tr = t._tbl.findall(qn("w:tr"))[0]
    trpr = tr.get_or_add_trPr()
    h = trpr.makeelement(qn("w:trHeight"), {qn("w:val"): "253", qn("w:hRule"): "atLeast"})
    trpr.append(h)
    docxfix._thin_filler_rows(t._tbl)
    sp = tr.find(f".//{qn('w:spacing')}")
    assert sp is not None and sp.get(qn("w:line")) == "20" and sp.get(qn("w:lineRule")) == "exact"


def test_floats_of_page_starting_with_table_anchor_before_it():
    from app.converter import place_drawings
    from docx.oxml.ns import qn
    d = Document()
    body = d.element.body
    for el in list(body):
        if el.tag != qn("w:sectPr"):
            body.remove(el)
    d.add_table(rows=1, cols=1)
    d.add_paragraph("")
    buf = io.BytesIO()
    Image.new("RGB", (4, 4), (0, 0, 0)).save(buf, format="PNG")
    assert place_drawings(d, {0: [((10.0, 10.0, 50.0, 50.0), buf.getvalue())]}, [0]) == 1
    first = [el for el in body if el.tag != qn("w:sectPr")][0]
    assert first.tag == qn("w:p") and first.find(f".//{qn('wp:anchor')}") is not None


def test_photo_pressed_to_sheet_frame_loses_its_own_edges_only():
    # фото у рамки листа: три его стороны — короткие линии, четвёртая — рамка; из них выходила
    # «ячейка» неправильной формы, и абзац справа от фото пропадал
    img = Image.new("L", (2480, 3508), 255)
    frame_l = (264.0, 190.0, 268.0, 3400.0)
    top, bottom, right = (266.0, 375.0, 815.0, 378.0), (266.0, 1054.0, 815.0, 1057.0), (813.0, 376.0, 817.0, 1056.0)
    prep = _prep(img, h=[(266.0, 188.0, 2380.0, 192.0), top, bottom], v=[frame_l, right, (2378.0, 190.0, 2382.0, 3400.0)])
    assert ocr.drop_picture_boxes(prep, [(273.0, 382.0, 810.0, 1050.0)]) == 3
    assert frame_l in prep.v_rules and top not in prep.h_rules and right not in prep.v_rules
    # фото в своей рамке (четыре короткие стороны) — рамка остаётся
    prep = _prep(img, h=[(400.0, 375.0, 900.0, 378.0), (400.0, 1054.0, 900.0, 1057.0)],
                 v=[(398.0, 376.0, 402.0, 1056.0), (898.0, 376.0, 902.0, 1056.0)])
    assert ocr.drop_picture_boxes(prep, [(405.0, 382.0, 895.0, 1050.0)]) == 0


def test_small_bullet_before_lowercase_item():
    words = [Word("©", 397, 1313, 412, 1328, 55), Word("огне-,", 440, 1310, 560, 1339, 86)]
    assert ocr._fix_bullet(words, 42)[0].text == "•"
    words = [Word("©", 397, 1300, 430, 1340, 90), Word("ООО", 470, 1300, 560, 1340, 96)]   # знак © в тексте
    assert ocr._fix_bullet(words, 42)[0].text == "•"     # перед прописной — как было
    words = [Word("©", 397, 1300, 430, 1340, 90), Word("ооо", 470, 1300, 560, 1340, 96)]
    assert ocr._fix_bullet(words, 42)[0].text == "©"


def test_text_outside_table_cells_is_not_lost(tmp_path):
    # линии: рамка листа и края фото у рамки — справа от фото «ячейки» нет; абзац там не пропадает
    from app.textfix import install_patches
    from pdf2docx import Converter
    install_patches()
    doc = pymupdf.open()
    page = doc.new_page(width=595, height=842)
    for a, b in (((64, 48), (571, 48)), ((64, 48), (64, 811)), ((571, 48), (571, 811)), ((64, 811), (571, 811)),
                 ((64, 90), (196, 90)), ((64, 253), (196, 253)), ((196, 90), (196, 253)),
                 ((64, 300), (571, 300))):
        page.draw_line(a, b, color=(0, 0, 0), width=1)
    page.insert_text((130, 75), "Двухкомпонентный компаунд", fontsize=12, fontname="helv")
    for k in range(5):
        page.insert_text((210, 120 + 17 * k), f"Line {k} of the description text right of the photo", fontsize=10, fontname="helv")
    src, dst = tmp_path / "p.pdf", tmp_path / "p.docx"
    doc.save(src)
    cv = Converter(str(src))
    cv.convert(str(dst))
    cv.close()
    text = "\n".join(p.text for t in Document(dst).tables for row in t.rows for c in row.cells for p in c.paragraphs)
    text += "\n".join(p.text for p in Document(dst).paragraphs)
    assert all(f"Line {k} of the description" in text for k in range(5))


def test_title_page_bold_measured_against_document_stroke():
    # титул: все строки — жирные заголовки; по самому листу «обычная» толщина — жирная, и жирным не
    # выходило ничего. С толщиной обычного текста по документу заголовки — жирные
    bold = "/usr/share/fonts/truetype/liberation/LiberationSans-Bold.ttf"
    texts = ["МОНТАЖНЫЕ ЧЕРТЕЖИ", "ЭЛЕКТРИЧЕСКИЕ ПРОВОДКИ", "СИСТЕМ АВТОМАТИЗАЦИИ", "ПРОХОДКИ ПРОВОДОК"]
    dark, ws = _render_words(texts, bold, size=50)
    gray = Image.fromarray(np.where(dark, 0, 255).astype(np.uint8))
    lines = [([w], 46.0) for w in ws]
    ink = ocr.InkAnalyzer(gray, gray.convert("RGB"))
    ink.calibrate(lines)
    assert ink.weak and all(ink.ratio_words([w], 46.0) < ocr.BOLD_RATIO for w in ws)
    dark_r, ws_r = _render_words(["обычный текст абзаца листа"] * 4, SANS, size=50)
    gray_r = Image.fromarray(np.where(dark_r, 0, 255).astype(np.uint8))
    reg = ocr.InkAnalyzer(gray_r, gray_r.convert("RGB"))
    reg.calibrate([([w], 46.0) for w in ws_r])
    ink = ocr.InkAnalyzer(gray, gray.convert("RGB"))
    ink.fallback_r = reg.ref_r
    ink.calibrate(lines)
    assert all(ink.ratio_words([w], 46.0) >= ocr.BOLD_RATIO for w in ws)


def test_hole_cell_in_merged_table_keeps_its_text(tmp_path):
    # таблица из Word (лист 250 текстовой части E110-0038): позицию графы pdf2docx счёл
    # объединённой, хотя её никто не накрывает, и «Расходомер электромагнитный» пропадал.
    # Фикстура — только геометрия границ и строк этого листа, текст заменён метками
    import json
    import re
    from pathlib import Path
    from app.textfix import install_patches
    from pdf2docx import Converter
    install_patches()
    data = json.loads((Path(__file__).parent / "samples" / "hole_cell_table.json").read_text())
    doc = pymupdf.open()
    page = doc.new_page(width=data["page"][0], height=data["page"][1])
    for r in data["rects"]:
        page.draw_rect(pymupdf.Rect(*r), color=None, fill=(0, 0, 0), width=0)
    font = pymupdf.Font(fontfile=SANS)
    tw = pymupdf.TextWriter(page.rect)
    for k, (x, y, size, n) in enumerate(data["spans"]):
        tw.append((x, y), (f"w{k} " + "x" * max(0, n - 4))[:max(n, 3)], font=font, fontsize=size)
    tw.write_text(page)
    src, dst = tmp_path / "t.pdf", tmp_path / "t.docx"
    doc.save(src)
    cv = Converter(str(src))
    cv.convert(str(dst))
    cv.close()
    d = Document(dst)
    text = " ".join(c.text for t in d.tables for row in t.rows for c in row.cells) + " ".join(p.text for p in d.paragraphs)
    assert len(set(re.findall(r"w\d+", text))) == len(data["spans"])
