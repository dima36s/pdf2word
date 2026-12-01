"""Колонтитулы Word из оформления листа (см. app/furniture.py).

* band_pass — разбор pdf2docx только областей оформления (фильтры app/regionfix.py): на каждую
  страницу — отдельный python-docx Document;
* prepare — содержимое такого документа для колонтитула: без служебных пустых абзацев и разрывов
  разделов, картинки — по отпечатку (привязываются к части колонтитула при вставке);
* floating_table — боковой штамп: «плавающая» таблица в точных координатах листа;
* frame_paragraph — рамка листа (векторный прямоугольник за текстом);
* page_fields — номер листа в штампе → поле PAGE (Word сам пронумерует листы);
* attach — вставка по разделам; одинаковые колонтитулы соседних листов связываются
  («Как в предыдущем разделе»), поэтому правка шапки или штампа меняет все листы сразу.
"""
from __future__ import annotations

import copy
import re
import hashlib
import io
import logging
from dataclasses import dataclass, field

from lxml import etree

log = logging.getLogger(__name__)

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
A = "http://schemas.openxmlformats.org/drawingml/2006/main"
V = "urn:schemas-microsoft-com:vml"
WP = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
W10 = "urn:schemas-microsoft-com:office:word"
IMG_KEY = "{urn:pdf2word}img"          # временный атрибут: отпечаток картинки до привязки к части


def w(tag: str) -> str:
    return f"{{{W}}}{tag}"


def twips(pt: float) -> str:
    return str(int(round(pt * 20)))


@dataclass
class Band:
    elements: list                       # элементы w:p / w:tbl
    images: dict[str, bytes] = field(default_factory=dict)


# --------------------------------------------------------------------------- разбор областей

BAND_CHUNK = 12      # листов за один проход pdf2docx: память — на пачку, а не на весь документ


def band_pass(fitz_doc, cfg: dict, specs: dict, progress=None) -> dict:
    """{номер страницы: (Band, [bbox таблиц верхнего уровня])} для областей из specs.

    Листы разбираются пачками по BAND_CHUNK, и от каждого сразу остаётся только готовое
    содержимое колонтитула (prepare): документ Word на каждый лист 300-страничного тома занимал
    гигабайты. progress(done, total) — после каждой пачки."""
    from docx import Document
    from pdf2docx.page.Page import Page
    from pdf2docx.page.Pages import Pages

    from .regionfix import regions
    from .textfix import parse_page_safely

    out: dict = {}
    if not specs:
        return out
    ids = sorted(specs)
    with regions(fitz_doc, specs):
        for start in range(0, len(ids), BAND_CHUNK):
            chunk = set(ids[start:start + BAND_CHUNK])
            pages = Pages()
            pages.reset([Page(id=i, skip_parsing=i not in chunk) for i in range(fitz_doc.page_count)])
            try:
                pages.parse(fitz_doc, **cfg)
            except Exception as exc:
                log.warning("header/footer pass failed on pages %s: %s", sorted(chunk), exc)
                continue
            for page in pages:
                if page.skip_parsing:
                    continue
                try:
                    parse_page_safely(page, cfg)
                    d = Document()
                    page.make_docx(d)
                    tables = [tuple(b.bbox) for section in page.sections for column in section
                              for b in column.blocks if b.is_table_block]
                    band = prepare(d)
                    try:
                        lift = logo_beside_text(page)
                        if lift is not None:
                            merge_logo_and_text(band.elements, lift, d)
                    except Exception:
                        log.debug("logo and text kept stacked", exc_info=True)
                    out[page.id] = (band, tables)
                except Exception as exc:
                    log.warning("header/footer pass failed on page %s: %s", page.id + 1, exc)
            if progress:
                progress(min(start + BAND_CHUNK, len(ids)), len(ids))
    return out


def _plain_text(el) -> str:
    return "".join(t.text or "" for t in el.iter(w("t")))


def logo_beside_text(page) -> dict | None:
    """Шифр справа от логотипа на высоте логотипа (шапка «логотип | шифр»).

    pdf2docx ставит их в одну строку, только если низ каждого ниже середины другого
    (Element.in_same_row); шифр, прижатый к верху логотипа, уходит под него отдельным абзацем, а
    линия под шапкой — ещё ниже. В одной строке шифр стоит на её базовой линии — у низа логотипа.
    → {"text", "lift": на сколько пунктов низ шифра выше низа логотипа, "rule": отступ линии под
    шапкой от низа логотипа или None, "stacked": pdf2docx разнёс их по абзацам} или None."""
    from pdf2docx.image.ImageSpan import ImageSpan

    blocks = [b for section in page.sections for column in section for b in column.blocks
              if b.is_text_block]

    def parts(b):
        spans = [s for line in b.lines for s in line.spans]
        return ([s for s in spans if isinstance(s, ImageSpan)],
                [s for s in spans if not isinstance(s, ImageSpan) and s.text.strip()])

    def hint(img_box, text_box, text, stacked, block):
        x1, top, bottom = img_box[2], img_box[1], img_box[3]
        if bottom - top < 15 or text_box[0] < x1:
            return None
        if text_box[1] < top - 2 or text_box[3] > bottom + 2:
            return None
        lift = bottom - text_box[3]
        if lift < 3:
            return None          # и так у низа логотипа
        return {"text": text.strip(), "lift": lift, "stacked": stacked,
                "rule": getattr(block, "_p2w_rule_anchor_gap", None)}

    logos, texts = [], []
    for b in blocks:
        imgs, spans = parts(b)
        if len(imgs) == 1 and not spans:
            logos.append(imgs[0].bbox)
        elif spans and not imgs:
            if len(b.lines) == 1:
                texts.append(b)
        elif len(imgs) == 1:     # pdf2docx уже поставил их в одну строку
            box = (min(s.bbox[0] for s in spans), min(s.bbox[1] for s in spans),
                   max(s.bbox[2] for s in spans), max(s.bbox[3] for s in spans))
            found = hint(imgs[0].bbox, box, "".join(s.text for s in spans), False, b)
            if found:
                return found
    for img in logos:
        for t in texts:
            found = hint(img, t.bbox, t.text, True, t)
            if found:
                return found
    return None


RPR_AFTER_POSITION = ("sz", "szCs", "highlight", "u", "effect", "bdr", "shd", "fitText",
                      "vertAlign", "rtl", "cs", "em", "lang", "eastAsianLayout", "specVanish", "oMath")


def _raise_run(r, half_points: int) -> None:
    rpr = r.find(w("rPr"))
    if rpr is None:
        rpr = etree.Element(w("rPr"))
        r.insert(0, rpr)
    old = rpr.find(w("position"))
    if old is not None:
        rpr.remove(old)
    el = etree.Element(w("position"), {w("val"): str(half_points)})
    for name in RPR_AFTER_POSITION:
        nxt = rpr.find(w(name))
        if nxt is not None:
            nxt.addprevious(el)
            return
    rpr.append(el)


def _ppr_insert(ppr, el, before: tuple[str, ...]) -> None:
    for name in before:
        nxt = ppr.find(w(name))
        if nxt is not None:
            nxt.addprevious(el)
            return
    ppr.append(el)


def merge_logo_and_text(elements: list, hint: dict, src_doc) -> bool:
    """Шифр — в строку логотипа (через табуляцию) и поднят до своей высоты на листе
    (hint — logo_beside_text). → изменено ли."""
    text = hint["text"]
    for i, el in enumerate(elements):
        if el.tag != w("p"):
            continue
        inline = next(el.iter(f"{{{WP}}}inline"), None)
        if inline is None:
            continue
        own = _plain_text(el).strip()
        if own and own != text and not own.endswith(text):
            return False
        try:
            img_h = int(inline.find(f"{{{WP}}}extent").get("cy")) / 12700.0
        except (AttributeError, TypeError, ValueError):
            return False
        if hint["stacked"]:
            if own or i + 1 >= len(elements):
                return False
            nxt = elements[i + 1]
            if nxt.tag != w("p") or next(nxt.iter(f"{{{WP}}}inline"), None) is not None \
                    or _plain_text(nxt).strip() != text:
                return False
            ppr, nppr = el.find(w("pPr")), nxt.find(w("pPr"))
            if ppr is None:
                ppr = etree.Element(w("pPr"))
                el.insert(0, ppr)
            jc = nppr.find(w("jc")) if nppr is not None else None
            ind = nppr.find(w("ind")) if nppr is not None else None

            def ind_tw(attr: str) -> int:
                try:
                    return int(float(ind.get(w(attr), "0"))) if ind is not None else 0
                except ValueError:
                    return 0
            if jc is not None and jc.get(w("val")) in ("right", "end"):
                sec = src_doc.sections[0]
                width = int((sec.page_width - sec.left_margin - sec.right_margin) / 635)
                tab = ("right", width - ind_tw("right"))
            else:
                tab = ("left", ind_tw("left"))
            if tab[1] <= 0:
                return False
            tabs = etree.Element(w("tabs"))
            etree.SubElement(tabs, w("tab"), {w("val"): tab[0], w("pos"): str(tab[1])})
            old = ppr.find(w("tabs"))
            if old is not None:
                ppr.remove(old)
            _ppr_insert(ppr, tabs, ("suppressAutoHyphens", "kinsoku", "wordWrap", "overflowPunct",
                                    "topLinePunct", "autoSpaceDE", "autoSpaceDN", "bidi",
                                    "adjustRightInd", "snapToGrid", "spacing", "ind", "jc"))
            bdr = nppr.find(w("pBdr")) if nppr is not None else None
            if bdr is not None:
                bdr = copy.deepcopy(bdr)
                bottom = bdr.find(w("bottom"))
                if bottom is not None:
                    try:
                        space = float(bottom.get(w("space"), "0")) - hint["lift"]
                    except ValueError:
                        space = 0.0
                    if hint.get("rule") is not None:
                        space = hint["rule"]
                    bottom.set(w("space"), str(max(0, min(31, round(space)))))
                old = ppr.find(w("pBdr"))
                if old is not None:
                    ppr.remove(old)
                _ppr_insert(ppr, bdr, ("shd", "tabs"))
            tab_run = etree.SubElement(el, w("r"))
            etree.SubElement(tab_run, w("tab"))
            moved = [c for c in nxt if c.tag != w("pPr")]
            for c in moved:
                el.append(c)
            elements.remove(nxt)
        else:
            moved = []
            seen = False
            for c in el:
                if c.tag == w("r") and c.find(w("tab")) is not None:
                    seen = True
                    continue
                if seen and c.tag == w("r"):
                    moved.append(c)
            if not moved:
                return False
        runs = [r for c in moved for r in ([c] if c.tag == w("r") else c.iter(w("r")))]
        sizes = []
        for r in runs:
            sz = r.find(f"{w('rPr')}/{w('sz')}")
            try:
                sizes.append(int(sz.get(w("val"))) / 2.0 if sz is not None else 11.0)
            except (TypeError, ValueError):
                sizes.append(11.0)
        size = max(sizes or [11.0])
        lift = min(hint["lift"] + 0.2 * size, img_h - 1.4 * size)
        if lift >= 1:
            for r in runs:
                _raise_run(r, int(round(2 * lift)))
        return True
    return False


def copy_band(band: Band) -> Band:
    """Своя копия содержимого: одна и та же шапка ставится на много листов, а при вставке её
    элементы дополняются (боковой штамп, рамка, номер листа)."""
    return Band([copy.deepcopy(el) for el in band.elements], dict(band.images))


# --------------------------------------------------------------------------- подготовка содержимого

def _is_empty_paragraph(p) -> bool:
    if p.tag != w("p"):
        return False
    if any((t.text or "").strip() for t in p.iter(w("t"))):
        return False
    for tag in ("drawing", "pict", "object", "fldSimple", "fldChar"):
        if next(p.iter(w(tag)), None) is not None:
            return False
    return True


def _make_tiny(p) -> None:
    ppr = p.find(w("pPr"))
    if ppr is None:
        ppr = etree.Element(w("pPr"))
        p.insert(0, ppr)
    sp = ppr.find(w("spacing"))
    if sp is None:
        sp = etree.Element(w("spacing"))
        ind = ppr.find(w("ind"))
        (ind.addprevious(sp) if ind is not None else ppr.append(sp))
    for k, v in (("before", "0"), ("after", "0"), ("line", "20"), ("lineRule", "exact")):
        sp.set(w(k), v)
    for attr in ("beforeLines", "afterLines", "beforeAutospacing", "afterAutospacing"):
        sp.attrib.pop(w(attr), None)


def _zero_space_before(p) -> None:
    ppr = p.find(w("pPr"))
    if ppr is None:
        return
    sp = ppr.find(w("spacing"))
    if sp is not None:
        sp.set(w("before"), "0")
        for attr in ("beforeLines", "beforeAutospacing"):
            sp.attrib.pop(w(attr), None)


def _section_layout(sp) -> tuple[str, list[int]]:
    """(тип начала, ширины колонок в twips) по w:sectPr раздела pdf2docx."""
    if sp is None:
        return "nextPage", []
    t = sp.find(w("type"))
    kind = t.get(w("val"), "nextPage") if t is not None else "nextPage"
    cols = sp.find(w("cols"))
    try:
        num = int(cols.get(w("num"), "1")) if cols is not None else 1
    except ValueError:
        num = 1
    if num < 2:
        return kind, []
    widths = [int(float(c.get(w("w"), "0"))) for c in cols.findall(w("col"))]
    if len(widths) != num or not all(widths):
        size, mar = sp.find(w("pgSz")), sp.find(w("pgMar"))
        try:
            text = int(size.get(w("w"))) - int(mar.get(w("left"))) - int(mar.get(w("right")))
        except (AttributeError, TypeError, ValueError):
            text = 9000
        widths = [text // num] * num
    return kind, widths


def _has_content(elems) -> bool:
    return any(el.tag == w("tbl") or any((t.text or "").strip() for t in el.iter(w("t")))
               or next(el.iter(f"{{{WP}}}inline"), None) is not None for el in elems)


def _layout_table(chunks: list[list], widths: list[int]):
    """Блоки рядом — таблица без границ в одну строку (в колонтитуле разделов с колонками нет)."""
    tbl = etree.SubElement(etree.Element(w("body")), w("tbl"))
    pr = etree.SubElement(tbl, w("tblPr"))
    etree.SubElement(pr, w("tblW"), {w("w"): str(sum(widths)), w("type"): "dxa"})
    etree.SubElement(pr, w("tblLayout"), {w("type"): "fixed"})
    borders = etree.SubElement(pr, w("tblBorders"))
    for side in ("top", "left", "bottom", "right", "insideH", "insideV"):
        etree.SubElement(borders, w(side), {w("val"): "nil"})
    mar = etree.SubElement(pr, w("tblCellMar"))
    for side in ("left", "right"):
        etree.SubElement(mar, w(side), {w("w"): "0", w("type"): "dxa"})
    grid = etree.SubElement(tbl, w("tblGrid"))
    for width in widths:
        etree.SubElement(grid, w("gridCol"), {w("w"): str(width)})
    tr = etree.SubElement(tbl, w("tr"))
    gap = 0
    for k, width in enumerate(widths):
        tc = etree.SubElement(tr, w("tc"))
        tcpr = etree.SubElement(tc, w("tcPr"))
        etree.SubElement(tcpr, w("tcW"), {w("w"): str(width), w("type"): "dxa"})
        # блоки по центру строки (название организации — по середине логотипа), а интервал под
        # последним абзацем — отступ до текста ниже — выносится за таблицу
        etree.SubElement(tcpr, w("vAlign"), {w("val"): "center"})
        for el in chunks[k] if k < len(chunks) else []:
            tc.append(el)
        while len(tc) > 1 and tc[-1].tag == w("p") and not _has_content([tc[-1]]):
            tc.remove(tc[-1])                # пустые абзацы-отступы в конце колонки
        last = tc[-1] if len(tc) > 1 else None
        if last is not None and last.tag == w("p"):
            sp = last.find(f"{w('pPr')}/{w('spacing')}")
            if sp is not None:
                try:
                    gap = max(gap, int(float(sp.get(w("after"), "0"))))
                except ValueError:
                    pass
                sp.set(w("after"), "0")
        if tc[-1].tag != w("p"):
            etree.SubElement(tc, w("p"))     # ячейка Word кончается абзацем
    _rule_to_table_bottom(tbl, pr)
    if gap <= 20:
        return [tbl]
    spacer = etree.Element(w("p"))
    ppr = etree.SubElement(spacer, w("pPr"))
    etree.SubElement(ppr, w("spacing"), {w("before"): str(gap - 20), w("after"): "0", w("line"): "20",
                                         w("lineRule"): "exact"})
    return [tbl, spacer]


def _rule_to_table_bottom(tbl, tblpr) -> None:
    """Линия под шапкой «логотип | шифр» на всю ширину — нижняя граница каждой колонки
    (vectorfix._attach_orphan_rules); в таблице это одна нижняя граница таблицы, иначе линия
    рвётся на куски по ширине абзацев."""
    cells = [tc for tc in tbl.iter(w("tc")) if _has_content(list(tc))]
    if len(cells) < 2:
        return
    found = []
    for tc in cells:
        paras = [p for p in tc if p.tag == w("p") and _has_content([p])]
        bottom = paras[-1].find(f"{w('pPr')}/{w('pBdr')}/{w('bottom')}") if paras else None
        if bottom is None:
            return
        found.append(bottom)
    borders = tblpr.find(w("tblBorders"))
    if borders is None:
        return
    old = borders.find(w("bottom"))
    new = etree.Element(w("bottom"), {k: v for k, v in found[0].attrib.items()})
    new.set(w("space"), "0")
    if old is not None:
        borders.replace(old, new)
    else:
        borders.append(new)
    try:
        space = min(float(b.get(w("space"), "0")) for b in found)     # pt: от низа блока до линии
    except ValueError:
        space = 0.0
    if space >= 1.0:
        mar = tblpr.find(w("tblCellMar"))
        if mar is not None:          # порядок по схеме: top, left, bottom, right
            el = etree.Element(w("bottom"), {w("w"): str(int(space * 20)), w("type"): "dxa"})
            right = mar.find(w("right"))
            if right is not None:
                right.addprevious(el)
            else:
                mar.append(el)
    for bottom in found:
        pbdr = bottom.getparent()
        pbdr.remove(bottom)
        if len(pbdr) == 0:
            pbdr.getparent().remove(pbdr)


def _columns_as_tables(elements: list) -> list:
    """pdf2docx раскладывает блоки рядом (логотип и название организации) по колонкам — разделам
    «с новой колонки». В колонтитуле разделов нет: колонки шли бы друг под другом, поэтому они
    становятся таблицей без границ."""
    sections, current = [], []
    for el in elements:
        current.append(el)
        sp = el.find(f"{w('pPr')}/{w('sectPr')}") if el.tag == w("p") else None
        if sp is not None:
            sections.append((current, sp))
            current = []
    if current:
        sections.append((current, None))
    groups: list[tuple[list[int], list[list]]] = []
    for elems, sp in sections:
        kind, widths = _section_layout(sp)
        if widths and kind == "nextColumn" and groups and groups[-1][0]:
            groups[-1][1].append(elems)
        else:
            groups.append((widths, [elems]))
    out: list = []
    for widths, chunks in groups:
        if widths and len(chunks) == len(widths) and sum(1 for c in chunks if _has_content(c)) >= 2:
            out.extend(_layout_table(chunks, widths))
        else:
            for c in chunks:
                out.extend(c)
    return out


def prepare(src_doc, floating: list | None = None) -> Band:
    """Содержимое тела документа src_doc → элементы для колонтитула."""
    body = src_doc.element.body
    band = Band([])
    for el in body:
        if el.tag in (w("p"), w("tbl")):
            band.elements.append(copy.deepcopy(el))
    original = {id(el) for el in band.elements if el.tag == w("tbl")}
    try:
        band.elements = _columns_as_tables(band.elements)
    except Exception:
        log.debug("header columns kept as is", exc_info=True)
    for el in band.elements:
        for sp in list(el.iter(w("sectPr"))):
            sp.getparent().remove(sp)
        for br in list(el.iter(w("br"))):
            if br.get(w("type")) == "column":
                br.getparent().remove(br)
        for hl in list(el.iter(w("hyperlink"))):
            parent = hl.getparent()
            idx = parent.index(hl)
            for child in list(hl):
                parent.insert(idx, child)
                idx += 1
            parent.remove(hl)
        for node, attr in [(b, f"{{{R}}}embed") for b in el.iter(f"{{{A}}}blip")] + \
                          [(i, f"{{{R}}}id") for i in el.iter(f"{{{V}}}imagedata")]:
            rid = node.get(attr)
            try:
                blob = src_doc.part.related_parts[rid].blob
            except Exception:
                continue
            key = hashlib.sha1(blob).hexdigest()
            band.images[key] = blob
            node.attrib.pop(attr, None)
            node.set(IMG_KEY, f"{attr}|{key}")
    from .docxfix import fix_table_grids
    for el in band.elements:
        fix_table_grids(el)
    while band.elements and _is_empty_paragraph(band.elements[0]):
        band.elements.pop(0)
    while band.elements and _is_empty_paragraph(band.elements[-1]):
        band.elements.pop()
    # служебный абзац-отступ pdf2docx, к которому привязаны картинки (подписи в штампе): картинки
    # стоят по координатам листа, а отступ в сотни пунктов раздул бы колонтитул на всю страницу
    for el in band.elements:
        if el.tag != w("p") or any((t.text or "").strip() for t in el.iter(w("t"))):
            break
        if next(el.iter(f"{{{WP}}}inline"), None) is not None:
            break       # картинка в строке (логотип) занимает высоту абзаца — его не сжимать
        _make_tiny(el)
    if band.elements and band.elements[0].tag == w("p"):
        _zero_space_before(band.elements[0])
    if floating:
        # таблицы-раскладки колонок в pdf2docx не было — у них нет координат
        tables = [el for el in band.elements if el.tag == w("tbl") and id(el) in original]
        for tbl, bbox in zip(tables, floating):
            floating_table(tbl, bbox)
    return band


def floating_table(tbl, bbox) -> None:
    """Таблица в точных координатах листа (не влияет на поток текста колонтитула)."""
    tblpr = tbl.find(w("tblPr"))
    if tblpr is None:
        tblpr = etree.Element(w("tblPr"))
        tbl.insert(0, tblpr)
    for tag in ("tblpPr", "tblOverlap", "jc", "tblInd"):
        old = tblpr.find(w(tag))
        if old is not None:
            tblpr.remove(old)
    pos = etree.Element(w("tblpPr"))
    for k, v in (("leftFromText", "0"), ("rightFromText", "0"), ("topFromText", "0"), ("bottomFromText", "0"),
                 ("vertAnchor", "page"), ("horzAnchor", "page"),
                 ("tblpX", twips(bbox[0])), ("tblpY", twips(bbox[1]))):
        pos.set(w(k), v)
    overlap = etree.Element(w("tblOverlap"))
    overlap.set(w("val"), "overlap")
    style = tblpr.find(w("tblStyle"))
    at = 1 if style is not None else 0
    tblpr.insert(at, pos)
    tblpr.insert(at + 1, overlap)


def textbox_paragraph(elements, bbox):
    """Абзац-якорь с надписью VML в точных координатах листа и без обтекания.

    Плавающая таблица в колонтитуле — препятствие: Word и LibreOffice заставляют текст страницы её
    обтекать, и таблица спецификации, задевшая боковой штамп хоть на долю пункта, уезжала на
    следующую страницу. Надпись без обтекания ничему не мешает.
    """
    p = tiny_paragraph()
    x0, y0, x1, y1 = bbox
    r = etree.SubElement(p, w("r"))
    rpr = etree.SubElement(r, w("rPr"))
    etree.SubElement(rpr, w("sz")).set(w("val"), "2")
    pict = etree.SubElement(r, w("pict"))
    rect = etree.SubElement(pict, f"{{{V}}}rect", nsmap={"v": V, "w10": W10})
    rect.set("style", (
        f"position:absolute;margin-left:{x0:.2f}pt;margin-top:{y0:.2f}pt;"
        f"width:{x1 - x0 + 2:.2f}pt;height:{y1 - y0 + 2:.2f}pt;z-index:251659264;"
        "mso-position-horizontal:absolute;mso-position-horizontal-relative:page;"
        "mso-position-vertical:absolute;mso-position-vertical-relative:page"))
    rect.set("filled", "f")
    rect.set("stroked", "f")
    box = etree.SubElement(rect, f"{{{V}}}textbox")
    box.set("inset", "0,0,0,0")
    content = etree.SubElement(box, w("txbxContent"))
    for el in elements:
        if el.tag == w("tbl"):
            tblpr = el.find(w("tblPr"))
            if tblpr is not None:
                for tag in ("tblpPr", "tblOverlap", "jc", "tblInd"):
                    old = tblpr.find(w(tag))
                    if old is not None:
                        tblpr.remove(old)
        content.append(el)
    if not len(content) or content[-1].tag != w("p"):
        content.append(tiny_paragraph())
    wrap = etree.SubElement(rect, f"{{{W10}}}wrap")
    wrap.set("type", "none")
    wrap.set("anchorx", "page")
    wrap.set("anchory", "page")
    return p


def tiny_paragraph():
    p = etree.Element(w("p"))
    ppr = etree.SubElement(p, w("pPr"))
    sp = etree.SubElement(ppr, w("spacing"))
    for k, v in (("before", "0"), ("after", "0"), ("line", "20"), ("lineRule", "exact")):
        sp.set(w(k), v)
    rpr = etree.SubElement(ppr, w("rPr"))
    etree.SubElement(rpr, w("sz")).set(w("val"), "2")
    return p


def frame_paragraph(frame, width: float = 1.0):
    """Абзац-якорь с рамкой листа: прямоугольник VML за текстом, координаты от края листа."""
    p = tiny_paragraph()
    x0, y0, x1, y1 = frame
    r = etree.SubElement(p, w("r"))
    rpr = etree.SubElement(r, w("rPr"))
    etree.SubElement(rpr, w("sz")).set(w("val"), "2")
    pict = etree.SubElement(r, w("pict"))
    rect = etree.SubElement(pict, f"{{{V}}}rect", nsmap={"v": V, "w10": W10})
    rect.set("style", (
        f"position:absolute;margin-left:{x0:.2f}pt;margin-top:{y0:.2f}pt;"
        f"width:{x1 - x0:.2f}pt;height:{y1 - y0:.2f}pt;z-index:-251657216;"
        "mso-position-horizontal:absolute;mso-position-horizontal-relative:page;"
        "mso-position-vertical:absolute;mso-position-vertical-relative:page"))
    rect.set("filled", "f")
    rect.set("strokecolor", "black")
    rect.set("strokeweight", f"{width:.2f}pt")
    wrap = etree.SubElement(rect, f"{{{W10}}}wrap")
    wrap.set("anchorx", "page")
    wrap.set("anchory", "page")
    return p


# --------------------------------------------------------------------------- номер листа

_NUMBER_IN_TEXT = re.compile(r"\d{1,4}")
PAGE_TEXT_MAX = 40       # символов: «- 1/9 -», «Страница 3 из 9», «Лист 2» — короткие


def _digit_runs(elements):
    """(число, w:t, (начало, конец)) для чисел колонтитула: целиком в w:t («3») или внутри короткой
    надписи («- 1/9 -», «Страница 3 из 9»)."""
    for el in elements:
        for t in el.iter(w("t")):
            raw = t.text or ""
            if t.getparent() is None or t.getparent().tag != w("r"):
                continue
            text = raw.strip()
            if text.isdigit() and len(text) <= 4:
                start = raw.index(text)
                # « 1 » — пробелы вокруг номера остаются текстом, иначе поле съест их
                yield int(text), t, (None if raw == text else (start, start + len(text)))
            elif len(text) <= PAGE_TEXT_MAX and sum(c.isalpha() for c in text) <= 12:
                for m in _NUMBER_IN_TEXT.finditer(raw):
                    yield int(m.group()), t, (m.start(), m.end())


def _split_run(t, span: tuple[int, int]):
    """Разрезать w:r на «до числа», «число», «после» (новые w:r — с тем же оформлением);
    вернуть w:t с числом."""
    xml_space = "{http://www.w3.org/XML/1998/namespace}space"
    run = t.getparent()
    raw = t.text or ""
    a, b = span
    before, num, after = raw[:a], raw[a:b], raw[b:]

    def clone(text: str):
        r = etree.Element(w("r"))
        rpr = run.find(w("rPr"))
        if rpr is not None:
            r.append(copy.deepcopy(rpr))
        tt = etree.SubElement(r, w("t"))
        tt.text = text
        tt.set(xml_space, "preserve")
        return r, tt

    if before:
        t.text = before
        t.set(xml_space, "preserve")
        num_run, num_t = clone(num)
        run.addnext(num_run)
        anchor = num_run
    else:
        t.text = num
        num_t, anchor = t, run
    if after:
        tail, _ = clone(after)
        anchor.addnext(tail)
    return num_t


def page_fields(contents: dict[int, dict[str, Band]]) -> int | None:
    """Номер листа, совпадающий с номером страницы (со сдвигом), → поле PAGE.
    contents: {номер страницы (0…): {'header'|'footer': Band}}. Возвращает номер первого листа."""
    pages = sorted(contents)
    if len(pages) < 2:
        return None
    votes: dict[int, int] = {}
    for pid in pages:
        seen = set()
        for kind in ("footer", "header"):
            band = contents[pid].get(kind)
            if band is None:
                continue
            for n, _, _ in _digit_runs(band.elements):
                seen.add(n - (pid + 1))
        for k in seen:
            votes[k] = votes.get(k, 0) + 1
    if not votes:
        return None
    k, support = max(votes.items(), key=lambda kv: (kv[1], -abs(kv[0])))
    if support < max(2, round(0.6 * len(pages))):
        return None
    for pid in pages:
        target = pid + 1 + k
        done = False
        for kind in ("footer", "header"):
            band = contents[pid].get(kind)
            if band is None or done:
                continue
            for n, t, span in list(_digit_runs(band.elements)):
                if n == target:
                    if span is not None:
                        t = _split_run(t, span)
                        if t is None:
                            continue
                    run = t.getparent()
                    fld = etree.Element(w("fldSimple"))
                    fld.set(w("instr"), " PAGE ")
                    run.addprevious(fld)
                    fld.append(run)
                    done = True
                    break
    return pages[0] + 1 + k


# --------------------------------------------------------------------------- вставка в разделы

def _canonical(band: Band | None) -> bytes:
    if band is None or not band.elements:
        return b""
    parts = []
    for el in band.elements:
        el = copy.deepcopy(el)
        for fld in el.iter(w("fldSimple")):      # результат поля PAGE на каждом листе свой
            for t in fld.iter(w("t")):
                t.text = "#"
        parts.append(etree.tostring(el))
    return b"".join(parts)


def _bind_images(elements, images: dict[str, bytes], part) -> None:
    cache: dict[str, str] = {}
    for el in elements:
        for node in list(el.iter()):
            mark = node.attrib.pop(IMG_KEY, None) if isinstance(node.tag, str) else None
            if not mark:
                continue
            attr, key = mark.split("|", 1)
            if key not in cache:
                rid, _ = part.get_or_add_image(io.BytesIO(images[key]))
                cache[key] = rid
            node.set(attr, cache[key])
        etree.cleanup_namespaces(el)


def _fill(hf, band: Band | None) -> None:
    root = hf._element
    for child in list(root):
        root.remove(child)
    elements = [copy.deepcopy(el) for el in band.elements] if band else []
    if elements:
        _bind_images(elements, band.images, hf.part)
    if not elements or elements[-1].tag != w("p"):
        elements.append(tiny_paragraph())
    for el in elements:
        root.append(el)


def attach(page_sections: list, contents: dict[int, dict[str, Band]],
           distances: dict[int, dict[str, float]]) -> int:
    """page_sections: [(номер страницы, python-docx Section первого раздела страницы)].
    Возвращает число созданных колонтитулов."""
    from docx.shared import Pt

    made = 0
    prev = {"header": None, "footer": None}
    for pid, section in page_sections:
        bands = contents.get(pid, {})
        for kind in ("header", "footer"):
            band = bands.get(kind)
            canon = _canonical(band)
            hf = section.header if kind == "header" else section.footer
            if prev[kind] is None and not canon:
                continue                       # колонтитулов ещё не было — оставляем пустым
            if canon == prev[kind]:
                hf.is_linked_to_previous = True
                continue
            hf.is_linked_to_previous = False
            _fill(hf, band)
            prev[kind] = canon
            made += 1
        dist = distances.get(pid, {})
        if "header" in dist:
            section.header_distance = Pt(max(0.0, dist["header"]))
        if "footer" in dist:
            section.footer_distance = Pt(max(0.0, dist["footer"]))
        for kind in ("header", "footer"):
            if prev[kind] is not None and not _canonical(bands.get(kind)):
                _fit_empty_into_margin(section, kind)
    return made


def _fit_empty_into_margin(section, kind: str) -> None:
    """Пустой колонтитул (лист без шапки среди листов с шапкой) — внутрь поля страницы.

    Даже пустой абзац колонтитула в 1 pt, стоящий ниже поля (расстояние 36 pt при поле 15 pt у
    листов А3 со штампом), сдвигает текст листа вниз на разницу, и плотно заполненный лист
    переезжает на следующую страницу.
    """
    from docx.shared import Pt

    margin = section.top_margin if kind == "header" else section.bottom_margin
    dist = section.header_distance if kind == "header" else section.footer_distance
    if margin is None:
        return
    limit = max(0, int(margin) - int(Pt(2)))
    if dist is None or int(dist) > limit:
        if kind == "header":
            section.header_distance = limit
        else:
            section.footer_distance = limit


def set_start_page(section, number: int) -> None:
    sect = section._sectPr
    el = sect.find(w("pgNumType"))
    if el is None:
        el = etree.Element(w("pgNumType"))
        sect.insert_element_before(el, "w:cols", "w:formProt", "w:vAlign", "w:noEndnote", "w:titlePg",
                                   "w:textDirection", "w:bidi", "w:rtlGutter", "w:docGrid",
                                   "w:printerSettings", "w:sectPrChange")
    el.set(w("start"), str(number))
