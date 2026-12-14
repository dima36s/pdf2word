"""Конвейер конвертации PDF → DOCX.

    открыть (пароль) → определить сканы → OCR сканов → pdf2docx (с исправлениями из textfix)
    → постобработка DOCX (шрифты, метаданные)

Функция convert_pdf синхронная и тяжёлая — её запускают в отдельном процессе (см. tasks.py).
"""
from __future__ import annotations

import copy
import io
import logging
import os
import re
import tempfile
import statistics
import time
import zipfile
from dataclasses import asdict, dataclass, field
from pathlib import Path
from typing import Callable

from . import ocr
from .regionfix import regions
from .pdftools import (ConversionError, classify_page, editable_copy, find_background_panels, open_pdf,
                       parse_page_range, remove_background_panels, squeezes_spaces)
from .textfix import install_patches, parse_page_safely

log = logging.getLogger(__name__)

ProgressFn = Callable[[float, str], None]

# Свободные шрифты в PDF (LibreOffice, Linux) → метрически совместимые шрифты Word
FONT_MAP = {
    "Liberation Serif": "Times New Roman",
    "LiberationSerif": "Times New Roman",
    "Tinos": "Times New Roman",
    "Times": "Times New Roman",
    "Times-Roman": "Times New Roman",
    "TimesNewRomanPSMT": "Times New Roman",
    "Liberation Sans": "Arial",
    "LiberationSans": "Arial",
    "Arimo": "Arial",
    "Helvetica": "Arial",
    "ArialMT": "Arial",
    "Liberation Mono": "Courier New",
    "LiberationMono": "Courier New",
    "Cousine": "Courier New",
    "Courier": "Courier New",
    "CourierNewPSMT": "Courier New",
    "Carlito": "Calibri",
    "Caladea": "Cambria",
    "OpenSymbol": "Arial",
    "GlyphLessFont": "Times New Roman",
}

# Параметры pdf2docx (поверх значений по умолчанию)
PARSE_SETTINGS = {
    "ignore_page_error": True,
    "multi_processing": False,
    "debug": False,
    # Word рисует линию таблицы кусками по ячейкам, на стыках — зазоры до 0,7 pt. С допуском
    # по умолчанию (0,5) границы «не сходятся» и весь лист спецификации становился одной ячейкой.
    "connected_border_tolerance": 1.5,
}


@dataclass
class ConvertOptions:
    password: str | None = None
    pages: str | None = None        # «1-3, 5»; пусто — все
    ocr: str = "auto"               # auto — распознавать сканы; off — оставить сканы картинками
    ocr_lang: str | None = None     # «rus+eng»
    title: str | None = None        # заголовок в свойствах DOCX


@dataclass
class ConvertStats:
    pages_total: int = 0
    pages_converted: int = 0
    ocr_pages: int = 0
    tables: int = 0
    images: int = 0
    headers: int = 0                # колонтитулов из шапки/штампа листа
    xlsx_sheets: int = 0            # листов в выгрузке Excel (0 — не выгружали или нечего)
    seconds: float = 0.0
    warnings: list[str] = field(default_factory=list)

    def to_dict(self) -> dict:
        return asdict(self)


BODY_CHUNK = 24     # листов за один проход pdf2docx по телу документа


class _PageErrorCollector(logging.Handler):
    """Собирает ошибки отдельных страниц из логов pdf2docx (он их пропускает и продолжает)."""

    def __init__(self) -> None:
        super().__init__(level=logging.ERROR)
        self.pages: list[int] = []

    def emit(self, record: logging.LogRecord) -> None:
        m = re.search(r"Ignore page (\d+)", record.getMessage())
        if m:
            self.pages.append(int(m.group(1)))


def _noop(_p: float, _s: str) -> None:
    pass


INK_DOC_PAGES = 3          # листов с надёжной толщиной обычного текста — есть с чем сравнить титул


class Conversion:
    """Конвертация по шагам. На сервере всё делает convert_pdf(); в браузерной версии шаги
    вызываются из JavaScript, потому что распознавание сканов там выполняет Tesseract.js:

        conv = Conversion(src, opts, external_ocr=True)
        for i in conv.ocr_todo:
            png = conv.prepare_ocr(i)          # картинка страницы → JS → hOCR
            conv.apply_ocr(i, hocr)
        stats = conv.finish(dst)
    """

    def __init__(self, src: Path, opts: ConvertOptions, progress: ProgressFn = _noop,
                 external_ocr: bool = False):
        install_patches()
        self.t0 = time.monotonic()
        self.src, self.opts, self.progress = Path(src), opts, progress
        self.stats = ConvertStats()
        self._prepared: dict[int, ocr.PreparedScan] = {}
        self._pending: dict[int, tuple] = {}       # браузер: листы, ждущие второго прохода OCR
        self.ocr_geometry: dict[int, ocr.ScanGeometry] = {}     # для текстового слоя PDF
        self.scan_stats: dict[int, dict] = {}                     # рисунки и слова распознанных листов
        progress(1, "Открываю документ")
        self.doc = open_pdf(src, opts.password)
        self.work = self.doc
        try:
            self.stats.pages_total = self.doc.page_count
            self.indices = parse_page_range(opts.pages, self.doc.page_count)
            self.targets = self.indices if self.indices is not None else list(range(self.doc.page_count))
            self.stats.pages_converted = len(self.targets)
            progress(3, "Анализирую страницы")
            self.kinds = {i: classify_page(self.doc[i]) for i in self.targets}
        except BaseException:
            self.close()
            raise
        scans = [i for i in self.targets if self.kinds[i] in ("scan", "ocred", "vector")]
        vector = [i for i in scans if self.kinds[i] == "vector"]
        if vector:
            pages = ", ".join(str(i + 1) for i in vector[:10]) + ("…" if len(vector) > 10 else "")
            self.stats.warnings.append(f"Текст нарисован линиями (шрифт САПР), страницы распознаны как сканы: {pages}.")
        self.ocr_todo: list[int] = []
        self.ocr_done: list[int] = []      # распознанные листы (собраны заново из текста)
        if scans and opts.ocr != "off":
            if external_ocr or ocr.tesseract_available():
                self.ocr_todo = scans
            else:
                self.stats.warnings.append("Распознавание текста (OCR) на этом сервере отключено — "
                                           "отсканированные страницы вставлены как изображения.")
        elif scans:
            self.stats.warnings.append(f"Найдено отсканированных страниц: {len(scans)}. "
                                       "Они вставлены как изображения (распознавание выключено).")

    # ------------------------------------------------------------------ OCR
    def _ensure_work(self):
        if self.work is self.doc:
            self.work = editable_copy(self.doc)
        return self.work

    def run_ocr(self) -> None:
        """Распознавание всех сканов локальным Tesseract (серверная версия)."""
        if not self.ocr_todo:
            return
        lang = ocr.resolve_lang(self.opts.ocr_lang)
        work = self._ensure_work()
        for k, i in enumerate(self.ocr_todo):
            self.progress(5 + 40 * k / len(self.ocr_todo),
                          f"Распознаю текст: страница {i + 1} из {self.doc.page_count}")
            try:
                if ocr.ocr_replace_page(work, i, lang, geometry=self.ocr_geometry, stats=self.scan_stats,
                                        stroke_r=self._doc_stroke_r()):
                    self.stats.ocr_pages += 1
                    self.ocr_done.append(i)
            except ocr.OcrError as exc:
                log.warning("OCR failed on page %s: %s", i + 1, exc)
                self.ocr_failed(i)
        self._rebuild_weak_ink(lang)

    def _rebuild_weak_ink(self, lang: str) -> None:
        """Листы, где жирность не с чем сравнить (титул: строк мало, почти все — жирные заголовки),
        собираются заново с толщиной обычного текста по остальным листам документа."""
        r = self._doc_stroke_r()
        if r is None:
            return
        inks = {i: st.get("ink") for i, st in self.scan_stats.items() if i in self.ocr_done and st.get("ink")}
        for i, (ref_r, weak, used) in inks.items():
            if not weak or used or (ref_r is not None and ref_r <= ocr.INK_FALLBACK_OVER * r):
                continue
            try:
                ocr.ocr_replace_page(self.work, i, lang, stats=self.scan_stats, stroke_r=r, src=self.doc[i])
            except Exception:
                log.warning("page %s not rebuilt with document stroke", i + 1, exc_info=True)

    def _doc_stroke_r(self) -> float | None:
        """Толщина обычного текста по распознанным листам (в долях кегля) или None — листов мало."""
        strong = [st["ink"][0] for i, st in self.scan_stats.items()
                  if i in self.ocr_done and st.get("ink") and st["ink"][0] and not st["ink"][1]]
        return statistics.median(strong) if len(strong) >= INK_DOC_PAGES else None

    def prepare_ocr(self, i: int) -> bytes:
        """Браузер: подготовить страницу (наклон, линии таблиц) и вернуть PNG для Tesseract.js."""
        prep = ocr.prepare_scan(self.doc[i], detect_orientation=False)
        self._prepared[i] = prep
        return ocr.scan_png(prep)

    def apply_ocr(self, i: int, hocr: bytes | str) -> list[bytes]:
        """Браузер: собрать страницу из hOCR, полученного от Tesseract.js. Если на листе есть
        повёрнутые надписи (боковой штамп, заголовки граф), номера в штампе или куски текста,
        прочитанные мусором (строки соседних граф склеились), возвращает картинки для второго
        прохода Tesseract.js (psm 6) — тогда лист собирает apply_ocr_more; иначе []."""
        prep = self._prepared.pop(i)
        if prep.geometry is not None:
            self.ocr_geometry[i] = prep.geometry
        vjob, boxes, cjob, rboxes, rjob = None, [], None, [], None
        try:
            res = ocr.parse_hocr(hocr)
            cands = ocr.vertical_candidates(prep, res)
            if cands:
                vjob = ocr.vertical_job(prep, cands, ocr._body_char_px(res, prep.dpi))
            boxes = ocr.stamp_number_boxes(prep, res)
            if boxes:
                cjob = ocr.cells_job(prep, boxes)
            # куски, прочитанные мусором (строки соседних граф склеились), — заново по одному
            rboxes = ocr.reread_boxes(prep, res)
            if rboxes:
                rjob = ocr.cells_job(prep, rboxes)
        except Exception:
            log.warning("page %s: second OCR pass not prepared", i + 1, exc_info=True)
            vjob, boxes, cjob, rboxes, rjob = None, [], None, [], None
        jobs = [ocr._png(sheet) for _up, sheet, _rows in vjob.sheets] if vjob else []
        if cjob is not None:
            jobs.append(ocr._png(cjob[0]))
        if rjob is not None:
            jobs.append(ocr._png(rjob[0]))
        if not jobs:
            self._build_ocr_page(i, prep, hocr)
            return []
        self._pending[i] = (prep, hocr, vjob, boxes, cjob, rboxes, rjob)
        return jobs

    def apply_ocr_more(self, i: int, hocrs: list) -> None:
        """Браузер: второй проход — hOCR картинок apply_ocr (по порядку; None — не распознано)."""
        prep, hocr, vjob, boxes, cjob, rboxes, rjob = self._pending.pop(i)
        hocrs = list(hocrs or [])
        n = len(vjob.sheets) if vjob else 0
        vertical, reader, reread = [], None, None
        try:
            if vjob is not None:
                vertical = ocr.vertical_from_hocr(vjob, (hocrs + [None] * n)[:n])
            k = n
            if cjob is not None:
                if len(hocrs) > k and hocrs[k]:
                    got = ocr.cells_from_hocr(prep, cjob[1], hocrs[k])
                    table = {tuple(round(v) for v in b): words for b, words in zip(boxes, got)}

                    def reader(bs):
                        return [table.get(tuple(round(v) for v in b), []) for b in bs]
                k += 1
            if rjob is not None and len(hocrs) > k and hocrs[k]:
                reread = (rboxes, ocr.reread_from_hocr(prep, rjob[1], hocrs[k]))
        except Exception:
            log.warning("page %s: second OCR pass not applied", i + 1, exc_info=True)
        self._build_ocr_page(i, prep, hocr, vertical, reader, reread)

    def _build_ocr_page(self, i: int, prep, hocr, vertical=None, reader=None, reread=None) -> None:
        try:
            # браузер: листы идут по порядку — толщина обычного текста по уже собранным листам
            if ocr.apply_hocr(self._ensure_work(), i, prep, hocr, vertical=vertical, stats=self.scan_stats,
                              reader=reader, reread=reread, stroke_r=self._doc_stroke_r()):
                self.stats.ocr_pages += 1
                self.ocr_done.append(i)
        except Exception as exc:
            log.warning("OCR apply failed on page %s: %s", i + 1, exc)
            self.ocr_failed(i)

    def write_searchable_pdf(self, dst: Path) -> int:
        """PDF «с поиском»: выбранные листы как были, у распознанных сканов — невидимый текст поверх
        (поиск, выделение и копирование, как после OCR в PDF24 или сканере). Возвращает число листов
        с текстом; 0 — распознанных сканов нет, файл не создаётся."""
        done = set(i for i in self.ocr_done if self.kinds.get(i) != "ocred")   # у «ocred» текст уже есть
        dst.unlink(missing_ok=True)
        if not done:
            return 0
        import pymupdf
        font = pymupdf.Font(fontfile=ocr.ocr_font_file())
        out = pymupdf.open()
        n = 0
        try:
            for i in self.targets:
                out.insert_pdf(self.doc, from_page=i, to_page=i)
                if i in done:
                    try:
                        if ocr.add_text_layer(out[-1], self.work[i], self.ocr_geometry.get(i), font):
                            n += 1
                    except Exception:
                        log.warning("text layer not added on page %s", i + 1, exc_info=True)
            if n:
                try:
                    out.subset_fonts()
                except Exception:
                    log.debug("font subsetting skipped", exc_info=True)
                out.save(dst, garbage=3, deflate=True)
        finally:
            out.close()
        return n

    def ocr_failed(self, i: int) -> None:
        self._prepared.pop(i, None)
        self._pending.pop(i, None)
        self.stats.warnings.append(f"Страница {i + 1}: не удалось распознать текст, вставлена картинкой.")

    # ------------------------------------------------------------------ основной разбор
    def finish(self, dst: Path, xlsx_dst: Path | None = None) -> ConvertStats:
        """Собирает DOCX в dst; с xlsx_dst — ещё и таблицы с текстом в Excel (app/xlsxexport.py)."""
        from pdf2docx import Converter  # импорт здесь: тяжёлый
        from pdf2docx.page.Pages import Pages

        stats, progress, doc, opts = self.stats, self.progress, self.doc, self.opts
        warnings_before = list(stats.warnings)

        # номера страниц на распознанных листах — одной надписью в одном месте (потом — в колонтитул)
        if len(self.ocr_done) >= 3:
            try:
                ocr.normalize_page_numbers(self.work, sorted(self.ocr_done))
            except Exception:
                log.exception("page numbers of scanned pages not normalized")

        # фоновые плашки
        panels = {}
        for i in self.targets:
            if self.kinds[i] == "text":
                try:
                    if found := find_background_panels(doc[i]):
                        panels[i] = found
                except Exception:
                    log.warning("panel detection failed on page %s", i + 1)
        if panels:
            work = self._ensure_work()
            for i, rects in panels.items():
                try:
                    remove_background_panels(work[i], rects)
                except Exception:
                    log.warning("panel removal failed on page %s", i + 1)

        # pdf2docx
        base = 45 if self.ocr_todo else 5
        progress(base, "Анализирую структуру документа")
        cv = Converter.__new__(Converter)       # используем уже открытый (и расшифрованный) документ
        cv.filename_pdf = str(self.src)
        cv.password = ""
        cv._fitz_doc = self.work
        cv._pages = Pages()
        cfg = {**cv.default_settings, **PARSE_SETTINGS}

        collector = _PageErrorCollector()
        logging.getLogger().addHandler(collector)
        made: list[int] = []
        pictured: set[int] = set()       # листы, ушедшие картинкой целиком
        plan = None
        try:
            # оформление (шапка, штамп): до 15 % хода; тело — пачками по BODY_CHUNK листов,
            # чтобы память шла на пачку, а не на весь том (315 листов — 3 ГБ без этого)
            plan = self._plan_furniture(cfg, base, base + (95 - base) * 0.15)
            from docx import Document
            docx = Document()
            start = base + (95 - base) * 0.15
            targets = list(self.targets)
            for c0 in range(0, len(targets), BODY_CHUNK):
                chunk = targets[c0:c0 + BODY_CHUNK]
                done = start + (95 - start) * c0 / len(targets)
                step = (95 - start) * len(chunk) / len(targets)
                progress(done, f"Разбираю страницы {chunk[0] + 1}–{chunk[-1] + 1} из {self.doc.page_count}")
                cv.load_pages(pages=chunk)
                with regions(self.work, plan.body_specs if plan else {}):
                    try:
                        cv.parse_document(**cfg)
                    except Exception as exc:  # пачка целиком — по одной странице, чтобы найти виноватую
                        log.warning("pages %s–%s parse error: %s", chunk[0] + 1, chunk[-1] + 1, exc)
                        self._parse_one_by_one(cv, chunk, cfg, collector)
                    to_parse = [p for p in cv.pages if not p.skip_parsing]
                    failed = set()
                    for k, page in enumerate(to_parse):
                        progress(done + step * 0.6 * k / max(len(to_parse), 1), f"Разбираю страницу {page.id + 1}")
                        try:
                            parse_page_safely(page, cfg)
                        except Exception as exc:  # одна страница не должна валить весь документ
                            log.warning("page %s parse error: %s", page.id + 1, exc)
                            collector.pages.append(page.id + 1)
                            failed.add(page.id)
                # неразобранный лист — тоже на своё место (картинкой), иначе он пропадал из документа
                ready = [p for p in cv.pages if p.finalized or p.id in failed]
                for k, page in enumerate(ready):
                    progress(done + step * (0.6 + 0.4 * k / len(ready)), f"Собираю Word: страница {page.id + 1}")
                    mark = _body_mark(docx)
                    try:
                        if page.id in failed:
                            raise ConversionError("страница не разобрана")
                        page.make_docx(docx)
                        made.append(page.id)
                    except Exception as exc:
                        log.warning("page %s make_docx error: %s", page.id + 1, exc)
                        collector.pages.append(page.id + 1)
                        # недоделанный лист (раздел без части текста) убирается, на его место —
                        # лист PDF картинкой: ни текст листа не теряется, ни разделы не сбиваются
                        _body_rollback(docx, mark)
                        try:
                            _picture_page(docx, self.doc[page.id])
                            made.append(page.id)
                            pictured.add(page.id)
                            if plan is not None:
                                plan.pages.pop(page.id, None)      # штамп — уже на картинке
                        except Exception:
                            log.exception("page %s not added as picture", page.id + 1)
                            _body_rollback(docx, mark)
                cv._pages.reset([])        # разобранная пачка больше не нужна
            if not made:
                raise ConversionError("Не удалось разобрать ни одной страницы документа.")
        finally:
            logging.getLogger().removeHandler(collector)

        if collector.pages:
            bad = ", ".join(str(p) for p in sorted(set(collector.pages)))
            stats.warnings.append(f"Не удалось полностью перенести страницы: {bad}.")

        progress(96, "Сохраняю документ")
        _finalize_docx(docx, title=opts.title)
        try:
            from .docxfix import set_compatibility_mode
            # пробелы в строках по ширине Word сжимал → режим Word 2013+, иначе строки длиннее, чем в PDF
            set_compatibility_mode(docx, 14 if squeezes_spaces(doc, self.targets) is False else 15)
        except Exception:
            log.exception("compatibility mode not set")
        try:
            _merge_column_sections(docx)
        except Exception:
            log.exception("column section merge failed")
        try:
            from .docxfix import improve_structure
            improve_structure(docx)   # заголовки → стили Word, содержание с отточием
        except Exception:
            log.exception("structure post-processing failed")
        floats: dict[int, list] = {}
        if plan and plan.drawings:
            for pid, item in plan.drawings.items():
                floats.setdefault(pid, []).append(item)
        for pid, st in getattr(self, "scan_stats", {}).items():
            if st.get("floats") and pid in made and pid not in pictured:
                floats.setdefault(pid, []).extend(st["floats"])     # подписи поверх строк скана
        if floats:
            try:
                place_drawings(docx, floats, made)
            except Exception:
                log.exception("drawing sheets not placed")
        if plan:
            try:
                stats.headers = self._attach_furniture(docx, plan, made)
            except Exception:
                # шапка и штамп уже убраны из текста страниц — без колонтитулов они бы пропали,
                # поэтому документ собирается заново по-старому
                log.exception("header/footer attach failed, converting again without them")
                self._furniture_off = True
                stats.warnings[:] = warnings_before
                stats.headers = 0
                return self.finish(dst, xlsx_dst)
        try:
            from .docxfix import fit_pages
            # листы, восстановленные со скана: каждая строка — свой абзац с отступом, переносы в
            # Word чуть другие — запас больше (отступы между строками есть откуда забрать)
            scans = {k for k, pid in enumerate(made) if pid in getattr(self, "scan_stats", {})}
            fit_pages(docx, {k: FIT_SCAN_SAFETY for k in scans})   # лист PDF — одна страница Word
        except Exception:
            log.exception("page fitting failed")
        dst = Path(dst)
        dst.parent.mkdir(parents=True, exist_ok=True)
        fd, tmp_name = tempfile.mkstemp(suffix=".docx", dir=dst.parent)
        os.close(fd)
        tmp = Path(tmp_name)
        try:
            docx.save(tmp)
            stats.tables, stats.images = _postprocess_docx(tmp)
            os.replace(tmp, dst)
        finally:
            tmp.unlink(missing_ok=True)

        if xlsx_dst is not None:
            progress(99, "Выгружаю таблицы в Excel")
            stats.xlsx_sheets = export_xlsx(dst, Path(xlsx_dst), [i + 1 for i in made])

        stats.seconds = round(time.monotonic() - self.t0, 2)
        progress(100, "Готово")
        return stats

    # ------------------------------------------------------------------ колонтитулы
    @staticmethod
    def _parse_one_by_one(cv, chunk: list[int], cfg: dict, collector: "_PageErrorCollector") -> None:
        """Разбор пачки упал на какой-то странице — разбираем по одной; сбойная пропускается
        (её номер попадёт в предупреждение), остальные переносятся."""
        from pdf2docx.page.Page import Page
        from pdf2docx.page.Pages import Pages

        n = cv.fitz_doc.page_count
        good = {}
        for i in chunk:
            one = Pages()
            one.reset([Page(id=j, skip_parsing=j != i) for j in range(n)])
            try:
                one.parse(cv.fitz_doc, **cfg)
                good[i] = one[i]
            except Exception as exc:
                log.warning("page %s raw parse error: %s", i + 1, exc)
                collector.pages.append(i + 1)
        cv._pages.reset([good.get(j) or Page(id=j, skip_parsing=True) for j in range(n)])

    def _plan_furniture(self, cfg: dict, base: float, until: float | None = None) -> "_FurniturePlan | None":
        """Шапка, штампы и рамка листа → отдельные проходы pdf2docx для колонтитулов (app/furniture.py)."""
        from . import furniture as fu
        from . import geometry as geo
        from . import headers
        from .regionfix import Spec

        if getattr(self, "_furniture_off", False):
            return None
        done = set(getattr(self, "ocr_done", ()))
        eligible = [i for i in self.targets if (self.kinds[i] == "text" or i in done) and not self.work[i].rotation]
        if not eligible:
            return None
        try:
            elems = [fu.elements_from_fitz(self.work[i]) for i in eligible]
            stats = getattr(self, "scan_stats", {})
            found = fu.detect(elems, [bool((stats.get(i) or {}).get("drawing")) for i in eligible])
        except Exception:
            log.warning("page furniture detection failed", exc_info=True)
            return None
        for i, pe, f in zip(eligible, elems, found):
            self._scan_sheet_bands(i, pe, f)
        plan = _FurniturePlan()
        for i, pe, f in zip(eligible, elems, found):
            if not f.empty or f.frame is not None:
                plan.pages[i] = (pe, f)
        if not plan.pages:
            return None
        self.progress(base, "Переношу шапку и штамп в колонтитулы")

        def inside(e, boxes):
            return any(geo.contains(b, e.bbox, 1.5) for b in boxes)

        for i, (pe, f) in plan.pages.items():
            # общие поля тела и колонтитулов: по всему содержимому, кроме бокового штампа (он
            # «плавающий») — тогда ни у текста, ни у шапки не будет отрицательных отступов
            content = [e for e in pe.elems if not inside(e, list(f.sides) + list(f.drop))]
            if content:
                x0, x1 = min(e.bbox[0] for e in content), max(e.bbox[2] for e in content)
                if f.frame is not None and i in getattr(self, "scan_stats", {}):
                    # скан: всё содержимое листа — в рамке; пятна и пыль за ней не должны
                    # раздвигать поля (иначе строки в Word выходят за правую линию рамки)
                    x0, x1 = max(x0, f.frame[0] - 1.5), min(x1, f.frame[2] + 1.5)
                plan.lr[i] = (min(72.0, round(max(x0, 0.0), 1)), min(72.0, round(max(pe.width - x1 - 1.0, 0.0), 1)))
            else:
                plan.lr[i] = None

        def boxes_of(f, kind):
            if kind == "header":
                return [f.header] if f.header else []
            if kind == "footer":
                return [f.footer] if f.footer else []
            return list(f.sides)

        until = base if until is None else until
        for n_kind, kind in enumerate(("header", "footer", "side")):
            specs, alias, seen = {}, {}, {}
            for i, (pe, f) in plan.pages.items():
                boxes = boxes_of(f, kind)
                if not boxes:
                    continue
                inner = sorted((e.kind, e.text, tuple(round(v) for v in e.bbox)) for e in pe.elems if inside(e, boxes))
                sig = (round(pe.width), round(pe.height), tuple(boxes), tuple(inner), plan.lr[i])
                if sig in seen:          # одинаковая шапка на многих листах — разбираем один раз
                    alias[i] = seen[sig]
                    continue
                seen[sig] = i
                # боковой штамп стоит левее рамки и вставляется «плавающим» — общие поля ему не нужны
                # (с ними pdf2docx отбросил бы его как содержимое за полем страницы)
                specs[i] = Spec(keep=boxes, frame=f.frame, lr_margin=None if kind == "side" else plan.lr[i],
                                frame_mode="touched" if kind == "footer" else "drop")
            lo = base + (until - base) * n_kind / 3
            hi = base + (until - base) * (n_kind + 1) / 3

            def band_progress(done: int, total: int, lo=lo, hi=hi) -> None:
                self.progress(lo + (hi - lo) * done / max(total, 1), "Переношу шапку и штамп в колонтитулы")

            try:
                res = headers.band_pass(self.work, cfg, specs, band_progress)
            except Exception:
                log.warning("%s pass failed", kind, exc_info=True)
                res = {}
            for i, j in alias.items():
                if j in res:
                    res[i] = res[j]
            plan.bands[kind] = res

        for i, (pe, f) in plan.pages.items():
            ok_h = bool(f.header) and i in plan.bands["header"]
            ok_f = bool(f.footer) and i in plan.bands["footer"]
            ok_s = bool(f.sides) and i in plan.bands["side"]
            exclude = ([f.header] if ok_h else []) + ([f.body_footer or f.footer] + list(f.drop) if ok_f else []) \
                + (list(f.sides) if ok_s else [])
            if ok_f:
                try:
                    hide = [b for b in ([f.footer] + list(f.sides) + ([f.header] if f.header else [])) if b]
                    area = fu.drawing_body(self.work[i], f)
                    if area is not None:
                        plan.drawings[i] = (area, render_drawing(self.work[i], area, hide))
                        exclude.append(area)    # тело листа — одна картинка, pdf2docx его не разбирает
                    elif (area := self._scan_drawing_area(i, f)) is not None:
                        # скан-чертёж: тело уже вставлено картинкой скана (ocr.sheet_layout) — она же
                        # и уходит «за текст» на своё место, как у чертежей из САПР
                        plan.drawings[i] = (area, render_drawing(self.work[i], area, hide))
                        exclude.append(area)
                except Exception:
                    log.warning("drawing sheet check failed on page %s", i + 1, exc_info=True)
            plan.body_specs[i] = Spec(exclude=exclude, frame=f.frame,
                                      top_limit=f.header[3] if ok_h else None,
                                      bottom_limit=f.footer[1] if ok_f else None,
                                      lr_margin=plan.lr[i])
            dist = {}
            if ok_h:
                tops = [e.bbox[1] for e in pe.elems if inside(e, [f.header])]
                dist["header"] = (min(tops) if tops else f.header[1]) - 0.5
            elif f.frame is not None or ok_s:
                dist["header"] = 0.0
            if ok_f:
                bottoms = [e.bbox[3] for e in pe.elems if inside(e, [f.footer])]
                dist["footer"] = pe.height - (max(bottoms) if bottoms else f.footer[3]) - 0.5
            plan.distances[i] = dist
        return plan

    def _scan_sheet_bands(self, i: int, pe, f) -> None:
        """Скан листа по ГОСТ (ocr.sheet_layout нашёл рамку и основную надпись с графами): штамп —
        в нижний колонтитул, даже если по линиям и надписям его не узнать (шрифт САПР прочитан
        плохо, графы — картинками)."""
        sh = (getattr(self, "scan_stats", {}).get(i) or {}).get("sheet")
        if not sh:
            return
        frame = tuple(sh["frame"])
        if f.frame is not None and all(abs(a - b) <= 5 for a, b in zip(f.frame, frame)):
            frame = f.frame
        # иначе — рамка по разметке листа: по линиям рамка выходила по краю бумаги на скане
        top = sh["stamp_top"]
        if not frame[1] < top < frame[3]:
            return
        f.frame = frame
        if f.footer is not None and f.footer[1] < frame[3] - 2:
            return      # штамп уже найден (по графам и линиям) — ему и быть
        # левый край штампа: его линии на скане бывают левее стороны рамки (лист сдвинут при
        # копировании) — обрубки линий в теле листа делали из рамки таблицу на весь лист
        x0 = frame[0]
        for e in pe.elems:
            b = e.bbox
            # линии самого штампа (низ рамки под боковым штампом бывает длиннее — его не считаем)
            if (e.kind != "text" and b[3] - b[1] <= 1.5 and top - 1 <= b[1] <= frame[3] - 3
                    and b[2] >= frame[2] - 2 and b[0] >= frame[0] - 10):
                x0 = min(x0, b[0])
        f.footer = (x0 - 1.0, top - 0.75, pe.width, pe.height)
        f.body_footer = (f.footer[0], top + 0.75, pe.width, pe.height)

    def _scan_drawing_area(self, i: int, f) -> tuple | None:
        """Распознанный скан-чертёж (ocr.sheet_layout): тело листа — картинка скана, его место —
        внутри рамки над штампом; уходит «за текст», штамп и боковой штамп — в колонтитулах."""
        st = getattr(self, "scan_stats", {}).get(i)
        if not st or not st.get("drawing") or f.frame is None or f.footer is None:
            return None
        x0, y0, x1, y1 = st["drawing"]
        y1 = min(y1, f.footer[1] - 0.5)
        if f.header:
            y0 = max(y0, f.header[3] + 0.5)
        return (x0, y0, x1, y1) if y1 - y0 > 20 and x1 - x0 > 20 else None

    def _attach_furniture(self, docx, plan: "_FurniturePlan", made: list[int]) -> int:
        from docx.enum.section import WD_SECTION

        from . import headers

        page_secs = [s for s in docx.sections if s.start_type == WD_SECTION.NEW_PAGE]
        if len(page_secs) != len(made):
            raise RuntimeError(f"sections/pages mismatch ({len(page_secs)}/{len(made)})")
        contents: dict[int, dict] = {}
        for pid in made:
            if pid not in plan.pages:
                continue
            _, f = plan.pages[pid]
            c = {}
            if (r := plan.bands["header"].get(pid)) is not None:
                c["header"] = headers.copy_band(r[0])
            side = plan.bands["side"].get(pid)
            if side is not None or f.frame is not None:
                band = c.get("header") or headers.Band([])
                if side is not None:
                    sb = headers.copy_band(side[0])
                    tables = [el for el in sb.elements if el.tag == headers.w("tbl")]
                    for el, bbox in zip(tables, side[1]):
                        band.elements.append(headers.textbox_paragraph([el], bbox))
                    band.images.update(sb.images)
                if f.frame is not None:
                    band.elements.append(headers.frame_paragraph(f.frame))
                c["header"] = band
            if (r := plan.bands["footer"].get(pid)) is not None:
                c["footer"] = headers.copy_band(r[0])
            contents[pid] = c
        first = headers.page_fields(contents)
        n = headers.attach(list(zip(made, page_secs)), contents, plan.distances)
        if first is not None and first != 1 and made and made[0] in contents:
            headers.set_start_page(page_secs[0], first)
        return n

    def close(self) -> None:
        if self.work is not self.doc:
            self.work.close()
        self.doc.close()


@dataclass
class _FurniturePlan:
    pages: dict = field(default_factory=dict)        # номер страницы → (PageElems, Furniture)
    lr: dict = field(default_factory=dict)           # одинаковые поля слева/справа
    bands: dict = field(default_factory=lambda: {"header": {}, "footer": {}, "side": {}})
    body_specs: dict = field(default_factory=dict)
    distances: dict = field(default_factory=dict)
    drawings: dict = field(default_factory=dict)     # номер страницы → (область чертежа, PNG)


DRAWING_DPI = 200


def render_drawing(page, area, hide) -> bytes:
    """Картинка чертежа: область внутри рамки, штампы (они в колонтитулах) — белым."""
    import pymupdf
    from PIL import Image, ImageDraw
    clip = pymupdf.Rect(area)
    pix = page.get_pixmap(dpi=DRAWING_DPI, clip=clip, alpha=False)
    img = Image.frombytes("RGB", (pix.width, pix.height), pix.samples)
    k = pix.width / clip.width
    draw = ImageDraw.Draw(img)
    for b in hide:
        r = pymupdf.Rect(b) & clip
        if r.is_empty:
            continue
        draw.rectangle(((r.x0 - clip.x0) * k - 2, (r.y0 - clip.y0) * k - 2,
                        (r.x1 - clip.x0) * k + 2, (r.y1 - clip.y0) * k + 2), fill="white")
    buf = io.BytesIO()
    img.save(buf, format="PNG", optimize=True)
    return buf.getvalue()


def place_drawings(docx, drawings: dict, made: list[int]) -> int:
    """Чертёж листа — картинкой «за текстом» на своём месте страницы (как рамка): в поток он не
    входит и не выталкивает ничего на следующую страницу."""
    from docx.enum.section import WD_SECTION
    from docx.oxml.ns import qn
    from docx.oxml import OxmlElement
    from docx.text.paragraph import Paragraph
    from pdf2docx.common.docx import add_float_image

    body = docx.element.body
    sections = list(docx.sections)
    page_secs = [s for s in sections if s.start_type == WD_SECTION.NEW_PAGE]
    if len(page_secs) != len(made):
        raise RuntimeError(f"sections/pages mismatch ({len(page_secs)}/{len(made)})")
    # первый абзац каждого раздела: после абзаца с разрывом раздела предыдущего
    # Лист, начатый таблицей (pdf2docx бывает весь лист кладёт в таблицу), — привязка к абзацу
    # перед ней: первый абзац раздела тогда последний, с разрывом раздела, и он уходит на
    # следующую страницу вместе с картинками
    firsts, current, lead = [], None, None
    for el in body:
        if el.tag == qn("w:sectPr"):
            continue
        if lead is None:
            lead = el
        if current is None and el.tag == qn("w:p"):
            current = el
        if el.tag == qn("w:p") and el.find(f"{qn('w:pPr')}/{qn('w:sectPr')}") is not None:
            firsts.append(current if lead.tag == qn("w:p") else lead)
            current = lead = None
    if lead is not None:
        firsts.append(current if lead.tag == qn("w:p") or current is None else lead)
    # лист — раздел «с новой страницы»; непрерывные разделы за ним (колонки) — тот же лист:
    # иначе картинка чертежа или подпись привязывалась к чужой странице
    starts = [p for k, p in enumerate(firsts)
              if k >= len(sections) or sections[k].start_type == WD_SECTION.NEW_PAGE]
    if len(starts) < len(made):              # пустой последний лист: абзаца нет — нужен для привязки
        p = OxmlElement("w:p")
        sect = body.find(qn("w:sectPr"))
        if sect is not None:
            sect.addprevious(p)
        else:
            body.append(p)
        starts.append(p)
    placed = 0
    for k, pid in enumerate(made):
        if pid not in drawings or k >= len(starts):
            continue
        items = drawings[pid]
        anchor = starts[k]
        if anchor.tag != qn("w:p"):              # таблица в начале листа — абзац в 1 pt перед ней
            para = OxmlElement("w:p")
            ppr = OxmlElement("w:pPr")
            sp = OxmlElement("w:spacing")
            for key, val in (("w:before", "0"), ("w:after", "0"), ("w:line", "20"), ("w:lineRule", "exact")):
                sp.set(qn(key), val)
            ppr.append(sp)
            para.append(ppr)
            anchor.addprevious(para)
            anchor = para
        p = Paragraph(anchor, docx._body)
        for area, png in (items if isinstance(items, list) else [items]):
            add_float_image(p, io.BytesIO(png), area[2] - area[0], area[0], area[1])
            placed += 1
    return placed


def convert_pdf(src: Path, dst: Path, opts: ConvertOptions, progress: ProgressFn = _noop,
                xlsx_dst: Path | None = None, pdf_dst: Path | None = None) -> ConvertStats:
    """Полная конвертация (серверная версия); xlsx_dst — заодно выгрузка в Excel, pdf_dst — PDF
    с распознанным текстом сканов (создаётся, только если сканы распознавались)."""
    conv = Conversion(src, opts, progress)
    try:
        conv.run_ocr()
        if pdf_dst is not None:
            try:
                conv.write_searchable_pdf(pdf_dst)
            except Exception:
                log.exception("searchable PDF not written")
                pdf_dst.unlink(missing_ok=True)
        return conv.finish(dst, xlsx_dst)
    finally:
        conv.close()


def export_xlsx(docx_path: Path, xlsx_path: Path, page_numbers: list[int] | None = None) -> int:
    """Excel по готовому DOCX. Сбой выгрузки не портит конвертацию: Word уже готов.
    Возвращает число листов (0 — файла нет)."""
    xlsx_path.unlink(missing_ok=True)
    try:
        from .xlsxexport import docx_to_xlsx
        return docx_to_xlsx(docx_path, xlsx_path, page_numbers)
    except Exception:
        log.exception("xlsx export failed")
        xlsx_path.unlink(missing_ok=True)
        return 0


def _body_mark(docx):
    """Состояние тела документа перед листом: число элементов и копия последнего sectPr."""
    from docx.oxml.ns import qn
    body = docx.element.body
    last = body[-1] if len(body) else None
    sect = copy.deepcopy(last) if last is not None and last.tag == qn("w:sectPr") else None
    return len(body), sect


def _body_rollback(docx, mark) -> None:
    """Вернуть тело документа к состоянию mark (_body_mark): убрать недоделанный лист."""
    from docx.oxml.ns import qn
    n0, sect = mark
    body = docx.element.body
    tail = body[-1] if len(body) and body[-1].tag == qn("w:sectPr") else None
    keep = n0 - (1 if sect is not None else 0)
    for el in list(body)[keep:]:
        if el is not tail:
            body.remove(el)
    if sect is not None:
        if tail is not None:
            body.replace(tail, copy.deepcopy(sect))
        else:
            body.append(copy.deepcopy(sect))


FIT_SCAN_SAFETY = 14.0      # pt запаса на листе со скана (строка текста с отступом)
PICTURE_PAGE_DPI = 150


def _picture_page(docx, page) -> None:
    """Лист PDF картинкой на отдельной странице Word того же размера (запасной путь для листа,
    который pdf2docx не смог собрать)."""
    from docx.enum.section import WD_SECTION
    from docx.shared import Pt
    pix = page.get_pixmap(dpi=PICTURE_PAGE_DPI)
    png = pix.tobytes("jpeg", jpg_quality=80) if pix.n >= 3 else pix.tobytes("png")
    w, h = page.rect.width, page.rect.height
    body = docx.element.body
    first = not any(el.tag.endswith("}p") or el.tag.endswith("}tbl") for el in body)
    sec = docx.sections[-1] if first else docx.add_section(WD_SECTION.NEW_PAGE)
    sec.page_width, sec.page_height = Pt(w), Pt(h)
    for side in ("left_margin", "right_margin", "top_margin", "bottom_margin"):
        setattr(sec, side, Pt(0))
    sec.header_distance = sec.footer_distance = Pt(0)
    para = docx.add_paragraph()
    para.paragraph_format.space_before = para.paragraph_format.space_after = Pt(0)
    para.add_run().add_picture(io.BytesIO(png), width=Pt(w - 1), height=Pt(h - 2))


def _finalize_docx(docx, title: str | None) -> None:
    props = docx.core_properties
    props.author = ""
    props.last_modified_by = ""
    props.comments = "Сконвертировано из PDF"
    if title:
        props.title = title


def _merge_column_sections(docx) -> int:
    """Колонки: разделы «со следующей колонки» → один раздел с явным разрывом колонки.

    pdf2docx кладёт каждую колонку в отдельный раздел с типом начала nextColumn. MS Word это
    понимает, а LibreOffice, R7-Офис и другие редакторы — нет: текст разъезжается по страницам.
    Разрыв колонки внутри одного раздела одинаково работает везде.
    """
    from docx.oxml.ns import qn
    from lxml import etree

    body = docx.element.body
    W_P, W_PPR, W_SECT, W_TYPE, W_COLS, W_R = (qn(t) for t in ("w:p", "w:pPr", "w:sectPr", "w:type", "w:cols", "w:r"))

    def sect_type(sect) -> str:
        t = sect.find(W_TYPE)
        return t.get(qn("w:val")) if t is not None else "nextPage"

    merged = 0
    while True:
        holders = [p for p in body.iterchildren(W_P) if p.find(f"{W_PPR}/{W_SECT}") is not None]
        sects = [h.find(f"{W_PPR}/{W_SECT}") for h in holders]
        final = body.find(W_SECT)
        if final is not None:
            sects.append(final)
        for i, holder in enumerate(holders):
            a, b = sects[i], sects[i + 1] if i + 1 < len(sects) else None
            if b is None or sect_type(b) != "nextColumn":
                continue
            # свойства объединённого раздела: тип начала и колонки — от первой колонки
            for tag in (W_TYPE, W_COLS):
                old_b, old_a = b.find(tag), a.find(tag)
                if old_b is not None:
                    b.remove(old_b)
                if old_a is not None:
                    b.append(copy.deepcopy(old_a))
            # порядок дочерних элементов sectPr важен для Word: type идёт перед pgSz
            t = b.find(W_TYPE)
            if t is not None:
                b.remove(t)
                b.insert(0, t)
            a.getparent().remove(a)
            nxt = holder.getnext()
            if all(child.tag == W_PPR for child in holder):  # служебный пустой абзац python-docx
                body.remove(holder)
            brk_run = etree.SubElement(etree.Element(W_P), W_R)
            etree.SubElement(brk_run, qn("w:br")).set(qn("w:type"), "column")
            if nxt is not None and nxt.tag == W_P:
                ppr = nxt.find(W_PPR)
                nxt.insert(0 if ppr is None else list(nxt).index(ppr) + 1, brk_run)
            else:  # колонка начинается с таблицы — разрыв отдельным абзацем перед ней
                p = etree.Element(W_P)
                p.append(brk_run)
                if nxt is not None:
                    nxt.addprevious(p)
                else:
                    body.append(p)
            merged += 1
            break
        else:
            return merged


_TR_EXACT_RE = re.compile(r'(<w:trHeight\b[^>]*w:hRule=")exact(")')
_FONT_ATTR_RE = re.compile(r'(w:(?:ascii|hAnsi|eastAsia|cs)=")([^"]+)(")')


def _map_font(m: re.Match) -> str:
    name = m.group(2)
    base = re.sub(r"^[A-Z]{6}\+", "", name)  # префикс подмножества шрифта: ABCDEF+Arial
    mapped = FONT_MAP.get(base) or FONT_MAP.get(base.replace(" ", "")) or base
    return f"{m.group(1)}{mapped}{m.group(3)}"


def _postprocess_docx(path: Path) -> tuple[int, int]:
    """Замена свободных шрифтов на шрифты Word; подсчёт таблиц и картинок."""
    tables = images = 0
    out = path.with_suffix(".tmp")
    with zipfile.ZipFile(path) as zin, zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            name = item.filename
            if name.startswith("word/") and name.endswith(".xml") and (
                    name == "word/document.xml" or name.startswith(("word/header", "word/footer"))
                    or name in ("word/styles.xml", "word/fontTable.xml")):
                text = data.decode("utf-8")
                text = _FONT_ATTR_RE.sub(_map_font, text)
                if name == "word/document.xml":
                    # «точная» высота строк таблиц обрезает текст, если шрифт в Word чуть шире
                    text = _TR_EXACT_RE.sub(r'\1atLeast\2', text)
                    tables = text.count("<w:tbl>")
                    images = text.count("<pic:pic")
                data = text.encode("utf-8")
            zout.writestr(item, data)
    os.replace(out, path)
    return tables, images
