"""Word -> PDF, imza/möhür və birləşdirmə.

İmzaların yerləri "aktlara imza new .py" və "hesablara imza.py"
skriptlərindəki ölçülərlə eynidir.
"""
import logging
import os
import re
import shutil
import subprocess
import sys
import tempfile
from itertools import product
from pathlib import Path

import pymupdf
from PIL import Image

log = logging.getLogger(__name__)

STAMPS = {
    "seal": "Şirkət möhürü",
    "yusifov_e": "E. Yusifov",
    "abbasov": "A. Abbasov",
    "quliyev": "R. Quliyev",
    "yusifov_s": "S. Yusifov",
    "suleymanova": "N.L. Süleymanova",
}


class Word:
    """Ayrıca gizli Word nüsxəsi; istifadəçinin açıq Word pəncərəsinə toxunmur."""

    def __enter__(self):
        import comtypes
        import comtypes.client
        comtypes.CoInitialize()
        self._com = comtypes
        self.app = None
        try:
            self.app = comtypes.client.CreateObject("Word.Application", dynamic=True)
            self.app.Visible = False
            self.app.DisplayAlerts = 0
            self.app.AutomationSecurity = 3  # makrolar söndürülür
        except Exception:
            self.__exit__()
            raise
        self._printer_ready = False
        return self

    def _skip_network_printer(self):
        """Heç nə çap olunmur, amma Word səhifəni düzmək üçün əsas printeri
        soruşur və o cavab verməyəndə ~50 saniyə gözləyir. Yalnız bu Word
        nüsxəsi lokal printerə keçir; DoNotSetAsSysDefault=1 Windows-un əsas
        printerini dəyişməyə qoymur. Adlı arqumentlər məcburidir."""
        from comtypes.automation import DISPATCH_METHOD, DISPID, DISPPARAMS, VARIANT, riid_null
        try:
            basic = self.app.WordBasic._comobj
            method, *names = basic.GetIDsOfNames("FilePrintSetup", "Printer", "DoNotSetAsSysDefault")
            params = DISPPARAMS()
            params.rgvarg = (VARIANT * 2)(VARIANT("Microsoft Print to PDF"), VARIANT(1))
            params.rgdispidNamedArgs = (DISPID * 2)(*names)
            params.cArgs = params.cNamedArgs = 2
            # comtypes adlı arqumentləri açıq metodla dəstəkləmir
            basic._IDispatch__com_Invoke(method, riid_null, 0, DISPATCH_METHOD, params, VARIANT(), None, None)
        except Exception:
            log.warning("Lokal printer seçilmədi, ilk sənəd yavaş ola bilər", exc_info=True)

    def convert(self, src, dst):
        # Mövqe üzrə: ConfirmConversions=False, ReadOnly=True, AddToRecentFiles=False
        doc = self.app.Documents.Open(str(src), False, True, False)
        try:
            if not self._printer_ready:  # açıq sənəd olmadan işləmir
                self._skip_network_printer()
                self._printer_ready = True
            doc.ExportAsFixedFormat(str(dst), 17)
        finally:
            doc.Close(0)

    def __exit__(self, *_):
        try:
            if self.app is not None:
                self.app.Quit(0)
        except Exception:
            pass
        self.app = None
        self._com.CoUninitialize()


class LibreOffice:
    """Word olmayan serverdə (Docker) PDF-ə çevirən. Hər işin öz müvəqqəti profili var."""

    def __enter__(self):
        self.program = shutil.which("soffice")
        if not self.program:
            raise RuntimeError("LibreOffice tapılmadı")
        self.tmp = tempfile.TemporaryDirectory()
        return self

    def convert(self, src, dst):
        out = Path(self.tmp.name) / "out"
        result = subprocess.run(
            [self.program, f"-env:UserInstallation={(Path(self.tmp.name) / 'profile').as_uri()}",
             "--headless", "--norestore", "--convert-to", "pdf:writer_pdf_Export", "--outdir", str(out), str(src)],
            capture_output=True, text=True, timeout=180)
        made = out / f"{Path(src).stem}.pdf"
        if not made.is_file():
            raise RuntimeError(f"LibreOffice PDF yaratmadı: {result.stderr.strip()[:300]}")
        shutil.move(made, dst)

    def __exit__(self, *_):
        self.tmp.cleanup()


def converter():
    """Windows-da Word, serverdə LibreOffice. AKT_CONVERTER ilə dəyişilə bilər."""
    name = os.environ.get("AKT_CONVERTER") or ("word" if sys.platform == "win32" else "libreoffice")
    return Word() if name == "word" else LibreOffice()


def _variants(initials, surname, prefixes):
    forms = [[i, f"{i}.", f"{i}. ", f"{i} .", f"{i} . ", f"{i} "] for i in initials]
    return sorted({pre + re.sub(r"\s+", " ", "".join(c) + surname)
                   for c in product(*forms) for pre in prefixes})


LINE = ("_", "_ ")
AKT_SEARCH = {
    "yusifov_e": _variants("E", "Yusifov", LINE) + _variants("EY", "Yusifov", LINE),
    "yusifov_s": _variants("S", "Yusifov", LINE),
    "abbasov": _variants("A", "Abbasov", LINE),
    "quliyev": _variants("R", "Quliyev", LINE),
}
HESAB_SEARCH = {
    "seal": ["Baş direktor:", "İcraçı direktor:", "Icraçı direktor:"],
    "yusifov_e": _variants("EY", "Yusifov", ("", "_")),
    "suleymanova": _variants("NL", "Süleymanova", ("", "_")) + _variants("NL", "Suleymanova", ("", "_")),
}


def _find(page, variants):
    found = []
    text = page.get_textpage()  # hər variant üçün yenidən oxunmasın
    for v in variants:
        for r in page.search_for(v, textpage=text):
            if not any(abs(r.x0 + r.x1 - o.x0 - o.x1) < 12 and abs(r.y0 + r.y1 - o.y0 - o.y1) < 12
                       for o in found):
                found.append(r)
    return found


def _box(page, left, top, w, h):
    left = max(0, min(left, page.rect.width - w))
    top = max(0, min(top, page.rect.height - h))
    return pymupdf.Rect(left, top, left + w, top + h)


def _akt_boxes(page):
    w, h = 100, 50
    for r in _find(page, AKT_SEARCH["yusifov_e"]):
        left = max(0, r.x0 - 0.3 * r.width - 80)
        top = max(0, r.y1 - 1.8 * r.height - 10)
        yield "yusifov_e", pymupdf.Rect(left, top, left + w, top + h), r
        cx, cy = left + w / 2, top + h / 2
        yield "seal", pymupdf.Rect(cx - 125, cy - 62.5, cx + 125, cy + 62.5), r
    for r in _find(page, AKT_SEARCH["yusifov_s"]):
        yield "yusifov_s", _box(page, r.x1 - 152, (r.y0 + r.y1 - h) / 2, w, h), r
    for r in _find(page, AKT_SEARCH["quliyev"]):
        left = r.x0 - w - 8
        yield "quliyev", _box(page, left if left >= 0 else r.x1 + 8, (r.y0 + r.y1 - h) / 2, w, h), r
    abbasov = _find(page, AKT_SEARCH["abbasov"])
    if abbasov:  # yalnız səhifədə ən aşağıdakı
        r = max(abbasov, key=lambda r: r.y0)
        left = r.x0 - w + 8
        yield "abbasov", _box(page, left if left >= 0 else r.x1 + 6, (r.y0 + r.y1 - h) / 2, w, h), r


def _hesab_boxes(page, ratio):
    mm = 72 / 25.4
    for r in _find(page, HESAB_SEARCH["seal"]):
        w = 40 * mm
        h = w * ratio("seal")
        yield "seal", pymupdf.Rect(r.x0 - 30, r.y0 - h + 80, r.x0 - 30 + w, r.y0 + 80), r
    for key, width in (("suleymanova", 30), ("yusifov_e", 35)):
        for r in _find(page, HESAB_SEARCH[key]):
            w = width * mm
            x, y = r.x0 - w - 3 * mm, r.y0 - 35
            yield key, pymupdf.Rect(x, y, x + w, y + w * ratio(key)), r


def _fitted(rect, ratio):
    """insert_image şəkli nisbətini saxlayaraq çərçivənin ortasına qoyur."""
    w = min(rect.width, rect.height / ratio)
    h = w * ratio
    cx, cy = (rect.x0 + rect.x1) / 2, (rect.y0 + rect.y1) / 2
    return pymupdf.Rect(cx - w / 2, cy - h / 2, cx + w / 2, cy + h / 2)


def stamp(src, dst, kind, images):
    """images: {açar: şəkil yolu}. (vurulanlar, şəkli olmayanlar) qaytarır.

    Vurulan: {key, page, rect: şəklin həqiqi yeri, text: imza sətri}."""
    def ratio(key):
        if key not in images:
            return 1
        with Image.open(images[key]) as im:
            return im.height / im.width

    placed, missing = [], set()
    with pymupdf.open(src) as doc:
        for number, page in enumerate(doc):
            # Əvvəl bütün yerlər tapılır, sonra şəkillər qoyulur
            boxes = list(_akt_boxes(page) if kind == "akt" else _hesab_boxes(page, ratio))
            for key, rect, text in boxes:
                if key in images:
                    page.insert_image(rect, filename=str(images[key]))
                    placed.append({"key": key, "page": number, "text": text,
                                   "rect": _fitted(rect, ratio(key))})
                else:
                    missing.add(key)
        doc.save(dst, garbage=3, deflate=True)
    return placed, missing


def same_layout(merged, sources, words=3, pictures=4):
    """Birləşmiş Word-ün PDF-i imzalı PDF-lərlə eyni düzülüşdədirmi?
    Yazılar və şəkillər verilən punktdan çox sürüşməməlidir."""
    def pages(path):
        with pymupdf.open(path) as d:
            return [(p.rect, p.get_text("words"), sorted(tuple(i["bbox"]) for i in p.get_image_info()))
                    for p in d]

    def near(a, b, limit):
        return all(abs(x - y) <= limit for x, y in zip(a, b))

    want = [p for s in sources for p in pages(s)]
    got = pages(merged)
    return len(want) == len(got) and all(
        near(r1, r2, 2) and len(w1) == len(w2) and len(i1) == len(i2)
        and all(a[4] == b[4] and near(a[:2], b[:2], words) for a, b in zip(w1, w2))
        and all(near(a, b, pictures) for a, b in zip(i1, i2))
        for (r1, w1, i1), (r2, w2, i2) in zip(want, got))


def merge(sources, dst):
    with pymupdf.open() as out:
        for s in sources:
            with pymupdf.open(s) as d:
                out.insert_pdf(d)
        out.save(dst, garbage=3, deflate=True)
