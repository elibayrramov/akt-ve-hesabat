"""Akt / Hesab .docx fayllarının oxunması və yenilənməsi.

Yalnız uyğun gələn simvollar dəyişir; hər run öz şriftini, qalınlığını və
alt xəttini saxlayır. Müqavilə tarixi ("01 noyabr 2026-cı il tarixli ...")
heç vaxt dəyişdirilmir.
"""
import calendar
import math
import re
from functools import lru_cache

from docx import Document
from docx.oxml.ns import qn

MONTHS = ["yanvar", "fevral", "mart", "aprel", "may", "iyun", "iyul",
          "avqust", "sentyabr", "oktyabr", "noyabr", "dekabr"]
MONTH = r"(?P<month>yanvar|fevral|mart|aprel|may|[iİ]yun|[iİ]yul|avqust|sentyabr|oktyabr|noyabr|dekabr)"
YEAR = r"(?P<year>\d{4}\s*-\s*c[ıiuü])"

DATE_RE = re.compile(rf"(?:\b(?P<day>\d{{1,2}})\s+|(?<![^\W_])){MONTH}\s+{YEAR}\s+il\b", re.I)
PERIOD_RE = re.compile(rf"{YEAR}\s+ilin\s+{MONTH}\b", re.I)
BARE_RE = re.compile(rf"(?<![^\W_]){MONTH}(?![^\W_])", re.I)
CONTRACT_TAIL_RE = re.compile(r"\s*tarix", re.I)
AKT_NO_RE = re.compile(r"AFN-(?P<yy>\d{2})/(?P<mm>\d{2})/(?P<no>\d+)", re.I)
HESAB_NO_RE = re.compile(r"HESAB\s*№\s*(?P<no>\d+)", re.I)
QUOTED_RE = re.compile(r"[«“\"]([^»”\"]+)[»”\"]")

SIGNER_RES = {
    "akt": {
        "yusifov_e": r"_\s*E\s*\.?\s*(Y\s*\.?\s*)?Yusifov",
        "yusifov_s": r"_\s*S\s*\.?\s*Yusifov",
        "abbasov": r"_\s*A\s*\.?\s*Abbasov",
        "quliyev": r"_\s*R\s*\.?\s*Quliyev",
    },
    "hesab": {
        "yusifov_e": r"E\s*\.?\s*Y\s*\.?\s*Yusifov",
        "suleymanova": r"N\s*\.?\s*L\s*\.?\s*S[üu]leymanova",
    },
}


class DocError(Exception):
    """İstifadəçiyə göstərilə bilən xəta."""


def year_suffix(year):
    """2026 -> cı, 2027 -> ci, 2030 -> cu ..."""
    if year % 10:
        return {1: "ci", 2: "ci", 3: "cü", 4: "cü", 5: "ci",
                6: "cı", 7: "ci", 8: "ci", 9: "cu"}[year % 10]
    return {10: "cu", 20: "ci", 30: "cu", 40: "cı", 50: "ci",
            60: "cı", 70: "ci", 80: "ci", 90: "cı"}.get(year % 100, "ci")


def month_number(word):
    return MONTHS.index(word.replace("İ", "i").lower()) + 1


def month_word(month, like):
    word = MONTHS[month - 1]
    if like[0].isupper():
        return ("İ" if word[0] == "i" else word[0].upper()) + word[1:]
    return word


class Para:
    def __init__(self, element):
        self.pieces = []  # (w:t, başlanğıc, son)
        self.edits = []
        text = ""
        for node in element.iter(qn("w:t"), qn("w:tab"), qn("w:br")):
            if next(node.iterancestors(qn("w:p")), None) is not element:
                continue  # mətn qutusunun içindəki ayrıca paraqraf
            if node.tag == qn("w:t"):
                value = node.text or ""
                self.pieces.append((node, len(text), len(text) + len(value)))
                text += value
            elif node.getparent().tag == qn("w:r"):
                text += "\t"
        self.text = text

    def is_bold_underlined(self, start, end):
        def on(node, tag):
            prop = node.getparent().find(f"{qn('w:rPr')}/{qn(tag)}")
            return prop is not None and prop.get(qn("w:val")) not in ("0", "false", "none")

        hit = [n for n, s, e in self.pieces if s < end and e > start]
        return bool(hit) and all(on(n, "w:b") and on(n, "w:u") for n in hit)

    def edit(self, span, new):
        if self.text[span[0]:span[1]] != new:
            self.edits.append((span[0], span[1], new))

    def preview(self, span):
        """Dəyişiklikdən sonra həmin hissənin necə görünəcəyi."""
        text = self.text[span[0]:span[1]]
        for start, end, new in sorted(self.edits, reverse=True):
            if span[0] <= start and end <= span[1]:
                text = text[:start - span[0]] + new + text[end - span[0]:]
        return text

    def apply(self):
        # Sondan əvvələ: əvvəlki mövqelər sürüşmür.
        for start, end, new in sorted(self.edits, reverse=True):
            first = True
            for node, s, e in self.pieces:
                if e <= start or s >= end:
                    continue
                value = node.text or ""
                a, b = max(start, s) - s, min(end, e) - s
                node.text = value[:a] + (new if first else "") + value[b:]
                node.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
                first = False
        self.edits = []


def _paragraphs(doc):
    roots = [doc.element.body]
    for section in doc.sections:
        for part in (section.header, section.footer, section.first_page_header,
                     section.first_page_footer, section.even_page_header, section.even_page_footer):
            if not part.is_linked_to_previous:
                roots.append(part._element)
    return [Para(p) for root in roots for p in root.iter(qn("w:p"))]


def _open(path):
    try:
        return Document(str(path))
    except Exception as exc:
        raise DocError("Word faylı açılmadı. Fayl zədəli və ya şifrəli ola bilər.") from exc


def _locate(paras, kind):
    """Dəyişdiriləcək yerləri tapır."""
    number_re = AKT_NO_RE if kind == "akt" else HESAB_NO_RE
    numbers = [(p, m) for p in paras for m in number_re.finditer(p.text)]
    periods, dates, bare = [], [], []
    for p in paras:
        used = []
        for m in PERIOD_RE.finditer(p.text):
            periods.append((p, m))
            used.append(m.span("month"))
        for m in DATE_RE.finditer(p.text):
            used.append(m.span("month"))
            if not CONTRACT_TAIL_RE.match(p.text, m.end()):
                dates.append((p, m))
        # Qalın + altdan xətli tək ay adı (köhnə skriptlərdəki qayda) və "noyabr ayı"
        for m in BARE_RE.finditer(p.text):
            if m.span("month") not in used and (
                    p.is_bold_underlined(*m.span()) or re.match(r"\s+ayı", p.text[m.end():], re.I)):
                bare.append((p, m))
    # Sənədin tarixi: sətrin sonunda duran ilk tarix
    doc_date = next((d for d in dates if not d[0].text[d[1].end():].strip()), None)
    others = [m.group(0).strip("_ ") for _, m in dates if not doc_date or m is not doc_date[1]]
    return numbers, periods, bare, doc_date, others


def detect_kind(text, fallback):
    if HESAB_NO_RE.search(text):
        return "hesab"
    if AKT_NO_RE.search(text) or re.search(r"Xidmət\s+Aktı", text, re.I):
        return "akt"
    return fallback


def number_from_name(stem):
    return (re.search(r"(?:akt|hesabat|hesab)[\s_\-№]*(\d+)", stem, re.I)
            or re.match(r"\s*(\d+)", stem) or re.search(r"(\d+)", stem))


def company_from_name(stem):
    m = number_from_name(stem)
    if m:
        stem = stem[:m.start(1)] + " " + stem[m.end(1):]
    stem = re.sub(r"(?<![^\W_])(aktlar|akt|hesabat|hesab|faktura|afn)(?![^\W_])", " ", stem, flags=re.I)
    return re.sub(r"[\s_\-]+", " ", stem).strip(" .,")


def _customer(paras, kind):
    key = r"^\s*Kimə" if kind == "hesab" else r"direktor"
    for p in paras:
        if re.search(key, p.text, re.I):
            names = [n.strip() for n in QUOTED_RE.findall(p.text) if not re.match(r"\s*AzFiber", n, re.I)]
            if names:
                return names[-1]
    return ""


def analyze(path, name, fallback_kind):
    paras = _paragraphs(_open(path))
    text = "\n".join(p.text for p in paras)
    kind = detect_kind(text, fallback_kind)
    numbers, periods, bare, doc_date, others = _locate(paras, kind)
    stem = re.sub(r"\.docx$", "", name, flags=re.I)
    m = number_from_name(stem)
    month = year = None
    source = periods[0] if periods else doc_date
    if source:
        month = month_number(source[1].group("month"))
        year = int(source[1].group("year")[:4])

    problems = []
    if not m:
        problems.append("Fayl adında nömrə yoxdur")
    if not numbers:
        problems.append("Sənəddə " + ("AFN-il/ay/nömrə" if kind == "akt" else "HESAB № nömrə") + " tapılmadı")
    if not periods and not bare:
        problems.append("Xidmət ayı tapılmadı")
    if not doc_date:
        problems.append("Sənədin tarixi tapılmadı")
    if others:
        problems.append("Dəyişdirilməyəcək tarix: " + ", ".join(others))
    return {
        "kind": kind, "name": name, "old": int(m.group(1)) if m else None,
        "company": _customer(paras, kind) or company_from_name(stem),
        "month": month, "year": year, "problems": problems,
        "signers": [k for k, rx in SIGNER_RES[kind].items() if re.search(rx, text)],
    }


@lru_cache(maxsize=1)
def _header_font():
    from PIL import ImageFont
    for name in ("arialbd.ttf", "LiberationSans-Bold.ttf"):  # eni eyni olan şriftlər
        try:
            return ImageFont.truetype(name, 200)
        except OSError:
            pass
    return None


def _keep_right_edge(p, start, old, new):
    """Aktda tarix boşluqlarla sağa çəkilib. Ay adı uzananda sətir sınmasın
    deyə boşluqların sayını adın eni qədər düzəldir."""
    font = _header_font()
    gaps = list(re.finditer(r" {10,}", p.text[:start]))
    if not font or not gaps:
        return
    delta = math.ceil((font.getlength(new) - font.getlength(old)) / font.getlength(" "))
    if delta:
        gap = max(gaps, key=lambda m: m.end() - m.start())
        p.edit(gap.span(), " " * max(5, gap.end() - gap.start() - delta))


def update(src, dst, kind, number, month, year, day):
    """Sənədi yeniləyir. Nömrə tapılmasa DocError qaldırır.

    Jurnal qaytarır: {"changes": [{what, old, new}], "kept": [müqavilə tarixləri]}
    """
    doc = _open(src)
    paras = _paragraphs(doc)
    numbers, periods, bare, doc_date, _ = _locate(paras, kind)
    if not numbers:
        raise DocError("Sənədin içində nömrə tapılmadı, ona görə yenilənmədi.")
    for p, m in numbers:
        p.edit(m.span("no"), str(number))
        if kind == "akt":
            p.edit(m.span("yy"), f"{year % 100:02d}")
            p.edit(m.span("mm"), f"{month:02d}")
    new_year = f"{year}-{year_suffix(year)}"
    for p, m in periods:
        p.edit(m.span("year"), new_year)
    for p, m in periods + bare:
        p.edit(m.span("month"), month_word(month, m.group("month")))
    if doc_date:
        p, m = doc_date
        word = month_word(month, m.group("month"))
        p.edit(m.span("year"), new_year)
        p.edit(m.span("month"), word)
        if m.group("day"):
            last = calendar.monthrange(year, month)[1]
            new_day = day if kind == "hesab" else min(int(m.group("day")), last)
            p.edit(m.span("day"), f"{new_day:02d}")
        _keep_right_edge(p, m.start(), m.group("month") + m.group("year"), word + new_year)
    places = ([("number", p, m) for p, m in numbers]
              + ([("date", *doc_date)] if doc_date else [])
              + [("period", p, m) for p, m in periods + bare])
    changes = [{"what": what, "old": _tidy(m.group(0)), "new": _tidy(p.preview(m.span()))}
               for what, p, m in places]
    kept = [_tidy(m.group(0)) for p in paras for m in DATE_RE.finditer(p.text)
            if CONTRACT_TAIL_RE.match(p.text, m.end())]
    for p in paras:
        p.apply()
    doc.save(str(dst))
    return {"changes": changes, "kept": kept}


def _tidy(text):
    return re.sub(r"\s+", " ", text).strip("_ ")


def new_filename(name, kind, number):
    stem = re.sub(r"\.docx$", "", name, flags=re.I)
    m = number_from_name(stem)
    if m:
        return stem[:m.start(1)] + str(number) + stem[m.end(1):]
    return f"{'AKT-' if kind == 'akt' else 'Hesab '}{number} {stem}"


def _norm(s):
    s = s.replace("İ", "i").replace("I", "i").replace("ı", "i").lower()
    return re.sub(r"[\W_]+", "", s)


def differ(akt, hesab):
    """Cütdəki şirkət adları fərqlidirmi?"""
    return bool(akt and hesab and _norm(akt["company"]) != _norm(hesab["company"]))


def pair(items, links=None, solo=()):
    """Aktları hesablarla uyğunlaşdırır: nömrə + şirkət, sonra nömrə, sonra şirkət.

    links: istifadəçinin seçdiyi {akt id: hesab id və ya None}; solo: tək
    saxlanılan hesablar. Əl ilə seçilənlərə avtomatik uyğunlaşdırma toxunmur.
    """
    def key(d):
        return (d["old"] is None, d["old"] or 0, d["name"])

    akts = sorted((d for d in items if d["kind"] == "akt"), key=key)
    hesabs = sorted((d for d in items if d["kind"] == "hesab"), key=key)
    by_id = {h["id"]: h for h in hesabs}
    links = {a: h for a, h in (links or {}).items() if h is None or h in by_id}
    found = {a["id"]: by_id[links[a["id"]]] for a in akts if links.get(a["id"])}
    taken = {h["id"] for h in found.values()}
    free = [h for h in hesabs if h["id"] not in taken and h["id"] not in solo]
    auto = [a for a in akts if a["id"] not in links]

    def same_number(a, h):
        return a["old"] is not None and a["old"] == h["old"]

    def same_both(a, h):
        return same_number(a, h) and _norm(a["company"]) == _norm(h["company"])

    for test in (same_both, same_number):
        for a in auto:
            if a["id"] not in found:
                h = next((h for h in free if test(a, h)), None)
                if h:
                    found[a["id"]] = h
                    free.remove(h)
    # Nömrələr fərqlidirsə, yalnız şirkət hər iki tərəfdə tək olanda birləşdir
    rest = [a for a in auto if a["id"] not in found]
    for a in rest:
        name = _norm(a["company"])
        hs = [h for h in free if _norm(h["company"]) == name]
        if name and len(hs) == 1 and sum(_norm(x["company"]) == name for x in rest) == 1:
            found[a["id"]] = hs[0]
            free.remove(hs[0])
    used = {h["id"] for h in found.values()}
    rows = [{"akt": a, "hesab": found.get(a["id"]), "manual": a["id"] in links} for a in akts]
    rows += [{"akt": None, "hesab": h, "manual": h["id"] in solo} for h in hesabs if h["id"] not in used]
    for r in rows:
        a, h = r["akt"], r["hesab"]
        r["old"] = (a or h)["old"]
        r["company"] = (a or h)["company"]
        r["mismatch"] = differ(a, h)
    rows.sort(key=lambda r: (r["old"] is None, r["old"] or 0, (r["akt"] or r["hesab"])["name"]))
    return rows


def rematch(items, links, solo, akt, hesab):
    """akt-a hesab bağlayır (None: ayırır). Hesab başqa aktda idisə, yerləri dəyişir."""
    owner = {r["hesab"]["id"]: r["akt"]["id"] for r in pair(items, links, solo) if r["akt"] and r["hesab"]}
    before = next((h for h, a in owner.items() if a == akt), None)
    if before == hesab:
        return
    other = owner.get(hesab) if hesab else None
    links[akt] = hesab
    solo.discard(hesab)
    if other:
        links[other] = before
    elif before:
        solo.add(before)
