"""İki Word sənədini bir .docx-də birləşdirir, hər biri öz görünüşünü saxlayır.

Aktın və hesabın susmaya görə şrifti, ölçüsü və sətir aralığı fərqlidir. Ona
görə ikinci sənədin üslubları yeni adla köçürülür və susmaya görə dəyərləri
həmin üslublara açıq yazılır. Səhifə ölçüsü və kolontitullar ayrı bölmədədir.
"""
import copy
import re

from docx import Document
from docx.opc.packuri import PackURI
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

PREFIX = "Hesab"
R_NS = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
W14 = "{http://schemas.microsoft.com/office/word/2010/wordml}"
A_NS = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
STYLE_REFS = [qn(t) for t in ("w:pStyle", "w:rStyle", "w:tblStyle", "w:basedOn", "w:next", "w:link")]
FONT_SLOTS = {"asciiTheme": "ascii", "hAnsiTheme": "hAnsi", "eastAsiaTheme": "eastAsia", "cstheme": "cs"}
RPR_ORDER = ("rStyle rFonts b bCs i iCs caps smallCaps strike dstrike outline shadow emboss imprint noProof "
             "snapToGrid vanish webHidden color spacing w kern position sz szCs highlight u effect bdr shd "
             "fitText vertAlign rtl cs em lang eastAsianLayout specVanish oMath").split()
PPR_ORDER = ("pStyle keepNext keepLines pageBreakBefore framePr widowControl numPr suppressLineNumbers pBdr shd "
             "tabs suppressAutoHyphens kinsoku wordWrap overflowPunct topLinePunct autoSpaceDE autoSpaceDN bidi "
             "adjustRightInd snapToGrid spacing ind contextualSpacing mirrorIndents suppressOverlap jc "
             "textDirection textAlignment textboxTightWrap outlineLvl divId cnfStyle rPr sectPr pPrChange").split()


class Unsupported(Exception):
    """Təhlükəsiz köçürülə bilməyən element."""


def _part(doc, suffix):
    return next((r.target_part for r in doc.part.rels.values()
                 if not r.is_external and r.reltype.endswith(suffix)), None)


def _theme_fonts(doc):
    from lxml import etree
    part = _part(doc, "/theme")
    fonts = {}
    if part is not None:
        root = etree.fromstring(part.blob)
        for group, name in (("major", "majorFont"), ("minor", "minorFont")):
            node = root.find(f".//{A_NS}{name}")
            if node is not None:
                for slot, tag in (("HAnsi", "latin"), ("Ascii", "latin"), ("EastAsia", "ea"), ("Bidi", "cs")):
                    face = node.find(A_NS + tag)
                    fonts[group + slot] = face.get("typeface") if face is not None else ""
    return fonts


def _fix_fonts(root, fonts):
    """Mövzu şriftlərini konkret adla yazır: birləşmiş faylda aktın mövzusu qalır."""
    for node in root.iter(qn("w:rFonts")):
        for theme, plain in FONT_SLOTS.items():
            value = node.attrib.pop(qn(f"w:{theme}"), None)
            if value is not None and fonts.get(value):
                node.set(qn(f"w:{plain}"), fonts[value])


def _with_defaults(style, tag, defaults, order):
    """Susmaya görə dəyərləri üslubun öz dəyərlərinin altına qoyur."""
    own = style.find(qn(tag))
    if own is None:
        own = OxmlElement(tag)
        before = style.find(qn("w:rPr")) if tag == "w:pPr" else None
        if before is not None:
            before.addprevious(own)
        else:
            style.append(own)
    for node in defaults:
        mine = own.find(node.tag)
        if mine is None:
            own.append(copy.deepcopy(node))
        else:
            for k, v in node.attrib.items():
                if node.tag in (qn("w:spacing"), qn("w:rFonts"), qn("w:lang"), qn("w:ind")) and k not in mine.attrib:
                    mine.set(k, v)
    rank = {qn(f"w:{n}"): i for i, n in enumerate(order)}
    own[:] = sorted(own, key=lambda n: rank.get(n.tag, 99))


def _element(tag, **attrs):
    node = OxmlElement(tag)
    for k, v in attrs.items():
        node.set(qn(f"w:{k}"), v)
    return node


def _defaults(styles, fonts):
    """Sənədin docDefaults dəyərləri; yazılmayanlar Word-ün öz standartıdır."""
    result = {}
    for outer, inner in (("w:rPrDefault", "w:rPr"), ("w:pPrDefault", "w:pPr")):
        found = styles.find(f"{qn('w:docDefaults')}/{qn(outer)}/{qn(inner)}")
        result[inner] = copy.deepcopy(found) if found is not None else OxmlElement(inner)
    r, p = result["w:rPr"], result["w:pPr"]
    _fix_fonts(r, fonts)
    if r.find(qn("w:rFonts")) is None:
        r.append(_element("w:rFonts", ascii="Times New Roman", hAnsi="Times New Roman"))
    for tag in ("w:sz", "w:szCs"):
        if r.find(qn(tag)) is None:
            r.append(_element(tag, val="20"))
    spacing = p.find(qn("w:spacing"))
    if spacing is None:
        spacing = OxmlElement("w:spacing")
        p.append(spacing)
    for k, v in (("before", "0"), ("after", "0"), ("line", "240"), ("lineRule", "auto")):
        if spacing.get(qn(f"w:{k}")) is None:
            spacing.set(qn(f"w:{k}"), v)
    return r, p


def _copy_styles(dst, src, fonts):
    """Üslubları yeni id ilə köçürür. ({köhnə id: yeni id}, {növ: susmaya görə id})"""
    source, target = src.styles.element, dst.styles.element
    styles = [s for s in source.findall(qn("w:style")) if s.get(qn("w:type")) != "numbering"]
    ids = {s.get(qn("w:styleId")): PREFIX + s.get(qn("w:styleId")) for s in styles}
    base = {}
    r_defaults, p_defaults = _defaults(source, fonts)
    for old in styles:
        new = copy.deepcopy(old)
        kind = new.get(qn("w:type"))
        if new.attrib.pop(qn("w:default"), None) in ("1", "true", "on"):
            base[kind] = ids[new.get(qn("w:styleId"))]
        new.set(qn("w:styleId"), ids[new.get(qn("w:styleId"))])
        new.set(qn("w:customStyle"), "1")
        name = new.find(qn("w:name"))
        name.set(qn("w:val"), f"{PREFIX} {name.get(qn('w:val'))}")
        for alias in new.findall(qn("w:aliases")):
            new.remove(alias)
        _fix_fonts(new, fonts)
        _remap_styles(new, ids)
        if kind == "paragraph" and new.find(qn("w:basedOn")) is None:
            _with_defaults(new, "w:pPr", p_defaults, PPR_ORDER)
            _with_defaults(new, "w:rPr", r_defaults, RPR_ORDER)
        target.append(new)
    if "paragraph" not in base:
        raise Unsupported("susmaya görə paraqraf üslubu yoxdur")
    return ids, base


def _remap_styles(root, ids):
    for node in root.iter(*STYLE_REFS):
        node.set(qn("w:val"), ids.get(node.get(qn("w:val")), node.get(qn("w:val"))))


def _copy_numbering(dst, src, roots):
    """Siyahı nömrələməsini (varsa) yeni id-lərlə köçürür."""
    refs = [n for root in roots for n in root.iter(qn("w:numId")) if n.get(qn("w:val")) != "0"]
    part = _part(src, "/numbering")
    if not refs or part is None:
        return
    target, source = dst.part.numbering_part.element, part.element

    def top(tag, attr):
        return max([int(n.get(qn(attr))) for n in target.findall(qn(tag))], default=0)

    abstract_base = top("w:abstractNum", "w:abstractNumId") + 1
    num_base = top("w:num", "w:numId") + 1
    nums = {}
    for i, old in enumerate(source.findall(qn("w:abstractNum"))):
        new = copy.deepcopy(old)
        new.set(qn("w:abstractNumId"), str(abstract_base + i))
        for nsid in new.findall(qn("w:nsid")):
            new.remove(nsid)
        first = target.find(qn("w:num"))
        target.append(new) if first is None else first.addprevious(new)
        for n in source.findall(qn("w:num")):
            if n.find(qn("w:abstractNumId")).get(qn("w:val")) == old.get(qn("w:abstractNumId")):
                nums[n.get(qn("w:numId"))] = (n, abstract_base + i)
    for i, (old_id, (old, abstract)) in enumerate(nums.items()):
        new = copy.deepcopy(old)
        new.set(qn("w:numId"), str(num_base + i))
        new.find(qn("w:abstractNumId")).set(qn("w:val"), str(abstract))
        target.append(new)
        nums[old_id] = str(num_base + i)
    for n in refs:
        n.set(qn("w:val"), nums.get(n.get(qn("w:val")), n.get(qn("w:val"))))


def _prepare(root, ids, base, fonts):
    """Köçürülən məzmunu yeni üslublara bağlayır."""
    for tag in ("w:footnoteReference", "w:endnoteReference", "w:altChunk"):
        if next(root.iter(qn(tag)), None) is not None:
            raise Unsupported("sənəddə haşiyə var")
    for tag in ("w:commentRangeStart", "w:commentRangeEnd", "w:commentReference",
                "w:bookmarkStart", "w:bookmarkEnd"):
        for node in list(root.iter(qn(tag))):
            node.getparent().remove(node)
    _remap_styles(root, ids)
    _fix_fonts(root, fonts)
    for p in root.iter(qn("w:p")):
        for attr in ("paraId", "textId"):
            p.attrib.pop(W14 + attr, None)
        ppr = p.get_or_add_pPr()
        if ppr.find(qn("w:pStyle")) is None:
            ppr.insert(0, _element("w:pStyle", val=base["paragraph"]))
    if "table" in base:
        for pr in root.iter(qn("w:tblPr")):
            if pr.find(qn("w:tblStyle")) is None:
                pr.insert(0, _element("w:tblStyle", val=base["table"]))


def _unique_name(package, part):
    used = {str(p.partname) for p in package.iter_parts()}
    if str(part.partname) in used:
        stem, ext = re.match(r"(.*?)\d*(\.\w+)$", str(part.partname)).groups()
        n = 1
        while f"{stem}{n}{ext}" in used:
            n += 1
        part.partname = PackURI(f"{stem}{n}{ext}")


def _copy_relations(dst, src, body, ids, base, fonts):
    """Şəkil, keçid və kolontitulları köçürür."""
    moved, headers = {}, []
    for node in body.iter():
        if not isinstance(node.tag, str):
            continue
        for attr, rid in list(node.attrib.items()):
            if not attr.startswith(R_NS) or rid not in src.part.rels:
                continue
            if rid not in moved:
                rel = src.part.rels[rid]
                if rel.is_external:
                    moved[rid] = dst.part.relate_to(rel.target_ref, rel.reltype, is_external=True)
                else:
                    part = rel.target_part
                    _unique_name(dst.part.package, part)
                    moved[rid] = dst.part.relate_to(part, rel.reltype)
                    if rel.reltype.endswith(("/header", "/footer")):
                        _prepare(part.element, ids, base, fonts)
                        headers.append(part.element)
            node.set(attr, moved[rid])
    return headers


def merge(first, second, dst):
    out, src = Document(str(first)), Document(str(second))
    fonts = _theme_fonts(src)
    ids, base = _copy_styles(out, src, fonts)
    body = copy.deepcopy(src.element.body)
    _prepare(body, ids, base, fonts)
    headers = _copy_relations(out, src, body, ids, base, fonts)
    _copy_numbering(out, src, [body, *headers])

    # Aktın səhifə ayarları onun son paraqrafına keçir: yeni bölmə, yeni səhifə
    target = out.element.body
    section = target.find(qn("w:sectPr"))
    if section is None or body.find(qn("w:sectPr")) is None:
        raise Unsupported("səhifə ayarları yoxdur")
    target.remove(section)
    last = target[-1] if len(target) else None
    if last is None or last.tag != qn("w:p") or last.find(f"{qn('w:pPr')}/{qn('w:sectPr')}") is not None:
        last = OxmlElement("w:p")
        target.append(last)
    ppr = last.get_or_add_pPr()
    change = ppr.find(qn("w:pPrChange"))
    ppr.append(section) if change is None else change.addprevious(section)
    for node in list(body):
        target.append(node)
    for kind in body.findall(qn("w:sectPr") + "/" + qn("w:type")):
        kind.getparent().remove(kind)
    for kind in target.findall(qn("w:sectPr") + "/" + qn("w:type")):
        kind.getparent().remove(kind)  # "nextPage" standartdır
    out.save(str(dst))
