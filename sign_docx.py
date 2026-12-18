"""PDF-ə vurulan imza və möhürləri Word sənədində eyni yerə qoyur.

Şəkil imza sətrinə bağlanır: sənəd redaktə olunanda sətirlə birlikdə sürüşür.
"""
import re

from docx import Document
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls, qn

import docs

EMU = 12700  # 1 punkt
SEAL_TEXT = {"akt": docs.SIGNER_RES["akt"]["yusifov_e"],
             "hesab": r"(Baş|İcraçı|Icraçı)\s+direktor\s*:"}


def _anchors(paras, pattern):
    """Uyğun yazının son simvolunu saxlayan run-lar, sənəddəki sıra ilə."""
    found = []
    for p in paras:
        for m in re.finditer(pattern, p.text):
            node = next((n for n, s, e in p.pieces if s < m.end() <= e), None)
            if node is not None:
                found.append(node.getparent())
    return found


def _drawing(rid, number, name, x, y, w, h):
    x, y, w, h = (round(v * EMU) for v in (x, y, w, h))
    return parse_xml(f"""
<w:r {nsdecls('w')} xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
  xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
  xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"
  xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
 <w:drawing><wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="{251658240 + number}"
   behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">
  <wp:simplePos x="0" y="0"/>
  <wp:positionH relativeFrom="page"><wp:posOffset>{x}</wp:posOffset></wp:positionH>
  <wp:positionV relativeFrom="line"><wp:posOffset>{y}</wp:posOffset></wp:positionV>
  <wp:extent cx="{w}" cy="{h}"/><wp:effectExtent l="0" t="0" r="0" b="0"/><wp:wrapNone/>
  <wp:docPr id="{number}" name="{name}"/>
  <wp:cNvGraphicFramePr><a:graphicFrameLocks noChangeAspect="1"/></wp:cNvGraphicFramePr>
  <a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic>
   <pic:nvPicPr><pic:cNvPr id="{number}" name="{name}"/><pic:cNvPicPr/></pic:nvPicPr>
   <pic:blipFill><a:blip r:embed="{rid}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>
   <pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="{w}" cy="{h}"/></a:xfrm>
    <a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr>
  </pic:pic></a:graphicData></a:graphic>
 </wp:anchor></w:drawing></w:r>""")


def sign(src, dst, kind, placements, images):
    """placements: pdf.stamp-ın qaytardığı {key, page, rect, text} siyahısı."""
    doc = Document(str(src))
    paras = [docs.Para(p) for p in doc.element.body.iter(qn("w:p"))]
    first = 9001 if kind == "akt" else 9101
    seen = {}
    for i, place in enumerate(placements):
        key = place["key"]
        pattern = SEAL_TEXT[kind] if key == "seal" else docs.SIGNER_RES[kind][key]
        runs = _anchors(paras, pattern)
        if not runs:
            raise ValueError(f"{key}: imza sətri Word-də tapılmadı")
        n = seen[key] = seen.get(key, -1) + 1
        # Aktda A. Abbasov yalnız ən aşağıdakı yerdə imzalayır
        run = runs[-1] if kind == "akt" and key == "abbasov" else runs[min(n, len(runs) - 1)]
        rid, _ = doc.part.get_or_add_image(str(images[key]))
        rect, text = place["rect"], place["text"]
        run.addprevious(_drawing(rid, first + i, key, rect.x0, rect.y0 - text.y0, rect.width, rect.height))
    doc.save(str(dst))
