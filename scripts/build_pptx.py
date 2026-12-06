# -*- coding: utf-8 -*-
"""PPTX 빌더 - style-rules.md 준수. 사용: python build_pptx.py spec.json out.pptx"""
import sys
from pptx import Presentation
from pptx.util import Pt, Emu, Cm
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.oxml.ns import qn
import copy
from lxml import etree
import common as C

RGB = lambda h: RGBColor.from_string(h)

SLIDE_W = Cm(33.867)  # 16:9
SLIDE_H = Cm(19.05)
MARGIN = Cm(1.9)


def _blank(prs):
    return prs.slides.add_slide(prs.slide_layouts[6])


def _tf(shape, pt, color, bold=False, align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP):
    tf = shape.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = anchor
    tf.margin_left = tf.margin_right = 0
    tf.margin_top = tf.margin_bottom = 0
    return tf


def _run(p, text, pt, color, bold=False, superscript=False):
    r = p.add_run()
    r.text = text
    f = r.font
    f.size = Pt(pt)
    f.bold = bold
    f.color.rgb = RGB(color)
    f.name = C.FONT_LATIN
    # 한글 글꼴 지정 (ea typeface)
    rPr = r._r.get_or_add_rPr()
    ea = rPr.find(qn("a:ea"))
    if ea is None:
        ea = etree.SubElement(rPr, qn("a:ea"))
    ea.set("typeface", C.FONT_KR)
    if superscript:
        rPr.set("baseline", "30000")
    return r


def _cited(p, text, pt, color, bold=False):
    """'[n]' 를 윗첨자로 (R1-1). CITE_INLINE=False 면 제거."""
    if not C.CITE_INLINE:
        _run(p, C.strip_citations(text), pt, color, bold)
        return
    pos = 0
    for m in C.CITE_RE.finditer(text):
        if m.start() > pos:
            _run(p, text[pos : m.start()], pt, color, bold)
        _run(p, "[%s]" % m.group(1), pt * 0.8, C.PRIMARY, True, superscript=True)
        pos = m.end()
    if pos < len(text):
        _run(p, text[pos:], pt, color, bold)


def _rect(slide, x, y, w, h, fill):
    from pptx.enum.shapes import MSO_SHAPE

    sh = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, x, y, w, h)
    sh.fill.solid()
    sh.fill.fore_color.rgb = RGB(fill)
    sh.line.fill.background()
    sh.shadow.inherit = False  # R7: 그림자 금지
    return sh


def slide_number(slide, idx):
    """우측 하단 슬라이드 번호 필드 (R3-2)."""
    box = slide.shapes.add_textbox(
        SLIDE_W - MARGIN - Cm(3), SLIDE_H - MARGIN + Cm(0.1), Cm(3), Cm(1)
    )
    tf = box.text_frame
    tf.word_wrap = False
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.RIGHT
    # <a:fld type="slidenum"> 로 실제 필드 삽입
    fld = etree.SubElement(p._p, qn("a:fld"))
    fld.set("id", "{B7B4E0A1-0000-4000-9000-0000000000%02d}" % (idx % 100))
    fld.set("type", "slidenum")
    rPr = etree.SubElement(fld, qn("a:rPr"))
    rPr.set("lang", "ko-KR")
    rPr.set("sz", str(int(C.SLIDE_NOTE_PT * 100)))
    sf = etree.SubElement(rPr, qn("a:solidFill"))
    clr = etree.SubElement(sf, qn("a:srgbClr"))
    clr.set("val", C.MUTED)
    lat = etree.SubElement(rPr, qn("a:latin"))
    lat.set("typeface", C.FONT_LATIN)
    t = etree.SubElement(fld, qn("a:t"))
    t.text = str(idx)
    return box


def source_note(slide, source_ids, sources_by_id):
    """하단 출처 주석 (R7)."""
    if not source_ids:
        return
    box = slide.shapes.add_textbox(
        MARGIN, SLIDE_H - MARGIN + Cm(0.1), SLIDE_W - 2 * MARGIN - Cm(3.5), Cm(1)
    )
    tf = box.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.LEFT
    names = []
    for sid in source_ids:
        s = sources_by_id.get(sid)
        names.append("[%d] %s" % (sid, s["publisher"]) if s else "[%d]" % sid)
    _run(p, "출처: " + " · ".join(names), C.SLIDE_NOTE_PT, C.MUTED)


def cover(prs, meta):
    s = _blank(prs)
    _rect(s, Emu(0), Emu(0), SLIDE_W, Cm(0.55), C.PRIMARY)
    box = s.shapes.add_textbox(MARGIN, Cm(5.6), SLIDE_W - 2 * MARGIN, Cm(6))
    tf = box.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    _run(p, meta["title"], 40, C.PRIMARY, True)
    if meta.get("subtitle"):
        p2 = tf.add_paragraph()
        p2.space_before = Pt(14)
        _run(p2, meta["subtitle"], 20, C.MUTED)
    p3 = tf.add_paragraph()
    p3.space_before = Pt(36)
    bits = [meta.get("author"), meta.get("student_id"), meta.get("date")]
    _run(p3, "  |  ".join(b for b in bits if b), C.SLIDE_BODY_PT, C.INK)
    return s  # R3-4: 표지에 번호 없음


def content_slide(prs, sl, idx, sources_by_id):
    s = _blank(prs)
    # 제목 (완전한 주장 문장)
    tbox = s.shapes.add_textbox(MARGIN, Cm(1.5), SLIDE_W - 2 * MARGIN, Cm(3.2))
    tf = tbox.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.line_spacing = 1.15
    _cited(p, sl["title"], C.SLIDE_TITLE_PT, C.PRIMARY, True)
    if C.HEADING_RULE:  # R9
        _rect(s, MARGIN, Cm(4.9), Cm(5.5), Cm(0.12), C.PRIMARY)

    y = Cm(5.9)
    if sl.get("table"):
        _slide_table(s, sl["table"], y)
    else:
        bbox = s.shapes.add_textbox(
            MARGIN, y, SLIDE_W - 2 * MARGIN, SLIDE_H - y - MARGIN - Cm(1)
        )
        tf = bbox.text_frame
        tf.word_wrap = True
        first = True
        for b in sl.get("bullets", []):
            p = tf.paragraphs[0] if first else tf.add_paragraph()
            first = False
            p.space_after = Pt(16)
            p.line_spacing = 1.3
            _run(p, "·   ", C.SLIDE_BODY_PT, C.PRIMARY, True)
            _cited(p, b, C.SLIDE_BODY_PT, C.INK)  # 18pt 하한
        if sl.get("callout"):
            p = tf.add_paragraph()
            p.space_before = Pt(18)
            _run(p, "주의  ", C.SLIDE_BODY_PT, C.ACCENT, True)
            _cited(p, sl["callout"], C.SLIDE_BODY_PT, C.ACCENT, True)

    source_note(s, sl.get("source_ids", []), sources_by_id)
    slide_number(s, idx)
    return s


def _slide_table(slide, t, y):
    headers, rows = t["headers"], t["rows"]
    w = SLIDE_W - 2 * MARGIN
    h = Cm(1.1) * (len(rows) + 1)
    gt = slide.shapes.add_table(len(rows) + 1, len(headers), MARGIN, y, w, h).table
    for ci, head in enumerate(headers):
        cell = gt.cell(0, ci)
        cell.fill.solid()
        cell.fill.fore_color.rgb = RGB(C.TBL_HEAD)  # R6: 연한 파랑
        p = cell.text_frame.paragraphs[0]
        p.alignment = PP_ALIGN.CENTER                  # R6: 머리행 가운데
        _run(p, str(head), C.SLIDE_BODY_PT, "FFFFFF", True)
    for ri, row in enumerate(rows, 1):
        for ci, val in enumerate(row):
            cell = gt.cell(ri, ci)
            cell.fill.solid()
            cell.fill.fore_color.rgb = RGB(C.SURFACE if ri % 2 == 0 else "FFFFFF")
            p = cell.text_frame.paragraphs[0]
            txt = str(val)
            p.alignment = PP_ALIGN.RIGHT               # R6: 나머지 전부 오른쪽
            _cited(p, txt, C.SLIDE_BODY_PT, C.INK)


def sources_slide(prs, spec, idx):
    """참고 및 출처 슬라이드 - 마지막 슬라이드. URL 하이퍼링크 (R1-2)."""
    s = _blank(prs)
    tbox = s.shapes.add_textbox(MARGIN, Cm(1.5), SLIDE_W - 2 * MARGIN, Cm(2))
    p = tbox.text_frame.paragraphs[0]
    _run(p, "참고 및 출처", C.SLIDE_TITLE_PT, C.PRIMARY, True)
    if C.HEADING_RULE:  # R9
        _rect(s, MARGIN, Cm(4.0), Cm(5.5), Cm(0.12), C.PRIMARY)

    box = s.shapes.add_textbox(
        MARGIN, Cm(4.8), SLIDE_W - 2 * MARGIN, SLIDE_H - Cm(4.8) - MARGIN - Cm(1)
    )
    tf = box.text_frame
    tf.word_wrap = True
    first = True
    for src in sorted(spec["sources"], key=lambda x: x["id"]):
        p = tf.paragraphs[0] if first else tf.add_paragraph()
        first = False
        p.space_after = Pt(7)
        p.line_spacing = 1.1
        _run(p, "[%d] " % src["id"], C.BODY_PT, C.PRIMARY, True)
        r = _run(p, C.source_label(src), C.BODY_PT, C.PRIMARY)
        r.hyperlink.address = src["url"]  # 클릭 가능
        r.font.underline = True
        _run(p, "  %s. 접근일 %s." % (src["publisher"], src["accessed"]), C.BODY_PT, C.MUTED)
    slide_number(s, idx)
    return s


def build(spec, out):
    prs = Presentation()
    prs.slide_width = SLIDE_W
    prs.slide_height = SLIDE_H
    sources_by_id = {s["id"]: s for s in spec["sources"]}

    deck = spec.get("deck", {})
    slides = deck.get("slides", [])

    cover(prs, spec["meta"])
    idx = 1
    for sl in slides:
        if sl.get("kind") == "cover":
            continue
        idx += 1
        content_slide(prs, sl, idx, sources_by_id)
    sources_slide(prs, spec, idx + 1)

    prs.save(out)
    return out


if __name__ == "__main__":
    spec = C.load(sys.argv[1])
    print("PPTX 생성:", build(spec, sys.argv[2]))
