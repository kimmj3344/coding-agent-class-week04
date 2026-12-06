# -*- coding: utf-8 -*-
"""DOCX 빌더 - style-rules.md 준수. 사용: python build_docx.py spec.json out.docx"""
import sys
import docx
from docx import Document
from docx.shared import Pt, RGBColor, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.enum.section import WD_SECTION
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
import common as C

RGB = lambda h: RGBColor.from_string(h)


# ---------- 저수준 XML 도우미 ----------
def _el(tag, **attrs):
    e = OxmlElement(tag)
    for k, v in attrs.items():
        e.set(qn(k), v)
    return e


def set_kr_font(run, name=None, size=None, bold=None, color=None, mono=False):
    name = name or (C.FONT_MONO if mono else C.FONT_LATIN)
    run.font.name = name
    rPr = run._element.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = _el("w:rFonts")
        rPr.insert(0, rFonts)
    rFonts.set(qn("w:ascii"), name)
    rFonts.set(qn("w:hAnsi"), name)
    rFonts.set(qn("w:eastAsia"), C.FONT_MONO if mono else C.FONT_KR)
    if size is not None:
        run.font.size = Pt(size)
    if bold is not None:
        run.font.bold = bold
    if color is not None:
        run.font.color.rgb = RGB(color)
    return run


def add_field(paragraph, instr):
    """Word 필드 삽입 (PAGE / NUMPAGES) - 실제 재계산되도록."""
    r = paragraph.add_run()
    fc = _el("w:fldChar")
    fc.set(qn("w:fldCharType"), "begin")
    it = OxmlElement("w:instrText")
    it.set(qn("xml:space"), "preserve")
    it.text = instr
    fs = _el("w:fldChar")
    fs.set(qn("w:fldCharType"), "separate")
    fe = _el("w:fldChar")
    fe.set(qn("w:fldCharType"), "end")
    for n in (fc, it, fs, fe):
        r._element.append(n)
    return r


def add_hyperlink(paragraph, url, text, color=None, underline=True):
    """클릭 가능한 외부 하이퍼링크 (R1-2)."""
    part = paragraph.part
    r_id = part.relate_to(
        url, docx.opc.constants.RELATIONSHIP_TYPE.HYPERLINK, is_external=True
    )
    link = _el("w:hyperlink")
    link.set(qn("r:id"), r_id)
    run = OxmlElement("w:r")
    rPr = OxmlElement("w:rPr")
    rf = _el("w:rFonts")
    rf.set(qn("w:ascii"), C.FONT_LATIN)
    rf.set(qn("w:hAnsi"), C.FONT_LATIN)
    rf.set(qn("w:eastAsia"), C.FONT_KR)
    rPr.append(rf)
    sz = _el("w:sz")
    sz.set(qn("w:val"), str(int(C.BODY_PT * 2 - 1)))
    rPr.append(sz)
    col = _el("w:color")
    col.set(qn("w:val"), color or C.PRIMARY)
    rPr.append(col)
    if underline:
        u = _el("w:u")
        u.set(qn("w:val"), "single")
        rPr.append(u)
    run.append(rPr)
    t = OxmlElement("w:t")
    t.set(qn("xml:space"), "preserve")
    t.text = text
    run.append(t)
    link.append(run)
    paragraph._p.append(link)


def shade(cell, hexv):
    tcPr = cell._tc.get_or_add_tcPr()
    sh = _el("w:shd")
    sh.set(qn("w:val"), "clear")
    sh.set(qn("w:color"), "auto")
    sh.set(qn("w:fill"), hexv)
    tcPr.append(sh)


def repeat_header(row):
    trPr = row._tr.get_or_add_trPr()
    trPr.append(_el("w:tblHeader"))


def table_borders(table, hexv):
    tblPr = table._tbl.tblPr
    borders = _el("w:tblBorders")
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        e = _el("w:" + edge)
        e.set(qn("w:val"), "single")
        e.set(qn("w:sz"), "6")
        e.set(qn("w:space"), "0")
        e.set(qn("w:color"), hexv)
        borders.append(e)
    tblPr.append(borders)


# ---------- 단락 조립 ----------
def _runs_with_citations(p, text, size, color, bold):
    """'[n]' 를 Primary 색 윗첨자로 렌더 (R1-1).

    C.CITE_INLINE 이 False 면 표기를 지운다. 출처는 마지막 '참고 및 출처' 장에만 모인다.
    """
    if not C.CITE_INLINE:
        set_kr_font(p.add_run(C.strip_citations(text)), size=size, color=color, bold=bold)
        return
    pos = 0
    for m in C.CITE_RE.finditer(text):
        if m.start() > pos:
            set_kr_font(p.add_run(text[pos : m.start()]), size=size, color=color, bold=bold)
        r = set_kr_font(
            p.add_run("[%s]" % m.group(1)), size=size * 0.8, color=C.PRIMARY, bold=True
        )
        r.font.superscript = True
        pos = m.end()
    if pos < len(text):
        set_kr_font(p.add_run(text[pos:]), size=size, color=color, bold=bold)


def body_para(doc, text, size=None, color=None, align=WD_ALIGN_PARAGRAPH.LEFT,
              bold=False, space_after=None, indent=None):
    p = doc.add_paragraph()
    p.alignment = align  # R4: 양쪽 정렬 금지
    pf = p.paragraph_format
    pf.line_spacing_rule = WD_LINE_SPACING.MULTIPLE
    pf.line_spacing = C.LINE_SPACING
    pf.space_after = Pt(C.SPACE_AFTER_PT if space_after is None else space_after)
    if indent is not None:
        pf.left_indent = Cm(indent)
    _runs_with_citations(p, text, size or C.BODY_PT, color or C.INK, bold)
    return p


def heading(doc, text, level, page_break=False):
    size = {1: C.H1_PT, 2: C.H2_PT, 3: C.H3_PT}[level]
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    pf = p.paragraph_format
    # R4: 앞 장의 내용이 끝나고 다음 장이 시작되기 전에 빈 공간을 둔다
    pf.space_before = Pt(C.SECTION_GAP_PT if level == 1 else 12)
    if page_break:
        pf.page_break_before = True
    pf.space_after = Pt(6)
    pf.keep_with_next = True
    set_kr_font(p.add_run(text), size=size, bold=True, color=C.PRIMARY)
    if level == 1 and C.HEADING_RULE:  # R9: 기본적으로 구분선을 넣지 않는다
        pPr = p._p.get_or_add_pPr()
        pbdr = _el("w:pBdr")
        b = _el("w:bottom")
        b.set(qn("w:val"), "single")
        b.set(qn("w:sz"), "12")
        b.set(qn("w:space"), "2")
        b.set(qn("w:color"), C.PRIMARY)
        pbdr.append(b)
        pPr.append(pbdr)
    return p


# ---------- 페이지 번호 (R3-1) ----------
def footer_page_numbers(section, restart_at=None):
    section.footer.is_linked_to_previous = False
    p = section.footer.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER  # 하단 중앙
    p.paragraph_format.space_after = Pt(0)
    add_field(p, "PAGE")
    set_kr_font(p.add_run(" / "), size=C.CHROME_PT, color=C.MUTED)
    add_field(p, "NUMPAGES")
    for r in p.runs:
        set_kr_font(r, size=C.CHROME_PT, color=C.MUTED)
    if restart_at is not None:
        pn = _el("w:pgNumType")
        pn.set(qn("w:start"), str(restart_at))
        section._sectPr.append(pn)


# ---------- 표 ----------
def _table(doc, t):
    headers, rows = t["headers"], t["rows"]
    tbl = doc.add_table(rows=1, cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.LEFT
    tbl.autofit = True
    table_borders(tbl, C.RULE)
    hdr = tbl.rows[0]
    repeat_header(hdr)  # R6: 반복 머리행
    for i, h in enumerate(headers):
        cell = hdr.cells[i]
        shade(cell, C.TBL_HEAD)
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER      # R6: 머리행은 가운데
        p.paragraph_format.space_after = Pt(2)
        set_kr_font(p.add_run(str(h)), size=C.BODY_PT, bold=True, color="FFFFFF")
    for ri, row in enumerate(rows):
        cells = tbl.add_row().cells
        for ci, val in enumerate(row):
            if ri % 2 == 1:  # R6: 교대행
                shade(cells[ci], C.SURFACE)
            p = cells[ci].paragraphs[0]
            p.paragraph_format.space_after = Pt(2)
            txt = str(val)
            p.alignment = WD_ALIGN_PARAGRAPH.RIGHT       # R6: 머리행 외 전부 오른쪽
            _runs_with_citations(p, txt, C.BODY_PT, C.INK, False)
    doc.add_paragraph().paragraph_format.space_after = Pt(8)


# ---------- 빌드 ----------
def build(spec, out):
    doc = Document()
    st = doc.styles["Normal"]
    st.font.name = C.FONT_LATIN
    st.font.size = Pt(C.BODY_PT)
    st.element.rPr.rFonts.set(qn("w:eastAsia"), C.FONT_KR)

    sec0 = doc.sections[0]
    sec0.top_margin = sec0.bottom_margin = Cm(2.2)
    sec0.left_margin = sec0.right_margin = Cm(2.4)

    m = spec["meta"]

    # --- 1. 표지 (R2-1, R3-4: 번호 없음) ---
    for _ in range(5):
        doc.add_paragraph()
    body_para(doc, m["title"], size=C.COVER_TITLE_PT, bold=True, color=C.PRIMARY, space_after=4)
    if m.get("subtitle"):
        body_para(doc, m["subtitle"], size=C.COVER_SUB_PT, color=C.MUTED, space_after=28)
    for label, key in (
        ("작성자", "author"),
        ("학번", "student_id"),
        ("작성일", "date"),
        ("작성 목적", "purpose"),
    ):
        if m.get(key):
            p = doc.add_paragraph()
            p.paragraph_format.space_after = Pt(2)
            set_kr_font(p.add_run("%-6s  " % label), size=C.BODY_PT, color=C.MUTED)
            set_kr_font(p.add_run(str(m[key])), size=C.BODY_PT, color=C.INK, bold=True)
    sec0.footer.is_linked_to_previous = False
    sec0.footer.paragraphs[0].text = ""

    # --- 본문 섹션 (페이지 번호 1부터) ---
    body = doc.add_section(WD_SECTION.NEW_PAGE)
    body.top_margin = body.bottom_margin = Cm(2.2)
    body.left_margin = body.right_margin = Cm(2.4)
    footer_page_numbers(body, restart_at=1)

    # --- 2. 핵심 요약 (정확히 3줄) ---
    heading(doc, "핵심 요약", 1)
    for i, line in enumerate(spec["summary"], 1):
        body_para(doc, "%d.  %s" % (i, line), indent=0.3)

    # --- 3. 본문 ---
    tno = 0
    for n, sec in enumerate(spec["sections"], 1):
        heading(doc, "%d. %s" % (n, sec["heading"]), 1)
        for para in sec.get("paras", []):
            body_para(doc, para)
        for b in sec.get("bullets", []):
            body_para(doc, "·  " + b, indent=0.5)
        t = sec.get("table")
        if t:
            tno += 1
            cap = doc.add_paragraph()  # R6: 캡션은 표 위
            cap.paragraph_format.space_after = Pt(4)
            cap_txt = "표 %d. %s" % (tno, t["caption"])
            if not C.CITE_INLINE:
                cap_txt = C.strip_citations(cap_txt)
            set_kr_font(cap.add_run(cap_txt), size=C.BODY_PT, bold=True, color=C.MUTED)
            _table(doc, t)
        if sec.get("callout"):
            # R9: 좌측 강조 막대도 넣지 않는다. '주의' 라벨과 Accent 색으로 구분한다
            body_para(doc, "주의  " + sec["callout"], color=C.ACCENT, bold=True, indent=0.3)

    # --- 4. 시사점 ---
    heading(doc, "%d. 시사점 및 제언" % (len(spec["sections"]) + 1), 1)
    for i, imp in enumerate(spec["implications"], 1):
        body_para(doc, "제언 %d.  %s" % (i, imp), indent=0.3)

    # --- 5. 조사의 한계 ---
    if spec.get("limitations"):
        heading(doc, "조사의 한계", 1)
        for lim in spec["limitations"]:
            body_para(doc, "·  " + lim, size=C.BODY_PT, color=C.MUTED, indent=0.5)

    # --- 6. 참고 및 출처 (R2: 문서의 마지막 장. R1-2: 클릭 가능한 링크) ---
    heading(doc, "참고 및 출처", 1,
            page_break=len(spec["sources"]) >= C.SOURCES_PAGE_BREAK_AT)
    for src in sorted(spec["sources"], key=lambda s: s["id"]):
        p = doc.add_paragraph()
        pf = p.paragraph_format
        pf.space_after = Pt(5)
        pf.left_indent = Cm(0.9)
        pf.first_line_indent = Cm(-0.9)
        pf.line_spacing_rule = WD_LINE_SPACING.MULTIPLE
        pf.line_spacing = 1.25
        pf.keep_together = True          # 한 출처가 페이지 경계에서 쪼개지지 않게
        set_kr_font(p.add_run("[%d]  " % src["id"]), size=C.BODY_PT, bold=True, color=C.PRIMARY)
        add_hyperlink(p, src["url"], C.source_label(src))
        set_kr_font(p.add_run(C.source_tail(src)), size=C.BODY_PT, color=C.MUTED)

    doc.save(out)
    return out


if __name__ == "__main__":
    spec = C.load(sys.argv[1])
    print("DOCX 생성:", build(spec, sys.argv[2]))
