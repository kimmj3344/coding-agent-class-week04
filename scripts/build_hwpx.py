# -*- coding: utf-8 -*-
"""
HWPX 빌더 - style-rules.md 준수. 사용: python build_hwpx.py spec.json out.hwpx

python-hwpx 라이브러리를 사용한다. 이 라이브러리는 한컴이 만든 검증된 빈 문서
(Skeleton.hwpx)에서 시작하고 공식 OWPML XSD 를 번들로 포함하므로,
ZIP+XML 을 직접 조립할 때 발생하는 스키마 위반을 피할 수 있다.

이전 구현은 패키지를 손으로 조립했는데 한글에서 열리지 않았다.
원인은 `hh:charPr` 등의 자식 요소 순서가 OWPML 스키마의 sequence 를 어긴 것이었다.
ZIP 구조와 XML well-formedness 검사로는 잡히지 않는 종류의 오류다.
자세한 경위는 references/hwpx-notes.md 참고.
"""
import sys
from hwpx.document import HwpxDocument
import common as C

PX = lambda h: "#" + h          # python-hwpx 는 '#RRGGBB' 형식을 쓴다
MM_INDENT = 5.0                 # 들여쓰기 기본값(mm)


class Builder:
    def __init__(self):
        self.doc = HwpxDocument.new()
        self._styles = {}
        # R4 / R3: 용지와 여백
        self.doc.page.setup(
            paper_size="A4",
            orientation="portrait",
            margin_left_mm=24, margin_right_mm=24,
            margin_top_mm=22, margin_bottom_mm=22,
            header_margin_mm=0, footer_margin_mm=12,
        )
        # R3-3: 페이지 하단 중앙에 'N / 전체'
        self.doc.page.set_page_number(
            target="footer", format="page/total",
            align="CENTER", position="BOTTOM_CENTER",
        )
        # R3-4: 표지에는 쪽번호를 넣지 않는다
        self.doc.page.set_visibility(
            hide_first_page_num=True, hide_first_footer=True,
        )
        self._normalize_booleans()

    def _normalize_booleans(self):
        """hp:visibility 속성을 1/0 으로 통일한다.

        스키마상 'true'/'false' 도 유효하지만, 같은 요소 안에서 '0' 과 'true' 가
        섞이면 한글 버전에 따라 해석이 달라질 수 있어 한컴 산출물 표기를 따른다.
        """
        HP = "{http://www.hancom.co.kr/hwpml/2011/paragraph}"
        for section in self.doc.sections:
            for vis in section.element.iter(HP + "visibility"):
                for key, val in list(vis.attrib.items()):
                    if val == "true":
                        vis.set(key, "1")
                    elif val == "false":
                        vis.set(key, "0")
            section.mark_dirty()

    # ---- 글자모양 (R4, R5) ----
    def style(self, size, color, bold=False, underline=False, script=None, font=None):
        key = (size, color, bold, underline, script, font)
        if key not in self._styles:
            self._styles[key] = self.doc.styles.ensure_run(
                size=size, color=PX(color), bold=bold, underline=underline,
                script=script, font=font or C.FONT_KR,
            )
        return self._styles[key]

    # ---- 단락 ----
    def para(self, text, size=None, color=None, bold=False, align="LEFT",
             indent=0.0, after=None, before=None, page_break=False,
             rule=False, font=None):
        size = size or C.BODY_PT
        color = color or C.INK
        st = self.style(size, color, bold, font=font)
        p = self.doc.add_paragraph("", char_pr_id_ref=st)
        self._runs(p, text, size, color, bold, font)
        fmt = dict(
            paragraph_index=len(self.doc.paragraphs) - 1,
            alignment=align,                                  # R4: 양쪽정렬 금지
            line_spacing_percent=int(C.LINE_SPACING * 100),
            spacing_after_pt=C.SPACE_AFTER_PT if after is None else after,
            page_break_before=page_break,
        )
        if before:
            fmt["spacing_before_pt"] = before
        if indent:
            fmt["indent_left_mm"] = indent
        if rule and C.HEADING_RULE:                           # R9: 구분선 금지
            fmt["bottom_border"] = True
            fmt["border_color"] = PX(C.PRIMARY)
        self.doc.styles.apply_paragraph_format(**fmt)
        return p

    def _runs(self, p, text, size, color, bold, font=None):
        """'[n]' 을 Primary 색 윗첨자로 렌더 (R1-1). CITE_INLINE=False 면 제거."""
        if not C.CITE_INLINE:
            p.add_run(C.strip_citations(text),
                      char_pr_id_ref=self.style(size, color, bold, font=font))
            return
        pos = 0
        for m in C.CITE_RE.finditer(text):
            if m.start() > pos:
                p.add_run(text[pos:m.start()],
                          char_pr_id_ref=self.style(size, color, bold, font=font))
            p.add_run("[%s]" % m.group(1),
                      char_pr_id_ref=self.style(size * 0.8, C.PRIMARY, True,
                                                script="sup"))
            pos = m.end()
        if pos < len(text):
            p.add_run(text[pos:],
                      char_pr_id_ref=self.style(size, color, bold, font=font))

    def heading(self, text, page_break=False):
        # R4: 장과 장 사이에 빈 공간을 둔다
        return self.para(text, size=C.H1_PT, color=C.PRIMARY, bold=True,
                         after=6, before=C.SECTION_GAP_PT, rule=True,
                         page_break=page_break)

    # ---- 참고문헌 (R1-2) ----
    def reference(self, src):
        p = self.doc.add_paragraph("", char_pr_id_ref=self.style(C.BODY_PT, C.PRIMARY, True))
        p.add_run("[%d]  " % src["id"],
                  char_pr_id_ref=self.style(C.BODY_PT, C.PRIMARY, True))
        # 클릭 가능한 하이퍼링크: 제목에 링크를 건다 (맨 URL 아님)
        self.doc.add_hyperlink(
            src["url"], C.source_label(src), paragraph=p,
            char_pr_id_ref=self.style(C.BODY_PT, C.PRIMARY, underline=True),
        )
        p.add_run(C.source_tail(src), char_pr_id_ref=self.style(C.BODY_PT, C.MUTED))
        self.doc.styles.apply_paragraph_format(
            paragraphs=[p],
            alignment="LEFT", line_spacing_percent=125,
            indent_left_mm=9.0, first_line_indent_mm=-9.0, spacing_after_pt=5,
        )
        return p

    # ---- 표 (R6) ----
    def table(self, t, number):
        headers, rows = t["headers"], t["rows"]
        tbl = self.doc.add_table(len(rows) + 1, len(headers))
        cap_txt = "표 %d. %s" % (number, t["caption"])
        if not C.CITE_INLINE:
            cap_txt = C.strip_citations(cap_txt)
        tbl.set_caption(cap_txt, side="TOP",
                        char_pr_id_ref=self.style(C.BODY_PT, C.MUTED, True))
        tbl.set_column_widths([1] * len(headers))
        tbl.element.set("repeatHeader", "1")          # R6: 반복 머리행
        for ci in range(len(headers)):
            tbl.cell(0, ci).element.set("header", "1")
        for ci, h in enumerate(headers):
            tbl.set_cell_shading(0, ci, PX(C.TBL_HEAD))      # 머리행 (연한 파랑)
            tbl.set_cell_text(0, ci, str(h))
            self._cell_runs(tbl, 0, ci, str(h), C.BODY_PT, "FFFFFF", True,
                            C.TBL_HEAD_ALIGN)            # R6: 머리행 가운데
        for ri, row in enumerate(rows, 1):
            for ci, val in enumerate(row):
                if ri % 2 == 0:                               # 교대행 Surface
                    tbl.set_cell_shading(ri, ci, PX(C.SURFACE))
                txt = str(val)
                align = C.TBL_BODY_ALIGN                 # R6: 나머지 전부 오른쪽
                tbl.set_cell_text(ri, ci, txt)
                self._cell_runs(tbl, ri, ci, txt, C.BODY_PT, C.INK, False, align)
        return tbl

    def _cell_runs(self, tbl, ri, ci, text, size, color, bold, align):
        """셀 안의 문단을 비우고 인용 윗첨자까지 포함해 다시 조립. 숫자는 우측 정렬."""
        cell = tbl.cell(ri, ci)
        paras = cell.paragraphs
        if not paras:
            return
        p = paras[0]
        p.clear_text()
        for extra in paras[1:]:
            extra.remove()
        self._runs(p, text, size, color, bold)
        self.doc.styles.apply_paragraph_format(
            paragraphs=[p], alignment=align,
            spacing_after_pt=2, line_spacing_percent=130,
        )


def build(spec, out):
    b = Builder()
    m = spec["meta"]

    # --- 1. 표지 (R2-1) ---
    for _ in range(4):
        b.para("", after=0)
    b.para(m["title"], size=C.COVER_TITLE_PT, color=C.PRIMARY, bold=True, after=4)
    if m.get("subtitle"):
        b.para(m["subtitle"], size=C.COVER_SUB_PT, color=C.MUTED, after=28)
    for label, key in (("작성자", "author"), ("학번", "student_id"),
                       ("작성일", "date"), ("작성 목적", "purpose")):
        if m.get(key):
            b.para("%s    %s" % (label, m[key]), size=C.BODY_PT, color=C.INK,
                   bold=True, indent=3.0, after=2)

    # --- 2. 핵심 요약 (새 페이지) ---
    b.para("핵심 요약", size=C.H1_PT, color=C.PRIMARY, bold=True,
           after=6, rule=True, page_break=True)
    for i, line in enumerate(spec["summary"], 1):
        b.para("%d.  %s" % (i, line), indent=MM_INDENT)

    # --- 3. 본문 ---
    tno = 0
    for n, sec in enumerate(spec["sections"], 1):
        b.heading("%d. %s" % (n, sec["heading"]))
        for para in sec.get("paras", []):
            b.para(para)
        for bu in sec.get("bullets", []):
            b.para("·  " + bu, indent=MM_INDENT)
        t = sec.get("table")
        if t:
            tno += 1
            b.table(t, tno)
        if sec.get("callout"):
            b.para("주의  " + sec["callout"], color=C.ACCENT, bold=True,
                   indent=MM_INDENT)

    # --- 4. 시사점 ---
    b.heading("%d. 시사점 및 제언" % (len(spec["sections"]) + 1))
    for i, imp in enumerate(spec["implications"], 1):
        b.para("제언 %d.  %s" % (i, imp), indent=MM_INDENT)

    # --- 5. 조사의 한계 ---
    if spec.get("limitations"):
        b.heading("조사의 한계")
        for lim in spec["limitations"]:
            b.para("·  " + lim, size=C.BODY_PT, color=C.MUTED, indent=MM_INDENT)

    # --- 6. 참고 및 출처 (R2: 문서의 마지막 장. R1-2) ---
    b.heading("참고 및 출처",
              page_break=len(spec["sources"]) >= C.SOURCES_PAGE_BREAK_AT)
    for src in sorted(spec["sources"], key=lambda s: s["id"]):
        b.reference(src)

    b._normalize_booleans()

    # 공식 OWPML XSD 로 스키마 검증 후 저장
    report = b.doc.validate()
    if not report.ok:
        for issue in list(report.errors)[:12]:
            print("  [스키마 오류]", issue, file=sys.stderr)
        raise SystemExit("HWPX 스키마 검증 실패: 오류 %d건" % len(list(report.errors)))
    b.doc.save_to_path(out)
    return out


if __name__ == "__main__":
    spec = C.load(sys.argv[1])
    print("HWPX 생성:", build(spec, sys.argv[2]))
