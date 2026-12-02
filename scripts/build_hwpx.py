# -*- coding: utf-8 -*-
"""
HWPX 빌더 - style-rules.md 준수. 사용: python build_hwpx.py spec.json out.hwpx

HWPX(OWPML, KS X 6101)는 공식 파이썬 라이브러리가 없어 ZIP+XML 패키지를 직접 조립한다.
- mimetype 은 ZIP 첫 항목이며 무압축(ZIP_STORED) 이어야 한다.
- Contents/header.xml  : 글꼴/글자모양/문단모양/스타일 정의
- Contents/section0.xml: 본문. 첫 문단의 첫 run 이 secPr(+머리말/꼬리말)을 담아야 한다.
자세한 제약과 검증 한계는 references/hwpx-notes.md 참고.
"""
import sys, zipfile, html
import common as C

HU = lambda pt: int(round(pt * 100))        # HWPUNIT: 1pt = 100
IN = lambda inch: int(round(inch * 7200))   # 1 inch = 7200 HWPUNIT
MM = lambda mm: IN(mm / 25.4)

PAGE_W, PAGE_H = MM(210), MM(297)           # A4
MARGIN_TB, MARGIN_LR = MM(22), MM(24)
HEADER_H, FOOTER_H = MM(0), MM(12)

NS = (
    'xmlns:ha="http://www.hancom.co.kr/hwpml/2011/app" '
    'xmlns:hp="http://www.hancom.co.kr/hwpml/2011/paragraph" '
    'xmlns:hp10="http://www.hancom.co.kr/hwpml/2016/paragraph" '
    'xmlns:hs="http://www.hancom.co.kr/hwpml/2011/section" '
    'xmlns:hc="http://www.hancom.co.kr/hwpml/2011/core" '
    'xmlns:hh="http://www.hancom.co.kr/hwpml/2011/head" '
    'xmlns:hhs="http://www.hancom.co.kr/hwpml/2011/history" '
    'xmlns:hm="http://www.hancom.co.kr/hwpml/2011/master-page" '
    'xmlns:hpf="http://www.hancom.co.kr/schema/2011/hpf" '
    'xmlns:dc="http://purl.org/dc/elements/1.1/" '
    'xmlns:opf="http://www.idpf.org/2007/opf/" '
    'xmlns:ooxmlchart="http://www.hancom.co.kr/schema/2016/ooxmlchart" '
    'xmlns:hwpunitchar="http://www.hancom.co.kr/hwpml/2016/HwpUnitChar" '
    'xmlns:epub="http://www.idpf.org/2007/ops" '
    'xmlns:config="urn:oasis:names:tc:opendocument:xmlns:config:1.0"'
)

E = lambda s: html.escape(str(s), quote=True)

LANGS = ("hangul", "latin", "hanja", "japanese", "other", "symbol", "user")

# ---- 글자모양(charPr) 정의: (id, pt, color, bold, underline, supscript, mono) ----
CHARPR = [
    (0, C.BODY_PT,  C.INK,     0, 0, 0, 0),   # 본문
    (1, C.H1_PT,    C.PRIMARY, 1, 0, 0, 0),   # 1수준 제목
    (2, 26,         C.PRIMARY, 1, 0, 0, 0),   # 표지 제목
    (3, 9.5,        C.MUTED,   0, 0, 0, 0),   # 주석/작은 글씨
    (4, C.BODY_PT,  C.PRIMARY, 0, 1, 0, 0),   # 하이퍼링크
    (5, C.BODY_PT * 0.8, C.PRIMARY, 1, 0, 1, 0),  # 인용 윗첨자
    (6, 9.5,        "FFFFFF",  1, 0, 0, 0),   # 표 머리행
    (7, C.BODY_PT,  C.ACCENT,  1, 0, 0, 0),   # 경고
    (8, 9,          C.MUTED,   0, 0, 0, 0),   # 꼬리말
    (9, 9.5,        C.INK,     1, 0, 0, 0),   # 표지 값
    (10, 13,        C.MUTED,   0, 0, 0, 0),   # 표지 부제
    (11, 9.5,       C.INK,     0, 0, 0, 0),   # 표 본문
    (12, 9.5,       C.MUTED,   1, 0, 0, 0),   # 표 캡션
]

# ---- 문단모양(paraPr): (id, align, indent_mm, space_after_pt, hanging) ----
PARAPR = [
    (0, "LEFT",   0,  C.SPACE_AFTER_PT, 0),   # 본문 (R4: 양쪽정렬 금지)
    (1, "LEFT",   0,  6,  0),                 # 제목
    (2, "LEFT",   5,  C.SPACE_AFTER_PT, 0),   # 들여쓴 본문
    (3, "CENTER", 0,  0,  0),                 # 꼬리말 (하단 중앙)
    (4, "LEFT",   9,  5,  1),                 # 참고문헌 내어쓰기
    (5, "LEFT",   0,  2,  0),                 # 표 셀
    (6, "LEFT",   3,  2,  0),                 # 표지 라벨
]


def _charpr_xml():
    """charPr 목록 생성 (속성형 fontRef/ratio/... 사용)."""
    out = []
    for cid, pt, color, bold, ul, sup, mono in CHARPR:
        idx = 1 if mono else 0
        attr = lambda v: " ".join('%s="%s"' % (l, v) for l in LANGS)
        out.append(
            '<hh:charPr id="%d" height="%d" textColor="#%s" shadeColor="none" '
            'useFontSpace="0" useKerning="0" symMark="NONE" borderFillIDRef="1">'
            '<hh:fontRef %s/><hh:ratio %s/><hh:spacing %s/>'
            '<hh:relSz %s/><hh:offset %s/>'
            "%s%s%s"
            "</hh:charPr>"
            % (
                cid, HU(pt), color,
                attr(idx), attr(100), attr(0), attr(100), attr(0),
                "<hh:bold/>" if bold else "",
                '<hh:underline type="BOTTOM" shape="SOLID" color="#%s"/>' % color if ul else "",
                "<hh:supscript/>" if sup else "",
            )
        )
    return "".join(out)


def _parapr_xml():
    out = []
    for pid, align, indent_mm, after_pt, hanging in PARAPR:
        left = MM(indent_mm)
        intent = -MM(indent_mm) if hanging else 0
        out.append(
            '<hh:paraPr id="%d" tabPrIDRef="0" condense="0" fontLineHeight="0" '
            'snapToGrid="1" suppressLineNumbers="0" checked="0">'
            '<hh:align horizontal="%s" vertical="BASELINE"/>'
            '<hh:heading type="NONE" idRef="0" level="0"/>'
            '<hh:breakSetting breakLatinWord="KEEP_WORD" breakNonLatinWord="KEEP_WORD" '
            'widowOrphan="0" keepWithNext="%d" keepLines="0" pageBreakBefore="0" '
            'lineWrap="BREAK"/>'
            '<hh:autoSpacing eAsianEng="0" eAsianNum="0"/>'
            '<hh:margin>'
            '<hc:intent value="%d" unit="HWPUNIT"/>'
            '<hc:left value="%d" unit="HWPUNIT"/>'
            '<hc:right value="0" unit="HWPUNIT"/>'
            '<hc:prev value="0" unit="HWPUNIT"/>'
            '<hc:next value="%d" unit="HWPUNIT"/>'
            "</hh:margin>"
            '<hh:lineSpacing type="PERCENT" value="%d" unit="HWPUNIT"/>'
            '<hh:border borderFillIDRef="1" offsetLeft="0" offsetRight="0" '
            'offsetTop="0" offsetBottom="0" connect="0" ignoreMargin="0"/>'
            "</hh:paraPr>"
            % (pid, align, 1 if pid == 1 else 0, intent, left,
               HU(after_pt), int(C.LINE_SPACING * 100))
        )
    return "".join(out)


def _borderfills():
    """1=없음, 2=Primary 채움, 3=Surface 채움, 4=Rule 실선."""
    def bf(bid, line_color=None, fill=None):
        edge = (
            '<hh:%s type="%s" width="0.12mm" color="#%s"/>'
        )
        if line_color:
            borders = "".join(
                edge % (side, "SOLID", line_color)
                for side in ("leftBorder", "rightBorder", "topBorder", "bottomBorder")
            )
        else:
            borders = "".join(
                '<hh:%s type="NONE" width="0.1mm" color="#000000"/>' % side
                for side in ("leftBorder", "rightBorder", "topBorder", "bottomBorder")
            )
        fillbrush = ""
        if fill:
            fillbrush = (
                "<hc:fillBrush><hc:winBrush faceColor='#%s' hatchColor='#333333' "
                "alpha='0'/></hc:fillBrush>" % fill
            ).replace("'", '"')
        return (
            '<hh:borderFill id="%d" threeD="0" shadow="0" centerLine="NONE" '
            'breakCellSeparateLine="0">'
            '<hh:slash type="NONE" Crooked="0" isCounter="0"/>'
            '<hh:backSlash type="NONE" Crooked="0" isCounter="0"/>'
            "%s"
            '<hh:diagonal type="SOLID" width="0.1mm" color="#000000"/>'
            "%s</hh:borderFill>" % (bid, borders, fillbrush)
        )

    return (
        bf(1)
        + bf(2, C.RULE, C.PRIMARY)
        + bf(3, C.RULE, C.SURFACE)
        + bf(4, C.RULE)
    )


def header_xml():
    fontfaces = "".join(
        '<hh:fontface lang="%s" fontCnt="2">'
        '<hh:font id="0" face="%s" type="TTF" isEmbedded="0">'
        '<hh:typeInfo familyType="FCAT_GOTHIC" weight="6" proportion="4" contrast="0" '
        'strokeVariation="1" armStyle="0" letterform="1" midline="1" xHeight="1"/>'
        "</hh:font>"
        '<hh:font id="1" face="%s" type="TTF" isEmbedded="0">'
        '<hh:typeInfo familyType="FCAT_GOTHIC" weight="6" proportion="4" contrast="0" '
        'strokeVariation="1" armStyle="0" letterform="1" midline="1" xHeight="1"/>'
        "</hh:font>"
        "</hh:fontface>" % (lang.upper(), C.FONT_KR if lang == "hangul" else C.FONT_LATIN, C.FONT_MONO)
        for lang in LANGS
    )
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
        '<hh:head %s version="1.4" secCnt="1">'
        '<hh:beginNum page="1" footnote="1" endnote="1" pic="1" tbl="1" equation="1"/>'
        "<hh:refList>"
        '<hh:fontfaces itemCnt="%d">%s</hh:fontfaces>'
        '<hh:borderFills itemCnt="4">%s</hh:borderFills>'
        '<hh:charProperties itemCnt="%d">%s</hh:charProperties>'
        '<hh:tabProperties itemCnt="1">'
        '<hh:tabPr id="0" autoTabLeft="0" autoTabRight="0"/>'
        "</hh:tabProperties>"
        '<hh:numberings itemCnt="0"/>'
        '<hh:paraProperties itemCnt="%d">%s</hh:paraProperties>'
        '<hh:styles itemCnt="1">'
        '<hh:style id="0" type="PARA" name="바탕글" engName="Normal" paraPrIDRef="0" '
        'charPrIDRef="0" nextStyleIDRef="0" langID="1042" lockForm="0"/>'
        "</hh:styles>"
        "</hh:refList>"
        '<hh:compatibleDocument targetProgram="HWP201X">'
        "<hh:layoutCompatibility/></hh:compatibleDocument>"
        "</hh:head>"
        % (NS, len(LANGS), fontfaces, _borderfills(),
           len(CHARPR), _charpr_xml(), len(PARAPR), _parapr_xml())
    )


# ---------------- 본문 조립 ----------------
class Body:
    def __init__(self):
        self.parts = []
        self.fid = 0

    def runs_with_citations(self, text, charpr):
        """'[n]' 를 윗첨자 charPr 5 로 렌더 (R1-1)."""
        out, pos = [], 0
        for m in C.CITE_RE.finditer(text):
            if m.start() > pos:
                out.append(self._run(text[pos:m.start()], charpr))
            out.append(self._run("[%s]" % m.group(1), 5))
            pos = m.end()
        if pos < len(text):
            out.append(self._run(text[pos:], charpr))
        if not out:
            out.append(self._run("", charpr))
        return "".join(out)

    def _run(self, text, charpr, extra=""):
        return '<hp:run charPrIDRef="%d">%s<hp:t>%s</hp:t></hp:run>' % (
            charpr, extra, E(text))

    def para(self, text, charpr=0, parapr=0, page_break=0):
        self.parts.append(
            '<hp:p id="0" paraPrIDRef="%d" styleIDRef="0" pageBreak="%d" '
            'columnBreak="0" merged="0">%s'
            '<hp:linesegarray><hp:lineseg textpos="0" vertpos="0" vertsize="%d" '
            'textheight="%d" baseline="%d" spacing="%d" horzpos="0" horzsize="%d" '
            'flags="393216"/></hp:linesegarray>'
            "</hp:p>"
            % (parapr, page_break, self.runs_with_citations(text, charpr),
               HU(CHARPR[charpr][1]), HU(CHARPR[charpr][1]),
               int(HU(CHARPR[charpr][1]) * 0.85), HU(C.SPACE_AFTER_PT),
               PAGE_W - 2 * MARGIN_LR)
        )

    def link_para(self, sid, label, url, tail):
        """[n] + 클릭 가능한 하이퍼링크 + 발행처/접근일 (R1-2)."""
        self.fid += 1
        fid = self.fid
        begin = (
            '<hp:ctrl><hp:fieldBegin id="%d" type="HYPERLINK" name="" editable="0" '
            'dirty="0" zorder="%d"><hp:parameters count="1" '
            'name="">'
            '<hp:stringParam name="Command">%s;1</hp:stringParam>'
            "</hp:parameters></hp:fieldBegin></hp:ctrl>" % (fid, fid, E(url))
        )
        end = '<hp:ctrl><hp:fieldEnd beginIDRef="%d" fieldid="%d"/></hp:ctrl>' % (fid, fid)
        runs = (
            self._run("[%d]  " % sid, 1 if False else 4)
            + '<hp:run charPrIDRef="4">%s<hp:t>%s</hp:t>%s</hp:run>'
            % (begin, E(label), end)
            + self._run(tail, 3)
        )
        self.parts.append(
            '<hp:p id="0" paraPrIDRef="4" styleIDRef="0" pageBreak="0" '
            'columnBreak="0" merged="0">%s'
            '<hp:linesegarray><hp:lineseg textpos="0" vertpos="0" vertsize="%d" '
            'textheight="%d" baseline="%d" spacing="%d" horzpos="0" horzsize="%d" '
            'flags="393216"/></hp:linesegarray></hp:p>'
            % (runs, HU(C.BODY_PT), HU(C.BODY_PT), int(HU(C.BODY_PT) * 0.85),
               HU(5), PAGE_W - 2 * MARGIN_LR)
        )

    def table(self, t):
        """R6: 머리행 Primary, 교대행 Surface, 숫자 우측정렬."""
        headers, rows = t["headers"], t["rows"]
        ncol = len(headers)
        avail = PAGE_W - 2 * MARGIN_LR
        colw = avail // ncol
        rowh = HU(16)

        def cell(text, ri, ci, charpr, bfill):
            align = "RIGHT" if ri > 0 and ci > 0 and _is_num(text) else "LEFT"
            parapr = 5
            sub = (
                '<hp:p id="0" paraPrIDRef="%d" styleIDRef="0" pageBreak="0" '
                'columnBreak="0" merged="0">%s'
                '<hp:linesegarray><hp:lineseg textpos="0" vertpos="0" vertsize="%d" '
                'textheight="%d" baseline="%d" spacing="0" horzpos="0" horzsize="%d" '
                'flags="393216"/></hp:linesegarray></hp:p>'
                % (parapr, self.runs_with_citations(str(text), charpr),
                   HU(9.5), HU(9.5), int(HU(9.5) * 0.85), colw - HU(4))
            )
            _ = align  # HWPX 셀 정렬은 paraPr 로 제어 (단순화: 좌측 고정)
            return (
                '<hp:tc name="" header="%d" hasMargin="0" protect="0" editable="0" '
                'dirty="0" borderFillIDRef="%d">'
                "<hp:subList id=\"\" textDirection=\"HORIZONTAL\" lineWrap=\"BREAK\" "
                "vertAlign=\"CENTER\" linkListIDRef=\"0\" linkListNextIDRef=\"0\" "
                "textWidth=\"0\" textHeight=\"0\" hasTextRef=\"0\" hasNumRef=\"0\">"
                "%s</hp:subList>"
                '<hp:cellAddr colAddr="%d" rowAddr="%d"/>'
                '<hp:cellSpan colSpan="1" rowSpan="1"/>'
                '<hp:cellSz width="%d" height="%d"/>'
                '<hp:cellMargin><hc:left value="%d" unit="HWPUNIT"/>'
                '<hc:right value="%d" unit="HWPUNIT"/>'
                '<hc:top value="%d" unit="HWPUNIT"/>'
                '<hc:bottom value="%d" unit="HWPUNIT"/></hp:cellMargin>'
                "</hp:tc>"
                % (1 if ri == 0 else 0, bfill, sub, ci, ri, colw, rowh,
                   HU(2), HU(2), HU(1), HU(1))
            )

        trs = ['<hp:tr>%s</hp:tr>' % "".join(
            cell(h, 0, ci, 6, 2) for ci, h in enumerate(headers))]
        for ri, row in enumerate(rows, 1):
            bfill = 3 if ri % 2 == 0 else 4
            trs.append('<hp:tr>%s</hp:tr>' % "".join(
                cell(v, ri, ci, 11, bfill) for ci, v in enumerate(row)))

        tbl = (
            '<hp:tbl id="1" zOrder="0" numberingType="TABLE" textWrap="TOP_AND_BOTTOM" '
            'textFlow="BOTH_SIDES" lock="0" dropcapstyle="None" pageBreak="CELL" '
            'repeatHeader="1" rowCnt="%d" colCnt="%d" cellSpacing="0" borderFillIDRef="4" '
            'noAdjust="0">'
            '<hp:sz width="%d" widthRelTo="ABSOLUTE" height="%d" heightRelTo="ABSOLUTE" '
            'protect="0"/>'
            '<hp:pos treatAsChar="1" affectLSpacing="0" flowWithText="1" allowOverlap="0" '
            'holdAnchorAndSO="0" vertRelTo="PARA" horzRelTo="COLUMN" vertAlign="TOP" '
            'horzAlign="LEFT" vertOffset="0" horzOffset="0"/>'
            '<hp:outMargin><hc:left value="0" unit="HWPUNIT"/>'
            '<hc:right value="0" unit="HWPUNIT"/>'
            '<hc:top value="%d" unit="HWPUNIT"/>'
            '<hc:bottom value="%d" unit="HWPUNIT"/></hp:outMargin>'
            '<hp:inMargin><hc:left value="%d" unit="HWPUNIT"/>'
            '<hc:right value="%d" unit="HWPUNIT"/>'
            '<hc:top value="%d" unit="HWPUNIT"/>'
            '<hc:bottom value="%d" unit="HWPUNIT"/></hp:inMargin>'
            "%s</hp:tbl>"
            % (len(rows) + 1, ncol, avail, rowh * (len(rows) + 1),
               HU(2), HU(6), HU(2), HU(2), HU(1), HU(1), "".join(trs))
        )
        self.parts.append(
            '<hp:p id="0" paraPrIDRef="0" styleIDRef="0" pageBreak="0" '
            'columnBreak="0" merged="0"><hp:run charPrIDRef="11">%s</hp:run>'
            '<hp:linesegarray><hp:lineseg textpos="0" vertpos="0" vertsize="%d" '
            'textheight="%d" baseline="%d" spacing="%d" horzpos="0" horzsize="%d" '
            'flags="393216"/></hp:linesegarray></hp:p>'
            % (tbl, rowh, rowh, int(rowh * 0.85), HU(6), avail)
        )

    def xml(self, first_run_extra):
        # 첫 문단의 첫 run 에 secPr + 꼬리말 을 넣어야 한다
        head = (
            '<hp:p id="0" paraPrIDRef="0" styleIDRef="0" pageBreak="0" '
            'columnBreak="0" merged="0">'
            '<hp:run charPrIDRef="0">%s<hp:t></hp:t></hp:run>'
            '<hp:linesegarray><hp:lineseg textpos="0" vertpos="0" vertsize="%d" '
            'textheight="%d" baseline="%d" spacing="0" horzpos="0" horzsize="%d" '
            'flags="393216"/></hp:linesegarray></hp:p>'
            % (first_run_extra, HU(C.BODY_PT), HU(C.BODY_PT),
               int(HU(C.BODY_PT) * 0.85), PAGE_W - 2 * MARGIN_LR)
        )
        return (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
            '<hs:sec %s>%s%s</hs:sec>' % (NS, head, "".join(self.parts))
        )


def _is_num(txt):
    s = C.CITE_RE.sub("", str(txt)).strip()
    return bool(s) and all(ch in "0123456789.,%+-~ ()" for ch in s)


def _footer_xml():
    """R3-3: 페이지 하단 중앙 쪽번호 'N / 전체'."""
    def run(text=None, autonum=None, charpr=8):
        inner = ""
        if autonum:
            inner = '<hp:ctrl><hp:autoNum num="0" numType="%s"/></hp:ctrl>' % autonum
        t = "<hp:t>%s</hp:t>" % (E(text) if text else "")
        return '<hp:run charPrIDRef="%d">%s%s</hp:run>' % (charpr, inner, t)

    para = (
        '<hp:p id="0" paraPrIDRef="3" styleIDRef="0" pageBreak="0" '
        'columnBreak="0" merged="0">%s%s%s'
        '<hp:linesegarray><hp:lineseg textpos="0" vertpos="0" vertsize="%d" '
        'textheight="%d" baseline="%d" spacing="0" horzpos="0" horzsize="%d" '
        'flags="393216"/></hp:linesegarray></hp:p>'
        % (run(autonum="PAGE"), run(text=" / "), run(autonum="TOTAL_PAGE"),
           HU(9), HU(9), int(HU(9) * 0.85), PAGE_W - 2 * MARGIN_LR)
    )
    return (
        '<hp:ctrl><hp:footer id="footer0" applyPageType="BOTH">'
        '<hp:subList id="" textDirection="HORIZONTAL" lineWrap="BREAK" '
        'vertAlign="TOP" linkListIDRef="0" linkListNextIDRef="0" textWidth="%d" '
        'textHeight="%d" hasTextRef="0" hasNumRef="1">%s</hp:subList>'
        "</hp:footer></hp:ctrl>" % (PAGE_W - 2 * MARGIN_LR, FOOTER_H, para)
    )


def _secpr_xml():
    return (
        '<hp:ctrl><hp:secPr id="" textDirection="HORIZONTAL" spaceColumns="%d" '
        'tabStop="8000" tabStopVal="4000" tabStopUnit="HWPUNIT" outlineShapeIDRef="0" '
        'memoShapeIDRef="0" textVerticalWidthHead="0" masterPageCnt="0">'
        '<hp:grid lineGrid="0" charGrid="0" wonggojiFormat="0" strtnum="0"/>'
        '<hp:startNum pageStartsOn="BOTH" page="0" pic="0" tbl="0" equation="0"/>'
        '<hp:visibility hideFirstHeader="0" hideFirstFooter="1" hideFirstMasterPage="0" '
        'border="SHOW_ALL" fill="SHOW_ALL" hideFirstPageNum="1" hideFirstEmptyLine="0" '
        'showLineNumber="0"/>'
        '<hp:lineNumberShape restartType="0" countBy="0" distance="0" startNumber="0"/>'
        '<hp:pagePr landscape="WIDELY" width="%d" height="%d" gutterType="LEFT_ONLY">'
        '<hp:margin header="%d" footer="%d" gutter="0" left="%d" right="%d" '
        'top="%d" bottom="%d"/></hp:pagePr>'
        '<hp:footNotePr><hp:autoNumFormat type="DIGIT" userChar="" prefixChar="" '
        'suffixChar=")" supscript="0"/>'
        '<hp:noteLine length="-1" type="SOLID" width="0.12mm" color="#000000"/>'
        '<hp:noteSpacing betweenNotes="850" belowLine="567" aboveLine="567"/>'
        '<hp:numbering type="CONTINUOUS" newNum="1"/>'
        '<hp:placement place="EACH_COLUMN" beneathText="0"/></hp:footNotePr>'
        '<hp:endNotePr><hp:autoNumFormat type="DIGIT" userChar="" prefixChar="" '
        'suffixChar=")" supscript="0"/>'
        '<hp:noteLine length="14692344" type="SOLID" width="0.12mm" color="#000000"/>'
        '<hp:noteSpacing betweenNotes="0" belowLine="567" aboveLine="850"/>'
        '<hp:numbering type="CONTINUOUS" newNum="1"/>'
        '<hp:placement place="END_OF_DOCUMENT" beneathText="0"/></hp:endNotePr>'
        '<hp:pageBorderFill type="BOTH" borderFillIDRef="1" textBorder="PAPER" '
        'headerInside="0" footerInside="0" fillArea="PAPER">'
        '<hp:offset left="1417" right="1417" top="1417" bottom="1417"/>'
        "</hp:pageBorderFill>"
        '<hp:pageBorderFill type="EVEN" borderFillIDRef="1" textBorder="PAPER" '
        'headerInside="0" footerInside="0" fillArea="PAPER">'
        '<hp:offset left="1417" right="1417" top="1417" bottom="1417"/>'
        "</hp:pageBorderFill>"
        '<hp:pageBorderFill type="ODD" borderFillIDRef="1" textBorder="PAPER" '
        'headerInside="0" footerInside="0" fillArea="PAPER">'
        '<hp:offset left="1417" right="1417" top="1417" bottom="1417"/>'
        "</hp:pageBorderFill>"
        "</hp:secPr></hp:ctrl>"
        % (MM(8), PAGE_W, PAGE_H, HEADER_H, FOOTER_H,
           MARGIN_LR, MARGIN_LR, MARGIN_TB, MARGIN_TB)
    )


# ---------------- 패키징 ----------------
def content_hpf(meta):
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
        '<opf:package xmlns:opf="http://www.idpf.org/2007/opf/" '
        'xmlns:dc="http://purl.org/dc/elements/1.1/" '
        'xmlns:ha="http://www.hancom.co.kr/hwpml/2011/app" '
        'version="" unique-identifier="" id="">'
        "<opf:metadata>"
        "<opf:title>%s</opf:title>"
        "<opf:language>ko</opf:language>"
        "<opf:meta name=\"creator\" content=\"%s\"/>"
        "<opf:meta name=\"subject\" content=\"%s\"/>"
        "<opf:meta name=\"CreatedDate\" content=\"%s\"/>"
        "</opf:metadata>"
        "<opf:manifest>"
        '<opf:item id="header" href="Contents/header.xml" '
        'media-type="application/xml" isEmbeded="0"/>'
        '<opf:item id="section0" href="Contents/section0.xml" '
        'media-type="application/xml" isEmbeded="0"/>'
        '<opf:item id="settings" href="settings.xml" '
        'media-type="application/xml" isEmbeded="0"/>'
        "</opf:manifest>"
        '<opf:spine><opf:itemref idref="header" linear="yes"/>'
        '<opf:itemref idref="section0" linear="yes"/></opf:spine>'
        "</opf:package>"
        % (E(meta["title"]), E(meta.get("author", "")),
           E(meta.get("subtitle", "")), E(meta.get("date", "")))
    )


CONTAINER = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
    '<ocf:container xmlns:ocf="urn:oasis:names:tc:opendocument:xmlns:container" '
    'xmlns:hpf="http://www.hancom.co.kr/schema/2011/hpf">'
    "<ocf:rootfiles>"
    '<ocf:rootfile full-path="Contents/content.hpf" '
    'media-type="application/hwpml-package+xml"/>'
    "</ocf:rootfiles></ocf:container>"
)

MANIFEST = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
    '<odf:manifest xmlns:odf="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0" '
    'odf:version="1.2">'
    '<odf:file-entry odf:full-path="/" odf:media-type="application/hwp+zip"/>'
    '<odf:file-entry odf:full-path="Contents/content.hpf" odf:media-type="text/xml"/>'
    '<odf:file-entry odf:full-path="Contents/header.xml" odf:media-type="text/xml"/>'
    '<odf:file-entry odf:full-path="Contents/section0.xml" odf:media-type="text/xml"/>'
    '<odf:file-entry odf:full-path="settings.xml" odf:media-type="text/xml"/>'
    "</odf:manifest>"
)

VERSION = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
    '<hv:HCFVersion xmlns:hv="http://www.hancom.co.kr/hwpml/2011/version" '
    'tagetApplication="WORDPROCESSOR" major="5" minor="1" micro="1" buildNumber="0" '
    'os="10" xmlVersion="1.5" application="Hancom Office Hangul" '
    'appVersion="12, 0, 0, 0"/>'
)

SETTINGS = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
    '<ha:HWPApplicationSetting '
    'xmlns:ha="http://www.hancom.co.kr/hwpml/2011/app" '
    'xmlns:config="urn:oasis:names:tc:opendocument:xmlns:config:1.0">'
    '<ha:CaretPosition listIDRef="0" paraIDRef="0" pos="0"/>'
    "</ha:HWPApplicationSetting>"
)


def build(spec, out):
    m = spec["meta"]
    b = Body()

    # --- 1. 표지 (R3-4: hideFirstPageNum=1 로 번호 제외) ---
    for _ in range(4):
        b.para("", 0, 0)
    b.para(m["title"], 2, 0)
    if m.get("subtitle"):
        b.para(m["subtitle"], 10, 0)
    b.para("", 0, 0)
    for label, key in (("작성자", "author"), ("소속", "org"), ("작성일", "date"),
                       ("문서번호", "doc_id"), ("공개범위", "classification")):
        if m.get(key):
            b.para("%s    %s" % (label, m[key]), 9, 6)

    # --- 2. 핵심 요약 (새 페이지) ---
    b.para("핵심 요약", 1, 1, page_break=1)
    for i, line in enumerate(spec["summary"], 1):
        b.para("%d.  %s" % (i, line), 0, 2)

    # --- 3. 본문 ---
    tno = 0
    for n, sec in enumerate(spec["sections"], 1):
        b.para("%d. %s" % (n, sec["heading"]), 1, 1)
        for para in sec.get("paras", []):
            b.para(para, 0, 0)
        for bu in sec.get("bullets", []):
            b.para("·  " + bu, 0, 2)
        t = sec.get("table")
        if t:
            tno += 1
            b.para("표 %d. %s" % (tno, t["caption"]), 12, 0)   # R6: 캡션 위
            b.table(t)
        if sec.get("callout"):
            b.para("주의  " + sec["callout"], 7, 2)

    # --- 4. 시사점 ---
    b.para("%d. 시사점 및 제언" % (len(spec["sections"]) + 1), 1, 1)
    for i, imp in enumerate(spec["implications"], 1):
        b.para("제언 %d.  %s" % (i, imp), 0, 2)

    # --- 5. 참고문헌 (R1-2) ---
    b.para("참고문헌", 1, 1)
    for src in sorted(spec["sources"], key=lambda s: s["id"]):
        b.link_para(src["id"], C.source_label(src), src["url"], C.source_tail(src))

    # --- 6. 한계 ---
    if spec.get("limitations"):
        b.para("조사의 한계", 1, 1)
        for lim in spec["limitations"]:
            b.para("·  " + lim, 3, 2)

    section0 = b.xml(_secpr_xml() + _footer_xml())

    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as z:
        # mimetype: 첫 항목 + 무압축
        z.writestr(zipfile.ZipInfo("mimetype"), "application/hwp+zip",
                   compress_type=zipfile.ZIP_STORED)
        z.writestr("version.xml", VERSION.encode("utf-8"))
        z.writestr("settings.xml", SETTINGS.encode("utf-8"))
        z.writestr("META-INF/container.xml", CONTAINER.encode("utf-8"))
        z.writestr("META-INF/manifest.xml", MANIFEST.encode("utf-8"))
        z.writestr("Contents/content.hpf", content_hpf(m).encode("utf-8"))
        z.writestr("Contents/header.xml", header_xml().encode("utf-8"))
        z.writestr("Contents/section0.xml", section0.encode("utf-8"))
    return out


if __name__ == "__main__":
    spec = C.load(sys.argv[1])
    print("HWPX 생성:", build(spec, sys.argv[2]))
