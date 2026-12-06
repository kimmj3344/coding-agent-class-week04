# -*- coding: utf-8 -*-
"""
산출물 검증기 - 생성된 파일을 실제로 열어 style-rules.md 준수를 확인한다.
사용: python verify_output.py spec.json out.docx out.pptx out.hwpx
사양(spec) 검증과 달리 '파일 안에 정말 들어갔는지'를 본다.
"""
import sys, zipfile, re, json
from lxml import etree
import common as C

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
R = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"

ok, bad = [], []


def chk(cond, label, detail=""):
    (ok if cond else bad).append((label, detail))


# ---------------- DOCX ----------------
def verify_docx(path, spec):
    z = zipfile.ZipFile(path)
    doc = etree.fromstring(z.read("word/document.xml"))
    names = z.namelist()

    # R1-2: 하이퍼링크가 실제 외부 관계로 존재하고 URL 이 spec 과 일치
    rels = etree.fromstring(z.read("word/_rels/document.xml.rels"))
    urls = {
        r.get("Target")
        for r in rels
        if r.get("TargetMode") == "External" and "hyperlink" in r.get("Type", "")
    }
    want = {s["url"] for s in spec["sources"]}
    chk(want <= urls, "R1-2 모든 출처 URL이 클릭 가능한 외부 하이퍼링크로 삽입",
        "%d/%d" % (len(want & urls), len(want)))
    chk(len(doc.iter(W + "hyperlink").__iter__().__length_hint__() or 1) > 0
        if False else len(list(doc.iter(W + "hyperlink"))) >= len(want),
        "R1-2 본문에 hyperlink 요소 존재",
        "%d개" % len(list(doc.iter(W + "hyperlink"))))

    # R1-1: 인용 표기가 윗첨자로 렌더
    sups = 0
    for r in doc.iter(W + "r"):
        t = "".join(x.text or "" for x in r.iter(W + "t"))
        va = r.find(W + "rPr/" + W + "vertAlign")
        if C.CITE_RE.fullmatch(t.strip()) and va is not None and va.get(W + "val") == "superscript":
            sups += 1
    if C.CITE_INLINE:
        chk(sups > 0, "R1-1 인용 '[n]' 이 윗첨자로 렌더", "%d개" % sups)
    else:
        body = "".join(t.text or "" for t in doc.iter(W + "t"))
        # 참고문헌의 '[1]  제목' 표기는 남는다. 본문에만 없어야 한다.
        tail = body[body.rfind("참고 및 출처"):] if "참고 및 출처" in body else ""
        head_only = body[:body.rfind("참고 및 출처")] if "참고 및 출처" in body else body
        left = C.CITE_RE.findall(head_only)
        chk(not left, "R1-1 본문에 인용 표기 '[n]' 없음", "%d개 잔존" % len(left))
        chk(bool(C.CITE_RE.findall(tail)), "R1-1 참고 및 출처에는 번호 유지",
            "%d개" % len(C.CITE_RE.findall(tail)))

    # R3-1: 꼬리말에 PAGE / NUMPAGES 필드, 중앙 정렬
    foot_files = [n for n in names if re.match(r"word/footer\d+\.xml", n)]
    instrs, centered = [], False
    for f in foot_files:
        fx = etree.fromstring(z.read(f))
        instrs += [(e.text or "").strip() for e in fx.iter(W + "instrText")]
        for p in fx.iter(W + "p"):
            j = p.find(W + "pPr/" + W + "jc")
            if j is not None and j.get(W + "val") == "center":
                centered = True
    chk("PAGE" in instrs and "NUMPAGES" in instrs,
        "R3-1 꼬리말에 PAGE/NUMPAGES 필드 삽입", str(sorted(set(instrs))))
    chk(centered, "R3-1 꼬리말 중앙 정렬")

    # R3-4: 표지(첫 섹션)에는 꼬리말 내용 없음 -> 섹션이 2개이고 두 번째에만 footer 참조
    sectPrs = list(doc.iter(W + "sectPr"))
    chk(len(sectPrs) >= 2, "R3-4 표지와 본문이 별도 섹션", "%d개 섹션" % len(sectPrs))
    starts = [e.get(W + "start") for e in doc.iter(W + "pgNumType")]
    chk("1" in starts, "R3-1 본문 페이지 번호 1부터 재시작", str(starts))

    # R4: 양쪽 정렬 금지
    justified = [j for j in doc.iter(W + "jc") if j.get(W + "val") in ("both", "distribute")]
    chk(not justified, "R4 양쪽 정렬 미사용", "%d개 발견" % len(justified))

    # R4: 폰트 2종 + 고정폭 이내
    faces = set()
    for rf in doc.iter(W + "rFonts"):
        for k in ("ascii", "hAnsi", "eastAsia"):
            v = rf.get(W + k)
            if v:
                faces.add(v)
    chk(faces <= {C.FONT_KR, C.FONT_LATIN, C.FONT_MONO},
        "R4 허용 글꼴만 사용", ", ".join(sorted(faces)))

    # R5: 허용 색상만
    allowed = {C.PRIMARY, C.TBL_HEAD, C.ACCENT, C.INK, C.MUTED, C.RULE, C.SURFACE, "FFFFFF", "auto"}
    used = set()
    for e in doc.iter():
        for attr in (W + "val", W + "fill", W + "color"):
            v = e.get(attr)
            if v and re.fullmatch(r"[0-9A-Fa-f]{6}", v or ""):
                used.add(v.upper())
    chk(used <= allowed, "R5 팔레트 외 색상 미사용", ", ".join(sorted(used - allowed)) or "위반 없음")

    # R5: Accent 사용 상한
    acc = sum(1 for e in doc.iter(W + "color") if (e.get(W + "val") or "").upper() == C.ACCENT)
    chk(acc <= C.ACCENT_MAX_USES * 4, "R5 Accent 과다 사용 아님", "%d개 run" % acc)

    # R6: 표 머리행 Primary 배경 + 반복 머리행
    tbls = list(doc.iter(W + "tbl"))
    hdr_ok = rep_ok = 0
    for t in tbls:
        first = t.find(W + "tr")
        if first is None:
            continue
        if first.find(W + "trPr/" + W + "tblHeader") is not None:
            rep_ok += 1
        shd = first.findall(".//" + W + "shd")
        if shd and all((s.get(W + "fill") or "").upper() == C.TBL_HEAD for s in shd):
            hdr_ok += 1
    chk(tbls and hdr_ok == len(tbls), "R6 모든 표 머리행 연한 파랑 배경",
        "%d/%d" % (hdr_ok, len(tbls)))
    chk(tbls and rep_ok == len(tbls), "R6 모든 표 반복 머리행 지정",
        "%d/%d" % (rep_ok, len(tbls)))

    # R6: 머리행은 가운데, 나머지 셀은 오른쪽
    for ti, tbl_el in enumerate(doc.iter(W + "tbl"), 1):
        trs = list(tbl_el.findall(W + "tr"))
        def _al(tc):
            j = tc.find(W + "p/" + W + "pPr/" + W + "jc")
            return j.get(W + "val") if j is not None else "left"
        head_al = {_al(tc) for tc in trs[0].findall(W + "tc")} if trs else set()
        body_al = {_al(tc) for tr in trs[1:] for tc in tr.findall(W + "tc")}
        chk(head_al == {"center"}, "R6 표 %d 머리행 가운데 정렬" % ti, str(sorted(head_al)))
        chk(body_al == {"right"}, "R6 표 %d 본문 셀 오른쪽 정렬" % ti, str(sorted(body_al)))

    # R4: 장 제목 앞 빈 공간 (space_before)
    gaps = []
    for para in doc.iter(W + "p"):
        sz = para.find(".//" + W + "sz")
        sb = para.find(W + "pPr/" + W + "spacing")
        if sz is not None and sz.get(W + "val") == str(int(C.H1_PT * 2)):
            gaps.append(int(sb.get(W + "before")) if sb is not None and sb.get(W + "before") else 0)
    want = int(C.SECTION_GAP_PT * 20)
    chk(gaps and all(g >= want for g in gaps),
        "R4 장 제목 앞 빈 공간 %gpt 이상" % C.SECTION_GAP_PT,
        "최소 %gpt" % (min(gaps) / 20) if gaps else "제목 없음")

    # R2: 출처가 많으면 '참고 및 출처'를 새 페이지로
    if len(spec["sources"]) >= C.SOURCES_PAGE_BREAK_AT:
        breaks = len([e for e in doc.iter(W + "pageBreakBefore")])
        chk(breaks >= 1, "R2 출처 %d건 -> 참고 및 출처를 새 페이지로"
            % len(spec["sources"]), "pageBreakBefore %d개" % breaks)

    # R9: 문단 사이 구분선 없음 (표 테두리는 tblBorders 라 별개)
    if not C.HEADING_RULE:
        pbdrs = [b for b in doc.iter(W + "pBdr")]
        chk(not pbdrs, "R9 문단 구분선 없음", "%d개 발견" % len(pbdrs))

    # R8: 이모지/느낌표 없음
    text = "".join(t.text or "" for t in doc.iter(W + "t"))
    chk("!" not in text, "R8 느낌표 없음")
    chk(not re.search("[\U0001F300-\U0001FAFF]", text), "R8 이모지 없음")

    # 참고문헌 항목 수
    for s in spec["sources"]:
        chk("접근일 %s" % s["accessed"] in text, "R1-3 출처 [%d] 접근일자 표기" % s["id"])
    return text


# ---------------- PPTX ----------------
def verify_pptx(path, spec):
    z = zipfile.ZipFile(path)
    slides = sorted(n for n in z.namelist() if re.match(r"ppt/slides/slide\d+\.xml$", n))
    n_expect = 1 + len(spec["deck"]["slides"]) + 1  # 표지 + 내용 + 참고문헌
    chk(len(slides) == n_expect, "슬라이드 수 일치",
        "%d (기대 %d)" % (len(slides), n_expect))

    # R3-2: 표지 외 모든 슬라이드에 slidenum 필드
    with_fld = []
    sizes = []
    for i, s in enumerate(slides, 1):
        x = etree.fromstring(z.read(s))
        flds = [f for f in x.iter(A + "fld") if f.get("type") == "slidenum"]
        if flds:
            with_fld.append(i)
        for r in x.iter(A + "rPr"):
            if r.get("sz"):
                sizes.append(int(r.get("sz")))
    chk(1 not in with_fld, "R3-4 표지 슬라이드에 번호 없음")
    chk(set(with_fld) == set(range(2, len(slides) + 1)),
        "R3-2 표지 외 모든 슬라이드에 slidenum 필드", "번호 있는 슬라이드 %s" % with_fld)

    # R3-2: 번호 위치가 우측 하단 (마지막 텍스트박스 우측정렬)
    x2 = etree.fromstring(z.read(slides[1]))
    rights = [p.get("algn") for p in x2.iter(A + "pPr")]
    chk("r" in rights, "R3-2 슬라이드 번호 우측 정렬")

    # R7: 본문 18pt 하한 (주석 10pt, 참고문헌 11~12pt 는 예외로 허용)
    body_like = [s for s in sizes if s not in (
        int(C.SLIDE_NOTE_PT * 100), 1100, 1200,
        int(C.SLIDE_BODY_PT * 0.8 * 100))]
    too_small = [s for s in body_like if s < C.SLIDE_BODY_PT * 100]
    chk(not too_small, "R7 본문 18pt 하한 준수", "위반 %s" % sorted(set(too_small)))

    # R1-2: 참고문헌 슬라이드 하이퍼링크
    urls = set()
    for n in z.namelist():
        if re.match(r"ppt/slides/_rels/slide\d+\.xml\.rels$", n):
            rx = etree.fromstring(z.read(n))
            urls |= {
                r.get("Target") for r in rx
                if r.get("TargetMode") == "External"
            }
    want = {s["url"] for s in spec["sources"]}
    chk(want <= urls, "R1-2 모든 출처 URL이 슬라이드 하이퍼링크로 삽입",
        "%d/%d" % (len(want & urls), len(want)))

    # R9: 슬라이드 제목 아래 강조선 없음
    if not C.HEADING_RULE:
        thin = 0
        for sl in slides[1:]:            # 표지의 상단 띠는 제외
            x = etree.fromstring(z.read(sl))
            for ext in x.iter(A + "ext"):
                cy, cx = ext.get("cy"), ext.get("cx")
                if cy and cx and int(cy) < 90000 and int(cx) > 900000:
                    thin += 1
        chk(thin == 0, "R9 슬라이드 제목 아래 강조선 없음", "%d개 발견" % thin)

    # R7: 그림자 금지
    shadows = 0
    for s in slides:
        x = etree.fromstring(z.read(s))
        shadows += len(list(x.iter(A + "outerShdw")))
    chk(shadows == 0, "R7 그림자 효과 없음", "%d개" % shadows)

    # R7: 불릿 5개 이하 (spec 단계에서 검증되지만 재확인)
    for i, sl in enumerate(spec["deck"]["slides"], 1):
        chk(len(sl.get("bullets", [])) <= 5, "R7 슬라이드 %d 불릿 5개 이하" % i)

    # R5: 팔레트
    allowed = {C.PRIMARY, C.TBL_HEAD, C.ACCENT, C.INK, C.MUTED, C.RULE, C.SURFACE, "FFFFFF"}
    used = set()
    for s in slides:
        x = etree.fromstring(z.read(s))
        used |= {(e.get("val") or "").upper() for e in x.iter(A + "srgbClr")}
    used.discard("")
    chk(used <= allowed, "R5 팔레트 외 색상 미사용", ", ".join(sorted(used - allowed)) or "위반 없음")


# ---------------- HWPX ----------------
def verify_hwpx(path, spec):
    """python-hwpx 로 생성한 HWPX 를 검증한다.

    이전 구현(직접 조립)은 ZIP/XML 검사를 전부 통과했지만 한글에서 열리지 않았다.
    그래서 여기서는 공식 OWPML XSD 스키마 검증을 1순위로 돌린다.
    """
    z = zipfile.ZipFile(path)
    infos = z.infolist()

    # 패키지 구조
    chk(infos[0].filename == "mimetype", "HWPX mimetype 이 ZIP 첫 항목",
        infos[0].filename)
    chk(infos[0].compress_type == zipfile.ZIP_STORED,
        "HWPX mimetype 무압축(ZIP_STORED)")
    chk(z.read("mimetype") == b"application/hwp+zip", "HWPX mimetype 값 정확")
    need = {"version.xml", "META-INF/container.xml",
            "Contents/header.xml", "Contents/section0.xml"}
    have = set(z.namelist())
    chk(need <= have, "HWPX 필수 구성 파일 존재",
        ", ".join(sorted(need - have)) or "모두 존재")

    # 모든 XML well-formed
    for n in z.namelist():
        if n.endswith((".xml", ".hpf")):
            try:
                etree.fromstring(z.read(n))
            except Exception as e:
                chk(False, "HWPX %s XML 파싱" % n, str(e)[:80])

    # *** 공식 OWPML XSD 스키마 검증 (가장 중요) ***
    try:
        from hwpx.document import HwpxDocument
        doc = HwpxDocument.open(path)
        rep = doc.validate()
        errs = list(rep.errors)
        chk(rep.ok and not errs, "HWPX 공식 OWPML XSD 스키마 검증",
            "오류 %d건 / 검증 파트 %s" % (len(errs), list(rep.validated_parts)))
        for e in errs[:5]:
            chk(False, "HWPX 스키마 오류", str(e)[:100])
    except ImportError:
        chk(False, "HWPX 스키마 검증 불가", "python-hwpx 미설치")

    sec = etree.fromstring(z.read("Contents/section0.xml"))
    head_x = etree.fromstring(z.read("Contents/header.xml"))
    HP = "{http://www.hancom.co.kr/hwpml/2011/paragraph}"
    HH = "{http://www.hancom.co.kr/hwpml/2011/head}"
    sec_s = z.read("Contents/section0.xml").decode("utf-8")

    # R3-3: 쪽번호 'N / 전체'
    nums = [e.get("numType") for e in sec.iter(HP + "autoNum")]
    chk("PAGE" in nums and "TOTAL_PAGE" in nums,
        "R3-3 쪽번호 'N / 전체' autoNum 삽입", str(sorted(set(nums))))
    chk(sec.find(".//" + HP + "footer") is not None, "R3-3 꼬리말(footer) 존재")
    pn = sec.find(".//" + HP + "pageNum")
    chk(pn is not None and "BOTTOM_CENTER" in (pn.get("pos") or ""),
        "R3-3 쪽번호 위치 하단 중앙", pn.get("pos") if pn is not None else "없음")

    # R3-4: 표지 쪽번호 숨김 + 불리언 표기 통일
    vis = sec.find(".//" + HP + "visibility")
    chk(vis is not None and vis.get("hideFirstPageNum") in ("1", "true"),
        "R3-4 표지 쪽번호 숨김 설정",
        vis.get("hideFirstPageNum") if vis is not None else "없음")
    if vis is not None:
        mixed = {v for v in vis.attrib.values() if v in ("true", "false")}
        chk(not mixed, "HWPX visibility 불리언 표기 1/0 으로 통일",
            "'true'/'false' 잔존" if mixed else "통일됨")

    # R1-2: 하이퍼링크
    missing = [s["url"] for s in spec["sources"] if s["url"] not in sec_s]
    chk(not missing, "R1-2 모든 출처 URL이 HYPERLINK 필드에 삽입",
        "누락 %d건" % len(missing))
    fb = len(list(sec.iter(HP + "fieldBegin")))
    fe = len(list(sec.iter(HP + "fieldEnd")))
    chk(fb >= len(spec["sources"]) and fb == fe,
        "R1-2 fieldBegin/fieldEnd 짝이 맞음", "begin %d / end %d" % (fb, fe))

    # R1-1: 인용 윗첨자용 charPr 정의
    n_sup = len(list(head_x.iter(HH + "supscript")))
    if C.CITE_INLINE:
        chk(n_sup > 0, "R1-1 HWPX 인용 윗첨자 charPr 정의", "%d개" % n_sup)
    else:
        body_txt = "".join(t.text or "" for t in sec.iter(HP + "t"))
        cut = body_txt.rfind("참고 및 출처")
        left = C.CITE_RE.findall(body_txt[:cut] if cut > 0 else body_txt)
        chk(not left, "R1-1 HWPX 본문에 인용 표기 없음", "%d개 잔존" % len(left))

    # 참조 무결성
    cids = {e.get("id") for e in head_x.iter(HH + "charPr")}
    pids = {e.get("id") for e in head_x.iter(HH + "paraPr")}
    used_c = {e.get("charPrIDRef") for e in sec.iter(HP + "run")} - {None}
    used_p = {e.get("paraPrIDRef") for e in sec.iter(HP + "p")} - {None}
    chk(used_c <= cids, "HWPX charPrIDRef 전부 정의됨", str(sorted(used_c - cids)))
    chk(used_p <= pids, "HWPX paraPrIDRef 전부 정의됨", str(sorted(used_p - pids)))

    # R6: 표
    tbls = list(sec.iter(HP + "tbl"))
    n_expect = sum(1 for s in spec["sections"] if s.get("table"))
    chk(len(tbls) == n_expect, "HWPX 표 개수 일치",
        "%d (기대 %d)" % (len(tbls), n_expect))
    for i, t in enumerate(tbls, 1):
        chk(t.get("repeatHeader") == "1", "R6 HWPX 표 %d 반복 머리행" % i,
            t.get("repeatHeader"))
        tr = t.find(HP + "tr")
        tcs = tr.findall(HP + "tc") if tr is not None else []
        chk(tcs and all(tc.get("header") == "1" for tc in tcs),
            "R6 HWPX 표 %d 머리행 header 속성" % i)

    # 캡션 (R6: 표 위)
    caps = list(sec.iter(HP + "caption"))
    chk(len(caps) == len(tbls), "R6 HWPX 모든 표에 캡션",
        "%d/%d" % (len(caps), len(tbls)))
    chk(all((c.get("side") or "TOP").upper() == "TOP" for c in caps),
        "R6 HWPX 캡션이 표 위")

    # R2: 출처가 많으면 새 페이지
    # python-hwpx 는 쪽나눔을 hp:p/@pageBreak 가 아니라 header.xml 의
    # paraPr/breakSetting/@pageBreakBefore 에 저장한다.
    if len(spec["sources"]) >= C.SOURCES_PAGE_BREAK_AT:
        breaking = set()
        for pp in head_x.iter(HH + "paraPr"):
            bs = pp.find(HH + "breakSetting")
            if bs is not None and bs.get("pageBreakBefore") == "1":
                breaking.add(pp.get("id"))
        # '참고 및 출처' 제목 문단이 그 paraPr 를 참조하는지 확인
        hit = False
        for p_ in sec.iter(HP + "p"):
            txt = "".join(t.text or "" for t in p_.iter(HP + "t"))
            if "참고 및 출처" in txt and p_.get("paraPrIDRef") in breaking:
                hit = True
        chk(hit, "R2 HWPX 참고 및 출처가 새 페이지에서 시작",
            "쪽나눔 paraPr %s" % sorted(breaking))

    # R9: 문단 구분선 없음
    if not C.HEADING_RULE:
        # borderFillIDRef 숫자만 보면 안 된다. 그 borderFill 이 실제로 선을
        # 그리는지(테두리 type 이 NONE 이 아닌지) 확인해야 한다.
        def _draws_line(bf_id):
            for bf in head_x.iter(HH + "borderFill"):
                if bf.get("id") != bf_id:
                    continue
                for side in ("leftBorder", "rightBorder", "topBorder", "bottomBorder"):
                    e = bf.find(HH + side)
                    if e is not None and (e.get("type") or "NONE").upper() != "NONE":
                        return True
            return False

        used = {p_.get("paraPrIDRef") for p_ in sec.iter(HP + "p")} - {None}
        bordered = []
        for pp in head_x.iter(HH + "paraPr"):
            if pp.get("id") not in used:
                continue
            b = pp.find(HH + "border")
            if b is not None and _draws_line(b.get("borderFillIDRef") or ""):
                bordered.append(pp.get("id"))
        chk(not bordered, "R9 HWPX 문단 구분선 없음",
            "선을 그리는 paraPr %s" % bordered if bordered else "없음")

    # 내용
    text = "".join(t.text or "" for t in sec.iter(HP + "t"))
    chk(spec["meta"]["title"] in text, "HWPX 표지 제목 포함")
    chk("참고 및 출처" in text, "HWPX 참고 및 출처 절 포함")
    chk("조사의 한계" in text, "HWPX 한계 절 포함")
    # R2: 참고 및 출처가 문서의 마지막 장이어야 한다
    chk(text.rfind("참고 및 출처") > text.rfind("조사의 한계"),
        "R2 HWPX 참고 및 출처가 마지막 장")
    chk("!" not in text, "R8 HWPX 느낌표 없음")
    chk(not re.search("[🌀-🫿]", text), "R8 HWPX 이모지 없음")
    for s in spec["sources"]:
        chk("접근일 %s" % s["accessed"] in text,
            "R1-3 HWPX 출처 [%d] 접근일자" % s["id"])
    return text


# ---------------- main ----------------
def _report():
    for label, detail in ok:
        print("  통과  %s%s" % (label, ("  (%s)" % detail) if detail else ""))
    if bad:
        print("\n  --- 실패 ---")
        for label, detail in bad:
            print("  실패  %s%s" % (label, ("  (%s)" % detail) if detail else ""))
    print("\n결과: 통과 %d / 실패 %d" % (len(ok), len(bad)))
    return 1 if bad else 0


if __name__ == "__main__":
    args = sys.argv[1:]
    spec_path = args[0]
    with open(spec_path, encoding="utf-8") as f:
        spec = json.load(f)

    paths = {}
    if len(args) == 4 and not args[1].startswith("--"):
        paths = {"docx": args[1], "pptx": args[2], "hwpx": args[3]}   # 기존 호출 방식
    else:
        i = 1
        while i < len(args) - 1:
            if args[i] in ("--docx", "--pptx", "--hwpx"):
                paths[args[i][2:]] = args[i + 1]
                i += 2
            else:
                i += 1

    for fmt, fn in (("docx", verify_docx), ("pptx", verify_pptx), ("hwpx", verify_hwpx)):
        if fmt in paths:
            print("=" * 66)
            print("%s 검증: %s" % (fmt.upper(), paths[fmt]))
            print("=" * 66)
            fn(paths[fmt], spec)

    if not paths:
        print("검증할 파일이 없다. 사용: verify_output.py spec.json "
              "[--docx out.docx] [--pptx out.pptx] [--hwpx out.hwpx]")
        sys.exit(2)
    sys.exit(_report())
