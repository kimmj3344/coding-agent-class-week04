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
    chk(sups > 0, "R1-1 인용 '[n]' 이 윗첨자로 렌더", "%d개" % sups)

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
    allowed = {C.PRIMARY, C.ACCENT, C.INK, C.MUTED, C.RULE, C.SURFACE, "FFFFFF", "auto"}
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
        if shd and all((s.get(W + "fill") or "").upper() == C.PRIMARY for s in shd):
            hdr_ok += 1
    chk(tbls and hdr_ok == len(tbls), "R6 모든 표 머리행 Primary 배경",
        "%d/%d" % (hdr_ok, len(tbls)))
    chk(tbls and rep_ok == len(tbls), "R6 모든 표 반복 머리행 지정",
        "%d/%d" % (rep_ok, len(tbls)))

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
    allowed = {C.PRIMARY, C.ACCENT, C.INK, C.MUTED, C.RULE, C.SURFACE, "FFFFFF"}
    used = set()
    for s in slides:
        x = etree.fromstring(z.read(s))
        used |= {(e.get("val") or "").upper() for e in x.iter(A + "srgbClr")}
    used.discard("")
    chk(used <= allowed, "R5 팔레트 외 색상 미사용", ", ".join(sorted(used - allowed)) or "위반 없음")


# ---------------- HWPX ----------------
def verify_hwpx(path, spec):
    z = zipfile.ZipFile(path)
    infos = z.infolist()

    # 패키지 구조
    chk(infos[0].filename == "mimetype", "HWPX mimetype 이 ZIP 첫 항목",
        infos[0].filename)
    chk(infos[0].compress_type == zipfile.ZIP_STORED,
        "HWPX mimetype 무압축(ZIP_STORED)")
    chk(z.read("mimetype") == b"application/hwp+zip", "HWPX mimetype 값 정확")
    need = {"version.xml", "settings.xml", "META-INF/container.xml",
            "META-INF/manifest.xml", "Contents/content.hpf",
            "Contents/header.xml", "Contents/section0.xml"}
    have = set(z.namelist())
    chk(need <= have, "HWPX 필수 구성 파일 존재", ", ".join(sorted(need - have)) or "모두 존재")

    # 모든 XML 이 well-formed
    for n in z.namelist():
        if n.endswith((".xml", ".hpf")):
            try:
                etree.fromstring(z.read(n))
            except Exception as e:
                chk(False, "HWPX %s XML 파싱" % n, str(e)[:80])
            else:
                chk(True, "HWPX %s XML well-formed" % n)

    head = etree.fromstring(z.read("Contents/header.xml"))
    sec = etree.fromstring(z.read("Contents/section0.xml"))
    HH = "{http://www.hancom.co.kr/hwpml/2011/head}"
    HP = "{http://www.hancom.co.kr/hwpml/2011/paragraph}"

    # itemCnt 가 실제 자식 수와 일치해야 한다
    for tag, child in (("fontfaces", "fontface"), ("borderFills", "borderFill"),
                       ("charProperties", "charPr"), ("paraProperties", "paraPr"),
                       ("styles", "style")):
        el = head.find(".//" + HH + tag)
        if el is None:
            chk(False, "HWPX header.xml %s 존재" % tag)
            continue
        declared = int(el.get("itemCnt", "-1"))
        actual = len(el.findall(HH + child))
        chk(declared == actual, "HWPX %s itemCnt 일치" % tag,
            "선언 %d / 실제 %d" % (declared, actual))

    # 첫 문단 첫 run 에 secPr
    first_run = sec.find(HP + "p/" + HP + "run")
    chk(first_run is not None and first_run.find(".//" + HP + "secPr") is not None,
        "HWPX 첫 문단 첫 run 에 secPr 포함")

    # R3-3: 꼬리말 + 쪽번호 autoNum
    chk(first_run is not None and first_run.find(".//" + HP + "footer") is not None,
        "R3-3 꼬리말(footer) 존재")
    nums = [e.get("numType") for e in sec.iter(HP + "autoNum")]
    chk("PAGE" in nums and "TOTAL_PAGE" in nums,
        "R3-3 쪽번호 'N / 전체' autoNum 삽입", str(nums))
    # 꼬리말 문단이 중앙정렬 paraPr(3) 참조
    footer = sec.find(".//" + HP + "footer")
    fp = footer.find(".//" + HP + "p") if footer is not None else None
    chk(fp is not None and fp.get("paraPrIDRef") == "3",
        "R3-3 쪽번호 문단 중앙정렬 paraPr 참조")
    vis = sec.find(".//" + HP + "visibility")
    chk(vis is not None and vis.get("hideFirstPageNum") == "1",
        "R3-4 표지 쪽번호 숨김 설정")

    # R1-2: 하이퍼링크 필드가 모든 출처 URL 을 담는다
    cmds = [e.text or "" for e in sec.iter(HP + "stringParam")]
    joined = " ".join(cmds)
    missing = [s["url"] for s in spec["sources"] if s["url"] not in joined]
    chk(not missing, "R1-2 모든 출처 URL이 HYPERLINK 필드에 삽입",
        "누락 %d건" % len(missing))
    fb = len(list(sec.iter(HP + "fieldBegin")))
    fe = len(list(sec.iter(HP + "fieldEnd")))
    chk(fb == fe == len(spec["sources"]),
        "R1-2 fieldBegin/fieldEnd 짝이 맞음", "begin %d / end %d" % (fb, fe))

    # 참조 무결성: 본문이 쓰는 charPr/paraPr id 가 header 에 정의돼 있어야 한다
    cids = {e.get("id") for e in head.iter(HH + "charPr")}
    pids = {e.get("id") for e in head.iter(HH + "paraPr")}
    bids = {e.get("id") for e in head.iter(HH + "borderFill")}
    used_c = {e.get("charPrIDRef") for e in sec.iter(HP + "run")} - {None}
    used_p = {e.get("paraPrIDRef") for e in sec.iter(HP + "p")} - {None}
    used_b = ({e.get("borderFillIDRef") for e in sec.iter(HP + "tc")} |
              {e.get("borderFillIDRef") for e in sec.iter(HP + "tbl")}) - {None}
    chk(used_c <= cids, "HWPX charPrIDRef 전부 정의됨", str(sorted(used_c - cids)))
    chk(used_p <= pids, "HWPX paraPrIDRef 전부 정의됨", str(sorted(used_p - pids)))
    chk(used_b <= bids, "HWPX borderFillIDRef 전부 정의됨", str(sorted(used_b - bids)))

    # R6: 표 머리행 Primary 채움(borderFill 2) + repeatHeader
    for t in sec.iter(HP + "tbl"):
        chk(t.get("repeatHeader") == "1", "R6 HWPX 표 반복 머리행")
        first_tr = t.find(HP + "tr")
        tcs = first_tr.findall(HP + "tc") if first_tr is not None else []
        chk(tcs and all(tc.get("borderFillIDRef") == "2" for tc in tcs),
            "R6 HWPX 표 머리행 Primary 채움")
        chk(tcs and all(tc.get("header") == "1" for tc in tcs),
            "R6 HWPX 표 머리행 header 속성")

    # 본문 텍스트 추출로 내용 확인
    text = "".join(t.text or "" for t in sec.iter(HP + "t"))
    chk(spec["meta"]["title"] in text, "HWPX 표지 제목 포함")
    chk("참고문헌" in text, "HWPX 참고문헌 절 포함")
    chk("!" not in text, "R8 HWPX 느낌표 없음")
    return text


# ---------------- main ----------------
if __name__ == "__main__":
    spec_path, docx_p, pptx_p, hwpx_p = sys.argv[1:5]
    with open(spec_path, encoding="utf-8") as f:
        spec = json.load(f)

    print("=" * 66)
    print("DOCX 검증:", docx_p)
    print("=" * 66)
    dtext = verify_docx(docx_p, spec)

    print("\n" + "=" * 66)
    print("PPTX 검증:", pptx_p)
    print("=" * 66)
    verify_pptx(pptx_p, spec)

    print("\n" + "=" * 66)
    print("HWPX 검증:", hwpx_p)
    print("=" * 66)
    verify_hwpx(hwpx_p, spec)

    for label, detail in ok:
        print("  통과  %s%s" % (label, ("  (%s)" % detail) if detail else ""))
    if bad:
        print("\n  --- 실패 ---")
        for label, detail in bad:
            print("  실패  %s%s" % (label, ("  (%s)" % detail) if detail else ""))
    print("\n결과: 통과 %d / 실패 %d" % (len(ok), len(bad)))
    sys.exit(1 if bad else 0)
