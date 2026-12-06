# -*- coding: utf-8 -*-
"""
report-skill 공통 모듈.
references/style-rules.md 의 수치를 코드로 구현한다.
세 빌더(docx/pptx/hwpx)가 모두 이 모듈을 import 한다.
"""
import json, re, sys, datetime

# ---- 5. 색상 ----------------------------------------------------------
PRIMARY = "1F4E79"
TBL_HEAD = "2F6FAD"     # 표 머리행 배경. Primary 보다 연하되 흰 글자 대비 5.25:1 유지
ACCENT  = "C0504D"
INK     = "262626"
MUTED   = "595959"
RULE    = "D9D9D9"
SURFACE = "F2F2F2"

# ---- 4. 타이포그래피 --------------------------------------------------
FONT_KR    = "맑은 고딕"
FONT_LATIN = "Calibri"
FONT_MONO  = "Consolas"

BODY_PT   = 12          # R4: 제목 외 모든 본문 글자 (표, 참고문헌, 한계 포함)
H1_PT     = 18
H2_PT     = 15          # 본문보다 커야 한다
H3_PT     = 13.5
COVER_TITLE_PT = 26     # 표지 제목
COVER_SUB_PT   = 14     # 표지 부제
CHROME_PT      = 9      # 쪽번호 등 문서 장식 (본문 아님)
LINE_SPACING = 1.4
SPACE_AFTER_PT = 6
SECTION_GAP_PT = 26     # R4: 번호 매긴 장과 장 사이에 두는 빈 공간 (12pt 한 줄 분량)
SOURCES_PAGE_BREAK_AT = 6   # R2: 출처가 이 개수 이상이면 '참고 및 출처'를 새 페이지로

# ---- R1-1: 본문 인용 표기 ------------------------------------------------
# False 면 본문에 [1],[2] 를 찍지 않는다. 출처는 마지막 '참고 및 출처' 장에만 모은다.
# spec 의 [n] 표기는 그대로 둔다 - 인용 무결성 검증(R1-5)에 쓰이기 때문이다.
CITE_INLINE = False

# ---- R6: 표 셀 정렬 ------------------------------------------------------
# 머리행은 가운데, 나머지 모든 셀은 오른쪽. 열이 숫자인지 따지지 않고 일괄 적용한다.
TBL_HEAD_ALIGN = "CENTER"
TBL_BODY_ALIGN = "RIGHT"

SLIDE_TITLE_PT = 28
SLIDE_BODY_PT  = 18      # 절대 하한 (R7)
SLIDE_NOTE_PT  = 10

ACCENT_MAX_USES = 3      # 문서당 Accent 사용 상한

# ---- R9: 문단 사이 구분선 금지 ----------------------------------------
# 제목 아래 가로줄, 슬라이드 제목 아래 강조선 등 문단과 문단 사이를 가르는
# 선을 넣지 않는다. 표 테두리는 데이터 구분에 필요하므로 예외다.
HEADING_RULE = False

CITE_RE = re.compile(r"\[(\d+)\]")
URL_RE  = re.compile(r"^https?://[^\s<>\"]+$")


# ---- 명도 대비 (WCAG) -------------------------------------------------
def _lin(c):
    c = c / 255.0
    return c / 12.92 if c <= 0.03928 else ((c + 0.055) / 1.055) ** 2.4

def luminance(hex6):
    r, g, b = (int(hex6[i:i + 2], 16) for i in (0, 2, 4))
    return 0.2126 * _lin(r) + 0.7152 * _lin(g) + 0.0722 * _lin(b)

def contrast(fg, bg):
    a, b = luminance(fg), luminance(bg)
    hi, lo = max(a, b), min(a, b)
    return (hi + 0.05) / (lo + 0.05)


# ---- 사양(spec) 로딩 + 규칙 검증 --------------------------------------
class SpecError(Exception):
    pass

def collect_text(spec):
    """본문에 등장하는 모든 인용 가능 텍스트를 모아 반환."""
    chunks = []
    chunks.extend(spec.get("summary", []))
    for sec in spec.get("sections", []):
        chunks.extend(sec.get("paras", []))
        chunks.extend(sec.get("bullets", []))
        t = sec.get("table")
        if t:
            chunks.append(t.get("caption", ""))
            chunks.extend(t.get("headers", []))
            for row in t.get("rows", []):
                chunks.extend(str(c) for c in row)
        if sec.get("callout"):
            chunks.append(sec["callout"])
    chunks.extend(spec.get("implications", []))
    chunks.extend(spec.get("limitations", []))
    for sl in spec.get("deck", {}).get("slides", []):
        chunks.append(sl.get("title", ""))
        chunks.extend(sl.get("bullets", []))
    return [c for c in chunks if c]


def validate(spec):
    """style-rules.md 를 기계적으로 검사한다. 위반 시 SpecError."""
    errs, warns = [], []

    # 구조 (R2)
    for key in ("meta", "summary", "sections", "implications", "sources"):
        if key not in spec:
            errs.append(f"R2: 필수 키 '{key}' 누락")
    meta = spec.get("meta", {})
    for key in ("title", "author", "date"):
        if not meta.get(key):
            errs.append(f"R2: meta.{key} 누락")

    # 핵심 요약 정확히 3줄 (R2-2)
    s = spec.get("summary", [])
    if len(s) != 3:
        errs.append(f"R2: 핵심 요약은 정확히 3줄이어야 함 (현재 {len(s)}줄)")

    # 출처 (R1)
    sources = spec.get("sources", [])
    ids = [src.get("id") for src in sources]
    if len(ids) != len(set(ids)):
        errs.append("R1: sources.id 중복")
    for src in sources:
        sid = src.get("id")
        for key in ("title", "publisher", "url", "accessed"):
            if not src.get(key):
                errs.append(f"R1-3: 출처 [{sid}] 의 '{key}' 누락")
        url = src.get("url", "")
        if url and not URL_RE.match(url):
            errs.append(f"R1-2/R8: 출처 [{sid}] URL 형식 오류: {url!r}")
        acc = src.get("accessed", "")
        if acc:
            try:
                datetime.date.fromisoformat(acc)
            except ValueError:
                errs.append(f"R1-3: 출처 [{sid}] accessed 가 YYYY-MM-DD 아님: {acc!r}")

    # 양방향 인용 무결성 (R1-5)
    cited = set()
    for chunk in collect_text(spec):
        cited.update(int(m) for m in CITE_RE.findall(chunk))
    declared = set(i for i in ids if isinstance(i, int))
    missing = sorted(cited - declared)
    unused  = sorted(declared - cited)
    if missing:
        errs.append(f"R1-5: 본문이 인용했으나 참고문헌에 없는 출처: {missing}")
    if unused:
        errs.append(f"R1-5: 참고문헌에 있으나 본문에서 인용되지 않은 출처: {unused}")

    # 금지 사항 (R8)
    emoji = re.compile("[\U0001F300-\U0001FAFF☀-➿]")
    for chunk in collect_text(spec):
        if emoji.search(chunk):
            errs.append(f"R8: 이모지 사용: {chunk[:40]!r}")
        if "!" in chunk or "！" in chunk:
            errs.append(f"R8: 느낌표 사용: {chunk[:40]!r}")
        for phrase in ("많은 전문가", "업계에서는", "알려져 있다"):
            if phrase in chunk and not CITE_RE.search(chunk):
                warns.append(f"R8: 무출처 권위 호소 의심: {chunk[:40]!r}")

    # 슬라이드 (R7)
    for i, sl in enumerate(spec.get("deck", {}).get("slides", []), 1):
        b = sl.get("bullets", [])
        if len(b) > 5:
            errs.append(f"R7: 슬라이드 {i} 불릿 {len(b)}개 (상한 5)")
        if sl.get("kind") != "cover" and not sl.get("source_ids"):
            warns.append(f"R7: 슬라이드 {i} 에 출처 주석 없음")

    # 색상 대비 (R5)
    for name, hexv in (("Ink", INK), ("Muted", MUTED), ("Primary", PRIMARY)):
        c = contrast(hexv, "FFFFFF")
        if c < 4.5:
            errs.append(f"R5: {name}(#{hexv}) 흰 배경 대비 {c:.2f}:1 < 4.5:1")
    c = contrast("FFFFFF", PRIMARY)
    if c < 4.5:
        errs.append(f"R5: 표 머리행 흰 글자/Primary 대비 {c:.2f}:1 < 4.5:1")

    # ---- R10/R11: 분석 보고서 전용 ----
    if spec.get("kind") == "analysis":
        errs += _validate_analysis(spec)

    if errs:
        raise SpecError("규칙 위반 %d건:\n  - %s" % (len(errs), "\n  - ".join(errs)))
    return warns


# R11 자기검토 기준 (사용자 지정)
REVIEW_CRITERIA = {
    "r1": "분석 배경 및 목적이 주어진 데이터와 연관성이 있는가",
    "r2": "문제 정의를 통해 원하는 컬럼 및 데이터 행을 분석 목적에 맞게 적절히 설정하였는가",
    "r3": "데이터 분석의 논리성과 분석 결과에 대한 해석이 적절한가",
    "r4": "분석 결과에 대한 근거 자료를 찾은 후, 해석이 결과를 적절하게 뒷받침하는가",
}
REVIEW_VERDICTS = ("적절", "수정함")       # '미해결' 은 빌드를 막는다
METHOD_KEYWORDS = ("데이터프레임", "병합", "merge", "join", "집계", "groupby",
                   "통계", "연산", "파생", "결측", "피벗", "정렬", "필터")


def _validate_analysis(spec):
    """R10: 분석 보고서가 갖춰야 할 구조. R11: 자기검토 결과."""
    errs = []
    heads = [sec.get("heading", "") for sec in spec.get("sections", [])]

    # R10-1: 분석 배경 및 목적
    if not any(("배경" in h and "목적" in h) for h in heads):
        errs.append("R10-1: '분석 배경 및 목적' 장이 없다 (heading 에 '배경'과 '목적' 포함)")

    # R10-2: 주요 분석 방법 + 구체적 기법
    method_secs = [sec for sec in spec.get("sections", [])
                   if "분석 방법" in sec.get("heading", "")]
    if not method_secs:
        errs.append("R10-2: '주요 분석 방법' 장이 없다")
    else:
        msec = method_secs[0]
        blob = " ".join(list(msec.get("bullets", [])) + list(msec.get("paras", [])))
        hits = [k for k in METHOD_KEYWORDS if k in blob]
        if len(msec.get("bullets", [])) < 3:
            errs.append("R10-2: 분석 방법을 불릿 3개 이상으로 구체적으로 적어야 한다 "
                        "(현재 %d개)" % len(msec.get("bullets", [])))
        if len(hits) < 2:
            errs.append("R10-2: 분석 방법에 구체적 기법이 보이지 않는다 "
                        "(데이터프레임 생성/병합/연산/집계·통계 등). 발견: %s" % (hits or "없음"))

    # R10-3: 결론을 보조하는 선행 자료 survey
    if len(spec.get("sources", [])) < 2:
        errs.append("R10-3: 분석 결론을 뒷받침할 연구결과·기사·논문을 2건 이상 인용해야 한다 "
                    "(현재 %d건)" % len(spec.get("sources", [])))

    # R11: 자기검토 4항목
    review = spec.get("review")
    if not isinstance(review, dict):
        errs.append("R11: 'review' 블록이 없다. 보고서 완료 후 4개 기준으로 자기검토해야 한다")
        return errs
    for key, question in REVIEW_CRITERIA.items():
        item = review.get(key)
        if not isinstance(item, dict):
            errs.append("R11-%s: 검토 결과 누락 - %s" % (key[1:], question))
            continue
        verdict = (item.get("verdict") or "").strip()
        note = (item.get("note") or "").strip()
        if verdict == "미해결":
            errs.append("R11-%s: '미해결' 상태로는 보고서를 낼 수 없다. 수정한 뒤 "
                        "'수정함'으로 바꿀 것 - %s" % (key[1:], question))
        elif verdict not in REVIEW_VERDICTS:
            errs.append("R11-%s: verdict 는 %s 중 하나여야 한다 (현재 %r)"
                        % (key[1:], " 또는 ".join(REVIEW_VERDICTS), verdict))
        if len(note) < 20:
            errs.append("R11-%s: 검토 근거(note)를 20자 이상 구체적으로 적어야 한다" % key[1:])
    return errs


def strip_citations(text):
    """본문에서 '[n]' 표기를 지우고 앞뒤 공백을 정리한다 (CITE_INLINE=False)."""
    out = CITE_RE.sub("", str(text))
    out = re.sub(r"[ 	]+([.,)\]])", r"\g<1>", out)   # '달했다 .' -> '달했다.'
    out = re.sub(r"[ 	]{2,}", " ", out)
    return out.strip()


def load(path):
    with open(path, encoding="utf-8") as f:
        spec = json.load(f)
    warns = validate(spec)
    for w in warns:
        print("  [경고]", w, file=sys.stderr)
    return spec


def source_label(src):
    """참고문헌 한 줄의 '제목' 부분 (링크를 걸 텍스트)."""
    label = src["title"]
    tags = []
    if src.get("vendor"):
        tags.append("벤더 자료")
    if src.get("preprint"):
        tags.append("preprint")
    if tags:
        label += " (" + ", ".join(tags) + ")"
    return label

def source_tail(src):
    return "  %s. 접근일 %s." % (src["publisher"], src["accessed"])
