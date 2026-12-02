# -*- coding: utf-8 -*-
"""
report-skill 공통 모듈.
references/style-rules.md 의 수치를 코드로 구현한다.
세 빌더(docx/pptx/hwpx)가 모두 이 모듈을 import 한다.
"""
import json, re, sys, datetime

# ---- 5. 색상 ----------------------------------------------------------
PRIMARY = "1F4E79"
ACCENT  = "C0504D"
INK     = "262626"
MUTED   = "595959"
RULE    = "D9D9D9"
SURFACE = "F2F2F2"

# ---- 4. 타이포그래피 --------------------------------------------------
FONT_KR    = "맑은 고딕"
FONT_LATIN = "Calibri"
FONT_MONO  = "Consolas"

BODY_PT   = 10.5
H1_PT     = 18
H2_PT     = 13.5
H3_PT     = 11.5
LINE_SPACING = 1.4
SPACE_AFTER_PT = 6

SLIDE_TITLE_PT = 28
SLIDE_BODY_PT  = 18      # 절대 하한 (R7)
SLIDE_NOTE_PT  = 10

ACCENT_MAX_USES = 3      # 문서당 Accent 사용 상한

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
    for key in ("title", "author", "date", "doc_id"):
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

    if errs:
        raise SpecError("규칙 위반 %d건:\n  - %s" % (len(errs), "\n  - ".join(errs)))
    return warns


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
