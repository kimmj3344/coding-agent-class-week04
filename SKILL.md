---
name: styled-report
description: 출처를 클릭 가능한 하이퍼링크로 넣고 페이지·슬라이드 번호를 자동 삽입하는 규칙 기반 보고서를 HWPX, DOCX, PPTX로 동시에 생성한다. 조사 보고서, 분석 보고서, 발표용 요약 덱을 한글(HWPX)·Word·PowerPoint 형식으로 만들거나, 하나의 내용을 여러 형식으로 일관된 서식으로 내보내야 할 때 사용한다. "보고서 써줘", "한글 파일로", "docx로", "발표 자료", "출처 링크 달아서" 같은 요청에서 발동한다.
---

# styled-report

하나의 JSON 사양(spec)에서 **HWPX · DOCX · PPTX** 세 형식의 보고서를 생성한다.
서식·인용·번호 규칙은 `references/style-rules.md`에 고정되어 있고, 빌드와 산출물 양쪽에서 기계적으로 검증된다.

## 핵심 설계

```
examples/*.json  (내용)
       │
       ▼
scripts/common.py  ── 규칙 상수 + 사양 검증 (위반 시 빌드 실패)
       │
   ┌───┼───┐
   ▼   ▼   ▼
 docx pptx hwpx   ── 같은 규칙을 세 형식에 적용
       │
       ▼
scripts/verify_output.py  ── 생성된 파일을 열어 규칙 준수 재확인
```

내용과 서식을 분리하는 것이 요점이다. 주제가 바뀌어도 JSON만 갈아끼우면 서식은 그대로 유지된다.

## 사용 절차

### 1단계. 규칙을 먼저 읽는다

`references/style-rules.md`를 읽는다. 이 파일이 규칙의 단일 원천이다.
사용자가 규칙 변경을 요청하면 **이 문서와 `scripts/common.py` 상수를 함께** 수정한다.

### 2단계. 조사하고 사양을 작성한다

`examples/ai-coding-agents-2026.json`을 틀로 복사해 내용을 채운다. 구조는 `references/spec-schema.md` 참고.

출처는 실제로 접근한 URL만 쓴다. 다음은 빌드가 거부한다.
- 본문이 `[7]`을 인용했는데 `sources`에 id 7이 없음 (또는 그 반대)
- `sources` 항목에 `publisher`나 `accessed` 누락
- `accessed`가 `YYYY-MM-DD` 형식이 아님
- `summary`가 3줄이 아님
- 슬라이드 불릿이 6개 이상
- 이모지나 느낌표 사용

벤더 자체 조사에는 `"vendor": true`, 사전 공개본에는 `"preprint": true`를 붙인다.
참고문헌에 자동으로 표기된다.

### 3단계. 빌드한다

```bash
cd scripts
python build_all.py ../examples/my-report.json ../output/my-report
```

`build_all.py`는 세 형식을 생성한 뒤 `verify_output.py`를 자동 실행한다.
검증 실패가 있으면 종료 코드 1로 끝난다.

개별 생성:
```bash
python build_docx.py spec.json out.docx
python build_pptx.py spec.json out.pptx
python build_hwpx.py spec.json out.hwpx
python verify_output.py spec.json out.docx out.pptx out.hwpx
```

### 4단계. 결과를 확인한다

`verify_output.py`가 통과한 항목을 사용자에게 보여준다.
HWPX는 공식 XSD 스키마 검증까지 자동으로 돌아가지만, 한글(Hancom Office)이 없으면
실제 렌더링은 확인할 수 없다. 이 경우 **스키마 검증까지만 했다는 사실을 사용자에게 알린다.**
`references/hwpx-notes.md`의 한계 항목을 참고한다.

## 의존성

```bash
python -m pip install python-docx python-pptx python-hwpx lxml
```

HWPX는 `python-hwpx`를 쓴다. 한컴 검증 템플릿에서 시작하고 공식 OWPML XSD를 번들로
포함하므로 `doc.validate()`로 스키마 검증이 가능하다. 한글 설치는 필요 없다.
**직접 ZIP+XML을 조립하지 말 것** — 이유는 `references/hwpx-notes.md` 참고.

## 무엇을 하지 말아야 하는가

- **출처 없는 수치를 쓰지 않는다.** 숫자를 쓸 수 없으면 서술로 바꾼다.
- **검증을 건너뛰지 않는다.** `verify_output.py` 실패를 "사소한 서식 문제"로 넘기지 않는다.
- **색상·글꼴을 임의로 늘리지 않는다.** 팔레트 확장이 필요하면 먼저 사용자에게 묻고, `style-rules.md`와 대비 검사를 함께 갱신한다.
- **렌더링을 확인하지 않은 채 "완성했습니다"라고 말하지 않는다.** 구조 검증과 시각 확인은 다른 것이다.
- **벤더 조사를 중립적 통계처럼 인용하지 않는다.** `vendor` 플래그를 반드시 붙인다.

## 파일 구성

| 경로 | 역할 |
|---|---|
| `references/style-rules.md` | 규칙의 단일 원천 (R1~R8) |
| `references/spec-schema.md` | JSON 사양 구조 |
| `references/hwpx-notes.md` | HWPX/OWPML 구현 메모와 검증 한계 |
| `scripts/common.py` | 규칙 상수, 사양 검증, 대비 계산 |
| `scripts/build_docx.py` | Word 생성 (필드 기반 페이지 번호, 외부 하이퍼링크) |
| `scripts/build_pptx.py` | PowerPoint 생성 (slidenum 필드, 출처 주석) |
| `scripts/build_hwpx.py` | 한글 생성 (python-hwpx, 공식 XSD 검증) |
| `scripts/verify_output.py` | 산출물 열어 규칙 준수 검증 |
| `scripts/build_all.py` | 세 형식 생성 + 검증 일괄 실행 |
| `examples/` | 실제 작성 예시 |
