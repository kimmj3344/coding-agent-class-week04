---
name: styled-report
description: 출처를 클릭 가능한 하이퍼링크로 넣고 페이지·슬라이드 번호를 자동 삽입하는 규칙 기반 보고서를 HWPX, DOCX, PPTX 파일로 생성한다. **사용자가 파일 산출물을 요청했을 때만 발동한다** — "보고서 써줘", "파일로 내줘", "한글 파일로", "docx로", "발표 자료 만들어줘", "분석하고 파일로 내줘" 처럼 문서나 파일을 달라는 말이 있어야 한다. "분석해줘", "알아봐줘", "정리해줘" 처럼 파일 요청이 없으면 이 스킬을 쓰지 않고 대화로 답한 뒤 파일로 드릴지 물어본다.
---

# styled-report

## 발동 조건 (먼저 확인할 것)

**이 스킬은 사용자가 파일 산출물을 원할 때만 쓴다.**

| 사용자가 한 말 | 어떻게 할 것인가 |
|---|---|
| "분석하고 **파일로** 내줘" / "보고서 **써줘**" / "**한글 파일로**" / "**docx로**" / "**발표 자료** 만들어줘" | 이 스킬로 파일을 생성한다 |
| "**분석해줘**" / "알아봐줘" / "정리해줘" / "어떻게 생각해?" | **파일을 만들지 않는다.** 분석 결과를 대화로 답하고, 마지막에 한 줄로 묻는다: "파일(HWPX/DOCX/PPTX)로 정리해 드릴까요?" |

분석 요청만 있을 때 묻지 않고 파일을 만들어버리는 것은 과잉이다.
반대로 파일을 달라고 했는데 대화로만 답하는 것도 틀렸다. **말한 그대로 한다.**

사용자가 "파일로 줘" 라고 답하면 그때 이 스킬을 쓴다. 이미 분석을 마쳤으므로
조사를 다시 하지 않고 그 내용을 `spec` 에 옮겨 담는다.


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

### 2-1단계. 분석 요청인 경우 (중요)

"~을 분석해줘" 라는 요청이면 `spec` 에 `"kind": "analysis"` 를 넣고 아래를 반드시 채운다.
`references/style-rules.md` 의 R10·R11 이 기준이며 빌드가 자동 검사한다.

1. **분석 배경 및 목적** 장 — 왜 이 분석이 필요한지, 주어진 데이터와 어떻게 연결되는지
2. **주요 분석 방법** 장 — 실제로 수행한 처리를 불릿 3개 이상으로 이름까지 밝힌다.
   데이터프레임 생성 / 데이터프레임 병합 / 데이터프레임 연산 처리 / 컬럼 집계·통계 등.
   "데이터를 분석했다" 같은 추상적 서술은 빌드가 거부한다.
3. **선행 자료 survey** — 결론을 뒷받침하는 연구결과·관련기사·논문을 2건 이상 조사해 인용한다.

### 2-2단계. 보고서 완료 후 자기검토 (건너뛰지 말 것)

보고서를 다 쓴 뒤 **4개 기준으로 스스로 검토하고, 부적절한 부분은 고친다.**
그 결과를 `review` 블록에 기록한다.

| | 기준 |
|---|---|
| r1 | 분석 배경 및 목적이 주어진 데이터와 연관성이 있는가 |
| r2 | 문제 정의를 통해 원하는 컬럼 및 데이터 행을 분석 목적에 맞게 적절히 설정하였는가 |
| r3 | 데이터 분석의 논리성과 분석 결과에 대한 해석이 적절한가 |
| r4 | 분석 결과에 대한 근거 자료를 찾은 후, 해석이 결과를 적절하게 뒷받침하는가 |

`verdict` 는 `적절` 또는 `수정함`. **`미해결` 은 빌드를 실패시킨다** — 검토만 하고
넘어가는 것을 막는 장치다. 고칠 수 없으면 `limitations` 로 옮기고 그 사실을 밝힌다.
`note` 는 20자 이상 구체적으로 쓴다.

**검토 결과를 사용자에게 보고할 때는 4개 항목을 각각 무엇을 보고 어떻게 판단했는지
말한다.** "검토했습니다" 로 끝내지 않는다.

### 3단계. 빌드한다

```bash
cd scripts
python build_all.py ../examples/my-report.json ../output/my-report
```

`build_all.py`는 세 형식을 생성한 뒤 `verify_output.py`를 자동 실행한다.
검증 실패가 있으면 종료 코드 1로 끝난다.

**사용자가 형식을 지정했으면 그 형식만 만든다.** 요청하지 않은 파일을 만들지 말 것.

```bash
python build_all.py ../examples/my-report.json ../output/my-report --only docx
python build_all.py ../examples/my-report.json ../output/my-report --only docx,pptx
```

개별 생성:
```bash
python build_docx.py spec.json out.docx
python build_pptx.py spec.json out.pptx
python build_hwpx.py spec.json out.hwpx
python verify_output.py spec.json --docx out.docx --pptx out.pptx --hwpx out.hwpx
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
