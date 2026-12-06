# styled-report

규칙 기반 보고서 생성 스킬. **하나의 JSON 사양에서 HWPX · DOCX · PPTX 세 형식**을 동시에 만든다.

서식·인용·번호 규칙을 문서로 고정하고, 빌드 단계와 산출물 단계 양쪽에서 기계적으로 검증한다.
Claude Code 등 코딩 에이전트에서 스킬로 바로 사용할 수 있다(`SKILL.md`).

## 왜 만들었나

보고서를 형식마다 다시 만들면 서식이 어긋나고, 출처는 맨 URL 텍스트로 남고, 페이지 번호는 빠진다.
내용(JSON)과 규칙(코드·문서)을 분리하면 주제를 바꿔도 서식 품질이 유지된다.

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

## 개인정보 주의

`examples/` 의 작성자(`홍길동`)와 학번(`20260000`)은 **자리표시자**다.
본인 정보를 채워 쓴 `spec` 과 생성된 문서는 저장소에 커밋하지 않는다.
`.gitignore` 가 `/output/` 을 제외하므로 실제 산출물은 그곳에 둔다.

## 빠른 시작

```bash
python -m pip install python-docx python-pptx python-hwpx lxml

cd scripts
python build_all.py ../examples/ai-coding-agents-2026.json ../output/report

# 한 형식만 필요하면
python build_all.py ../examples/ai-coding-agents-2026.json ../output/report --only docx
```

출력:

```
[1/3] 사양 검증
      출처 10건 / 본문 5장 / 슬라이드 6장
[2/3] 생성
      DOCX 43848 bytes
      PPTX 41870 bytes
      HWPX 13237 bytes
[3/3] 산출물 검증
결과: 통과 78 / 실패 0
```

## 규칙 요약

전문은 [`references/style-rules.md`](references/style-rules.md).

| | 규칙 |
|---|---|
| **출처** | 모든 수치에 `[n]` 인용. 참고문헌의 제목에 **클릭 가능한 하이퍼링크**. 발행처 + 접근일자 필수. 벤더 자체 조사와 preprint는 자동 표기 |
| **인용 무결성** | 본문이 인용한 id와 참고문헌 id가 **정확히 일치**해야 빌드된다. 양방향 검사 |
| **번호** | DOCX는 하단 중앙 `N / 전체`(Word 필드로 재계산), PPTX는 우하단 slidenum 필드, HWPX는 하단 중앙 autoNum. **표지는 모두 제외** |
| **구조** | 표지 → 핵심 요약(정확히 3줄) → 본문 → 시사점 → 참고문헌 → 조사의 한계 |
| **색상** | 2종 + 중성 그레이만. 전부 흰 배경 대비 4.5:1 이상 (Ink 15.1 / Primary 8.7 / Muted 7.0 / Accent 4.7) |
| **글꼴** | 맑은 고딕 / Calibri / Consolas 3종으로 제한. 양쪽 정렬 금지 |
| **표** | 머리행 Primary 배경 + 반복 머리행, 교대행 음영, 숫자 우측 정렬, 캡션은 표 위 |
| **슬라이드** | 한 장 = 메시지 하나. 제목은 완전한 주장 문장. 본문 18pt 하한. 불릿 5개 이하. 그림자·애니메이션 금지 |
| **금지** | 출처 없는 수치, 이모지, 느낌표, 무출처 권위 호소 |

## 검증 범위

`verify_output.py`는 생성된 파일을 실제로 열어 78개 항목을 확인한다.

- DOCX: 외부 하이퍼링크 관계, `PAGE`/`NUMPAGES` 필드, 윗첨자 인용, 섹션 분리, 표 머리행 음영과 `tblHeader`, 팔레트·글꼴 화이트리스트, 양쪽 정렬 미사용
- PPTX: 슬라이드 수, `slidenum` 필드(표지 제외), 18pt 하한, 하이퍼링크, 그림자 부재, 팔레트
- HWPX: **공식 OWPML XSD 스키마 검증(오류 0건)**, ZIP 첫 항목이 무압축 `mimetype`, 필수 구성 파일, 전체 XML well-formedness, 쪽번호 `PAGE`+`TOTAL_PAGE` autoNum과 위치, 표지 번호 숨김, HYPERLINK 필드 begin/end 짝과 URL 10건, 인용 윗첨자 charPr, id 참조 무결성, 표 `repeatHeader`/`header`/캡션 위치

### 확인하지 못한 것

- **표 머리행 글자색과 전체 레이아웃의 육안 확인.** 작업 환경에 한글(Hancom Office)이 없어
  스키마 검증까지만 수행했다. 셀 기본 글자색이 우선할 가능성이 남아 있다.

처음에는 HWPX 패키지를 직접 조립했는데, ZIP·XML 검사를 전부 통과했음에도
한글에서 열리지 않았다. 원인은 `hh:charPr` 자식 요소 순서가 OWPML 스키마의
`xs:sequence`를 어긴 것이었다. **ZIP 구조와 XML well-formedness 검사로는 잡히지 않는
종류의 오류다.** 그래서 지금은 한컴 검증 템플릿에서 시작하는 `python-hwpx`를 쓰고,
공식 XSD 스키마 검증을 검증기의 1순위 항목으로 돌린다.

자세한 내용은 [`references/hwpx-notes.md`](references/hwpx-notes.md).

## 예시 산출물

[`examples/ai-coding-agents-2026.json`](examples/ai-coding-agents-2026.json) —
AI 코딩 에이전트 동향 2026 보고서. 출처 10건, 본문 5장, 슬라이드 6장.
JetBrains·Stack Overflow 설문과 Veracode·Salt Security·OWASP 자료를 근거로 한다.

## 구성

| 경로 | 역할 |
|---|---|
| `SKILL.md` | 에이전트용 스킬 정의 |
| `references/style-rules.md` | 규칙의 단일 원천 (R1~R8) |
| `references/spec-schema.md` | JSON 사양 구조 |
| `references/hwpx-notes.md` | HWPX/OWPML 구현 메모와 검증 한계 |
| `scripts/common.py` | 규칙 상수, 사양 검증, 대비 계산 |
| `scripts/build_docx.py` | Word 생성 |
| `scripts/build_pptx.py` | PowerPoint 생성 |
| `scripts/build_hwpx.py` | 한글 생성 (OWPML 패키지 직접 조립) |
| `scripts/verify_output.py` | 산출물 검증 |
| `scripts/build_all.py` | 생성 + 검증 일괄 실행 (`--only` 로 형식 선택) |

## 규칙을 바꾸려면

`references/style-rules.md`와 `scripts/common.py` 상수를 **함께** 수정한다.
색상을 바꿀 경우 대비 검사가 자동으로 4.5:1 미만을 거부한다.

## 라이선스

MIT
