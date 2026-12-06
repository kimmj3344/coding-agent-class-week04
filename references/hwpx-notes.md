# HWPX(OWPML) 구현 메모

## 결론부터

**HWPX 패키지를 직접 조립하지 말고 [`python-hwpx`](https://pypi.org/project/python-hwpx/)를 쓴다.**
이 라이브러리는 한컴이 만든 검증된 빈 문서(`hwpx/data/Skeleton.hwpx`)에서 시작하고,
공식 OWPML XSD(`hwpx/tools/_schemas/`)를 번들로 포함해 `doc.validate()`로 스키마 검증을 돌릴 수 있다.
순수 파이썬이라 한글(Hancom Office) 설치가 필요 없다.

```bash
python -m pip install python-hwpx
```

## 실패한 1차 시도에서 배운 것

처음에는 ZIP + XML을 손으로 조립했다. 자체 검증은 전부 통과했다.

- `mimetype`이 ZIP 첫 항목이고 무압축(`ZIP_STORED`)
- 모든 XML이 well-formed
- `header.xml`의 `itemCnt`가 실제 자식 수와 일치
- `charPrIDRef` / `paraPrIDRef` / `borderFillIDRef` 참조 무결성
- 하이퍼링크 `fieldBegin`/`fieldEnd` 짝

**그런데 한글에서 열리지 않았다.**

원인은 `hh:charPr` 등의 **자식 요소 순서**가 OWPML 스키마의 `xs:sequence`를 어긴 것이었다.
스키마는 순서를 강제하는데(`bold` → `italic` → `underline` → `strikeout` → `outline` →
`shadow` → `emboss` → `engrave` → `supscript` → `subscript`), 조립 코드는 이 순서를 지키지 않았다.

### 교훈

**ZIP 구조 검사와 XML well-formedness 검사로는 이 종류의 오류가 잡히지 않는다.**
둘 다 통과해도 스키마 위반이면 한글은 "손상되었습니다"로 거부한다.
`verify_output.py`가 77개 항목을 통과시켰는데도 파일이 열리지 않았던 이유다.

그래서 현재 검증기는 **공식 XSD 스키마 검증을 1순위 항목으로 돌린다.**
자체 규칙 검사는 그 다음이다.

## 현재 구현 (`scripts/build_hwpx.py`)

| 규칙 | 구현 |
|---|---|
| R1-2 클릭 가능한 링크 | `doc.add_hyperlink(url, 제목, paragraph=p, char_pr_id_ref=링크스타일)` |
| R1-1 인용 윗첨자 | `doc.styles.ensure_run(script="sup", size=..., color=...)` 로 별도 charPr 생성 후 `p.add_run()` 으로 혼합 |
| R3-3 쪽번호 `N / 전체` | `doc.page.set_page_number(format="page/total", position="BOTTOM_CENTER")` |
| R3-4 표지 번호 제외 | `doc.page.set_visibility(hide_first_page_num=True, hide_first_footer=True)` |
| R4 용지·여백 | `doc.page.setup(paper_size="A4", margin_*_mm=...)` |
| R4 정렬·줄간격·들여쓰기 | `doc.styles.apply_paragraph_format(paragraphs=[p], alignment="LEFT", ...)` |
| R5 색상 | `ensure_run(color="#1F4E79")` — `#RRGGBB` 형식 |
| R6 표 | `doc.add_table()` + `set_cell_shading()` + `set_caption(side="TOP")` + `set_column_widths()` |
| R6 반복 머리행 | 전용 API가 없어 `tbl.element.set("repeatHeader", "1")` 와 머리행 셀 `header="1"` 를 직접 설정 |

### 직접 손대야 했던 두 곳

1. **`repeatHeader`** — 라이브러리 기본값이 `"0"`이고 설정 API가 없다. `tbl.element`에 직접 쓴다.
2. **`hp:visibility` 불리언 표기** — 라이브러리가 `hideFirstPageNum="true"`로 쓰는데
   같은 요소의 다른 속성은 `"0"`이다. 스키마상 둘 다 유효하지만(`xs:boolean`)
   한컴 산출물은 `1`/`0`을 쓰므로 `_normalize_booleans()`로 통일한다.

## API 버전 주의

`python-hwpx` 6.0에서 다수 메서드가 이동했다. 6.x에서는 아래를 쓴다.

| 6.0 이전 (deprecated, 7.0에서 제거) | 6.x |
|---|---|
| `doc.set_page_setup()` | `doc.page.setup()` |
| `doc.set_page_number()` | `doc.page.set_page_number()` |
| `doc.ensure_run_style()` | `doc.styles.ensure_run()` |
| `doc.set_paragraph_format()` | `doc.styles.apply_paragraph_format()` |
| `doc.paragraph_properties` | `doc.styles.paragraph_properties` |

## 현재 검증 상태

`verify_output.py`가 확인하는 HWPX 항목:

- **공식 OWPML XSD 스키마 검증** — `Contents/header.xml`, `Contents/section0.xml`, 오류 0건
- `mimetype`이 ZIP 첫 항목 + 무압축 + 값 정확
- 필수 구성 파일 존재, 전체 XML well-formedness
- 쪽번호 `PAGE` + `TOTAL_PAGE` autoNum, 위치 `BOTTOM_CENTER`, 꼬리말 존재
- 표지 쪽번호 숨김, 불리언 표기 통일
- 출처 10건 URL 전부 HYPERLINK 필드에 포함, `fieldBegin`/`fieldEnd` 짝
- 인용 윗첨자 charPr 정의
- `charPrIDRef` / `paraPrIDRef` 참조 무결성
- 표 3개의 `repeatHeader="1"`, 머리행 `header="1"`, 캡션 `side="TOP"`
- 본문 텍스트에 제목·참고문헌·한계 절 포함, 이모지·느낌표 없음, 접근일자 10건

### 남은 미구현

- **표 셀 글자색.** 머리행 배경은 Primary로 칠하지만 글자를 흰색으로 바꾸는 것은
  셀 문단의 run을 재조립해 적용한다. 일부 한글 버전에서 셀 기본 글자색이
  우선할 가능성이 있어 육안 확인이 필요하다.
- **본문 강조선.** H1 하단 Primary 선은 `apply_paragraph_format(bottom_border=True)`로 넣었다.
