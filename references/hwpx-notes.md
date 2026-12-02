# HWPX(OWPML) 구현 메모와 검증 한계

DOCX·PPTX는 `python-docx`/`python-pptx`가 있지만 HWPX는 널리 쓰이는 생성 라이브러리가 없어
`scripts/build_hwpx.py`가 ZIP + XML 패키지를 직접 조립한다. 구현 중 확인한 제약을 남긴다.

## 패키지 구조

```
mimetype                    <- ZIP 첫 항목, 무압축(ZIP_STORED), "application/hwp+zip"
version.xml
settings.xml
META-INF/container.xml      <- rootfile = Contents/content.hpf
META-INF/manifest.xml
Contents/content.hpf        <- OPF 형식 매니페스트 + 메타데이터
Contents/header.xml         <- 글꼴/글자모양/문단모양/테두리채움/스타일
Contents/section0.xml       <- 본문
```

## 반드시 지켜야 하는 제약

1. **`mimetype`이 ZIP의 첫 항목이고 무압축이어야 한다.** `zipfile.ZipInfo`로 항목을 직접
   만들고 `compress_type=ZIP_STORED`를 지정한다. 순서가 어긋나면 한글이 파일을 인식하지 못한다.

2. **`section0.xml` 첫 문단의 첫 `hp:run`이 `hp:secPr`을 담아야 한다.** 머리말/꼬리말
   컨트롤도 같은 run에 들어간다. 별도 요소로 분리하면 열리지 않는다.

3. **`header.xml`의 `itemCnt`가 실제 자식 수와 정확히 일치해야 한다.**
   `fontfaces`, `borderFills`, `charProperties`, `paraProperties`, `styles` 전부.
   `verify_output.py`가 이 항목을 검사한다.

4. **`fontface`는 언어별로 7개(HANGUL, LATIN, HANJA, JAPANESE, OTHER, SYMBOL, USER)를
   모두 선언한다.** `charPr`의 `fontRef`는 언어별 속성으로 각 글꼴 id를 가리킨다.

5. **단위.** `HWPUNIT`은 1pt = 100, 1inch = 7200. A4는 59528 × 84188.

6. **`borderFill` id는 1부터 시작한다.** `charPr`/`paraPr`은 0부터다. `borderFillIDRef="1"`을
   "테두리 없음"으로 쓰는 관례를 따랐다.

## 규칙 구현 방식

| 규칙 | HWPX 구현 |
|---|---|
| R1-2 클릭 가능한 링크 | `hp:fieldBegin type="HYPERLINK"` + `hp:stringParam name="Command"` 에 `URL;1`, 이후 `hp:fieldEnd beginIDRef` 로 닫음 |
| R1-1 인용 윗첨자 | 별도 `charPr`(id 5)에 `hh:supscript` |
| R3-3 쪽번호 | 꼬리말 문단에 `hp:autoNum numType="PAGE"` + `TOTAL_PAGE` |
| R3-4 표지 번호 제외 | `hp:visibility hideFirstPageNum="1"`, `hideFirstFooter="1"` |
| R6 표 머리행 | `hp:tc header="1" borderFillIDRef="2"`(Primary 채움), `hp:tbl repeatHeader="1"` |
| R6 교대행 | 홀수/짝수 행에 borderFill 3(Surface) / 4(Rule) 교대 적용 |

## 검증 한계 (반드시 사용자에게 알릴 것)

이 저장소의 검증은 **구조 검증**이다. 다음을 확인했다.

- ZIP 항목 순서와 압축 방식
- 모든 XML의 well-formedness
- `itemCnt` 일치
- `charPrIDRef` / `paraPrIDRef` / `borderFillIDRef` 참조 무결성 (정의되지 않은 id 참조 없음)
- 하이퍼링크 필드의 begin/end 짝과 URL 포함 여부
- 꼬리말 쪽번호 컨트롤 존재

다음은 **확인하지 못했다.**

- **한글(Hancom Office)에서의 실제 렌더링.** 작업 환경에 한글이 설치되어 있지 않았다.
  파일이 열리는지, 레이아웃이 의도대로 나오는지 육안 확인이 되지 않은 상태다.
- **OWPML 스키마(KS X 6101) 대조 검증.** 공개된 XSD를 확보하지 못해 스키마 검증을 돌리지 못했다.
  구조는 커뮤니티 문서와 도구 README를 근거로 구성했다.
- **하이퍼링크 `Command` 문자열 형식.** `URL;1` 형태를 사용했으나 한글 버전에 따라
  파라미터 해석이 다를 수 있다. 링크가 동작하지 않으면 이 부분을 먼저 점검한다.
- **표 셀 단위 정렬.** 숫자 우측 정렬(R6)은 DOCX·PPTX에는 적용했으나 HWPX에서는
  셀별 `paraPr` 분기를 넣지 않고 좌측 정렬로 단순화했다. 알려진 미구현 항목이다.

## 더 견고하게 만들려면

커뮤니티 문서 다수가 **빈 HWPX 파일을 한글에서 저장해 템플릿으로 쓰고, 그 `section0.xml`의
문단만 교체하는 방식**을 권한다. 처음부터 패키지를 조립하는 지금 방식보다 호환성이 높다.
한글이 설치된 환경이 생기면 `templates/blank.hwpx`를 추가하고 `build_hwpx.py`를
템플릿 치환 방식으로 바꾸는 것을 권한다.
