# -*- coding: utf-8 -*-
"""
세 형식 일괄 생성 + 검증.
사용: python build_all.py <spec.json> <출력 경로 접두사>
예:   python build_all.py ../examples/my.json ../output/my-report
"""
import sys, os, subprocess
import common as C
import build_docx, build_pptx, build_hwpx
import verify_output as V


def main():
    if len(sys.argv) < 3:
        print(__doc__)
        return 2
    spec_path, prefix = sys.argv[1], sys.argv[2]
    os.makedirs(os.path.dirname(os.path.abspath(prefix)) or ".", exist_ok=True)

    print("[1/3] 사양 검증")
    spec = C.load(spec_path)
    print("      출처 %d건 / 본문 %d장 / 슬라이드 %d장"
          % (len(spec["sources"]), len(spec["sections"]),
             len(spec.get("deck", {}).get("slides", []))))

    print("[2/3] 생성")
    docx_p = prefix + ".docx"
    pptx_p = prefix + ".pptx"
    hwpx_p = prefix + ".hwpx"
    build_docx.build(spec, docx_p)
    print("      DOCX", os.path.getsize(docx_p), "bytes")
    build_pptx.build(spec, pptx_p)
    print("      PPTX", os.path.getsize(pptx_p), "bytes")
    build_hwpx.build(spec, hwpx_p)
    print("      HWPX", os.path.getsize(hwpx_p), "bytes")

    print("[3/3] 산출물 검증")
    rc = subprocess.call(
        [sys.executable, os.path.join(os.path.dirname(os.path.abspath(__file__)),
                                      "verify_output.py"),
         spec_path, docx_p, pptx_p, hwpx_p])
    if rc != 0:
        print("\n검증 실패. 위 '실패' 항목을 고친 뒤 다시 빌드할 것.")
        return 1
    print("\n완료. HWPX 는 한글(Hancom Office)에서 실제 렌더링을 확인할 것.")
    return 0


if __name__ == "__main__":
    sys.exit(main())
