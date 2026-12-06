# -*- coding: utf-8 -*-
"""
보고서 생성 + 산출물 검증.

사용: python build_all.py <spec.json> <출력 경로 접두사> [--only docx[,pptx,hwpx]]
예:   python build_all.py ../examples/my.json ../output/my-report
      python build_all.py ../examples/my.json ../output/my-report --only docx

--only 를 주지 않으면 세 형식을 모두 만든다.
"""
import sys, os, subprocess
import common as C
import build_docx, build_pptx, build_hwpx

BUILDERS = (("docx", build_docx), ("pptx", build_pptx), ("hwpx", build_hwpx))


def main():
    if len(sys.argv) < 3:
        print(__doc__)
        return 2
    spec_path, prefix = sys.argv[1], sys.argv[2]
    os.makedirs(os.path.dirname(os.path.abspath(prefix)) or ".", exist_ok=True)

    only = {name for name, _ in BUILDERS}
    if "--only" in sys.argv:
        i = sys.argv.index("--only")
        if i + 1 >= len(sys.argv):
            print("--only 다음에 형식을 적을 것 (docx, pptx, hwpx)")
            return 2
        only = {x.strip().lower() for x in sys.argv[i + 1].split(",") if x.strip()}
        unknown = only - {name for name, _ in BUILDERS}
        if unknown:
            print("알 수 없는 형식: %s" % ", ".join(sorted(unknown)))
            return 2

    print("[1/3] 사양 검증")
    spec = C.load(spec_path)
    print("      출처 %d건 / 본문 %d장 / 슬라이드 %d장"
          % (len(spec["sources"]), len(spec["sections"]),
             len(spec.get("deck", {}).get("slides", []))))

    print("[2/3] 생성 (%s)" % ", ".join(n for n, _ in BUILDERS if n in only))
    made = []
    for name, mod in BUILDERS:
        if name not in only:
            continue
        path = prefix + "." + name
        mod.build(spec, path)
        print("      %s %d bytes" % (name.upper(), os.path.getsize(path)))
        made.append((name, path))

    print("[3/3] 산출물 검증")
    cmd = [sys.executable,
           os.path.join(os.path.dirname(os.path.abspath(__file__)), "verify_output.py"),
           spec_path]
    for name, path in made:
        cmd += ["--" + name, path]
    if subprocess.call(cmd) != 0:
        print("\n검증 실패. 위 '실패' 항목을 고친 뒤 다시 빌드할 것.")
        return 1

    if "hwpx" in only:
        print("\n완료. HWPX 는 한글(Hancom Office)에서 실제 렌더링을 확인할 것.")
    else:
        print("\n완료.")
    return 0


if __name__ == "__main__":
    sys.exit(main())
