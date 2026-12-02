# -*- coding: utf-8 -*-
"""
apply_stair_cc_default_high.py
[계단실] 탭3 [C-C위치] 기본값을 H (동바리 최고 지점) 로 (패치 65, 사용자 지정)

대상 : integrated.py (같은 폴더)
선행 : fix_stair_two_landings.py (패치 64)

[바뀌는 것]
  탭3 [C-C위치] 칸이 처음부터 "H" 로 채워진다 -> C-C 단면을 동바리가 가장 높은 곳
  (수직재가 서는 바닥이 가장 낮은 열) 에서 자른다. 평면 C-C 절단선도 같은 X.
  칸 뜻은 그대로: H = 동바리 최고 지점 / 숫자 = 그 X(mm) / 빈칸 = 계단참 중앙.
  예전처럼 계단참 중앙에서 자르려면 칸을 비우면 된다.
  계단실+보 (STAIR_BEAM_CC_MODE) / 다른 케이스는 바뀌지 않는다. MGT / 엑셀 은 C-C 위치를 쓰지 않는다.

안전 : 자체테스트 -> 앵커 전수 확인(각 1곳) -> 자동 백업 -> 치환 ->
       py_compile -> 실패 시 원복
사용 : python apply_stair_cc_default_high.py   (또는 더블클릭)
"""
import os
import sys
import shutil
import datetime
import py_compile

TARGET = "integrated.py"
GUARD = "# C-C 절단 위치: 기본 H (패치 65)"
NEED = "# 계단참을 두 줄(한 단 차이)로 그린 도면"
ENCODINGS = ("utf-8", "cp949")

A_OLD = u'''    # C-C 절단 위치: 빈칸=계단참 중앙(자동), 숫자=그 X(mm), H=동바리 최고 지점
    cc_x_vars = [tk.StringVar(value="") for _ in range(total_qty)]
'''
A_NEW = u'''    # C-C 절단 위치: 기본 H (패치 65) = 동바리 최고 지점, 숫자=그 X(mm), 빈칸=계단참 중앙
    cc_x_vars = [tk.StringVar(value="H") for _ in range(total_qty)]
'''

B_OLD = u'''        # C-C 절단 위치: 빈칸이면 계단참 중앙, 숫자면 그 X(mm), H 면 동바리 최고
'''
B_NEW = u'''        # C-C 절단 위치: H(기본) 면 동바리 최고, 숫자면 그 X(mm), 빈칸이면 계단참 중앙
'''

PATCHES = [
    (u"A 기본값 H", A_OLD, A_NEW),
    (u"B 설명", B_OLD, B_NEW),
]


def selftest():
    print(u"[자체테스트]")
    ok = True
    try:
        compile(u"def f(tk, total_qty):\n" + A_NEW + u"    if 1:\n" + B_NEW + u"        pass\n",
                "AB", "exec")
        print(u"   O  A / B 문법")
    except SyntaxError as e:
        print(u"   X  문법: {0}".format(e))
        print(u"\n   => 실패")
        return False

    class _SV(object):
        def __init__(s, value=""): s.v = value
        def get(s): return s.v

    class _TK(object):
        StringVar = _SV
    ns = {}
    exec(u"def f(tk, total_qty):\n" + A_NEW + u"    return cc_x_vars\n", ns)
    vs = ns["f"](_TK(), 3)
    if [v.get() for v in vs] != ["H", "H", "H"]:
        print(u"   X  기본값 {0}".format([v.get() for v in vs])); ok = False
    else:
        print(u"   O  단면 3개 모두 기본값 H")
    print(u"\n   => {0}".format(u"통과" if ok else u"실패"))
    return ok


def read_src(path):
    for enc in ENCODINGS:
        try:
            with open(path, "r", encoding=enc) as f:
                return f.read(), enc
        except UnicodeDecodeError:
            continue
    raise IOError(u"인코딩을 판별하지 못했습니다: {0}".format(path))


def main():
    if not selftest():
        print(u"\n[중단] 자체테스트 실패 - 파일을 건드리지 않았습니다.")
        return 1
    print("")
    if not os.path.exists(TARGET):
        print(u"[중단] {0} 을 찾을 수 없습니다.".format(TARGET))
        return 1
    src, enc = read_src(TARGET)
    print(u"[대상] {0} ({1}, {2:,} chars)".format(TARGET, enc, len(src)))
    if GUARD in src:
        print(u"[건너뜀] 이미 적용되어 있습니다.")
        return 0
    if NEED not in src:
        print(u"[중단] fix_stair_two_landings.py (패치 64) 까지 먼저 적용하세요.")
        return 1
    for name, old, _new in PATCHES:
        c = src.count(old)
        if c != 1:
            print(u"[중단] '{0}' 앵커가 {1}번 발견됨 (1이어야 함).".format(name, c))
            return 1
    print(u"[확인] 앵커 {0}곳 모두 1회 발견".format(len(PATCHES)))
    ts = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
    bak = "{0}.bak_{1}".format(TARGET, ts)
    shutil.copy2(TARGET, bak)
    print(u"[백업] {0}".format(bak))
    out = src
    for name, old, new in PATCHES:
        out = out.replace(old, new, 1)
        print(u"  [치환] {0}".format(name))
    try:
        with open(TARGET, "w", encoding=enc) as f:
            f.write(out)
    except UnicodeEncodeError as e:
        shutil.copy2(bak, TARGET)
        print(u"[실패] {0} 로 저장 불가 - 원복했습니다. {1}".format(enc, e))
        return 1
    print(u"[반영] {0:,} -> {1:,} chars".format(len(src), len(out)))
    try:
        py_compile.compile(TARGET, doraise=True)
        print(u"[검증] py_compile 통과")
    except Exception as e:
        shutil.copy2(bak, TARGET)
        print(u"[실패] 문법 오류 - 원복했습니다. {0}".format(e))
        return 1
    print(u"")
    print(u"[완료] 탭3 [C-C위치] 기본값 = H (동바리 최고 지점).")
    return 0


if __name__ == "__main__":
    _rc = 1
    try:
        _rc = main()
    except Exception:
        import traceback
        traceback.print_exc()
    try:
        input(u"\n계속하려면 Enter 를 누르세요...")
    except Exception:
        pass
    sys.exit(_rc)
