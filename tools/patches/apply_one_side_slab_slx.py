# -*- coding: utf-8 -*-
r"""
apply_one_side_slab_slx.py
[엑셀] 한쪽만 슬래브 있는 보의 슬X 개수 (패치 72)

대상 : integrated.py (같은 폴더)
선행 : apply_one_side_slab_beam.py (패치 71)

[바뀌는 것]
  탭2 [삼단면 자동계산] 의 슬X (-> 삼N 시트 BE22) 는 좌 / 우 슬래브 수직재 개수 중 작은 쪽이다.
  패치 71 로 한쪽 슬래브가 없으면(LS 또는 RS = 0) 그쪽 개수가 0 이라 슬X = 0 이 들어갔다.
  -> 수직재가 있는 쪽 개수 중 작은 쪽 (한쪽만 있으면 그쪽 개수).
  양쪽 다 있는 보는 그대로 (min 그대로).

안전 : 자체테스트 -> 앵커 전수 확인(각 1곳) -> 자동 백업 -> 치환 ->
       py_compile -> 실패 시 원복
사용 : python apply_one_side_slab_slx.py   (또는 더블클릭)
"""
import os
import sys
import shutil
import datetime
import py_compile

TARGET = "integrated.py"
GUARD = "_nsx = [len(c) for c in (left_coords, right_coords) if c]"
NEED = "def slab_side_flags("
ENCODINGS = ("utf-8", "cp949")

A_OLD = u"""                    # 슬X = min(len(left_coords), len(right_coords))
                    slx_v.set(str(min(len(left_coords), len(right_coords))))
"""
A_NEW = u"""                    # 슬X = min(len(left_coords), len(right_coords))
                    # 한쪽 슬래브 없음(LS / RS = 0)이면 수직재가 있는 쪽 개수 (패치 72)
                    _nsx = [len(c) for c in (left_coords, right_coords) if c]
                    slx_v.set(str(min(_nsx) if _nsx else 0))
"""

PATCHES = [
    (u"A 슬X 개수 (한쪽 슬래브 없음)", A_OLD, A_NEW),
]


class _Var(object):
    def __init__(self):
        self.v = None

    def set(self, v):
        self.v = v


def _run(frag, left, right):
    src = u"def f(left_coords, right_coords, slx_v):\n" + frag
    ns = {}
    exec(compile(src, "A", "exec"), ns)
    v = _Var()
    ns["f"](left, right, v)
    return v.v


def selftest():
    print(u"[자체테스트]")
    try:
        compile(u"def f(left_coords, right_coords, slx_v):\n" + A_NEW, "A", "exec")
        print(u"   O  A 문법")
    except SyntaxError as e:
        print(u"   X  문법: {0}".format(e))
        print(u"\n   => 실패")
        return False
    ok = True
    for left, right in (([-3000, -2000], [1500, 2700, 3900]), ([-1500], [1500]),
                        ([], [])):
        a = _run(A_OLD, left, right); b = _run(A_NEW, left, right)
        if a != b:
            print(u"   X  양쪽 있음 / 둘 다 없음 결과 다름 {0} -> {1}".format(a, b)); ok = False
    if ok:
        print(u"   O  양쪽 슬래브 있는 보 슬X 불변")
    r1 = _run(A_NEW, [], [1523, 2742, 3961, 4875])
    r2 = _run(A_NEW, [-3047, -2133, -914], [])
    good = (r1 == "4" and r2 == "3")
    print(u"   {0}  예시 1 (좌 없음) 슬X {1}, 예시 2 (우 없음) 슬X {2}  (전: 0, 0)".format(
        u"O" if good else u"X", r1, r2))
    ok = ok and good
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
        print(u"[중단] apply_one_side_slab_beam.py (패치 71) 까지 먼저 적용하세요.")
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
    print(u"[완료] 한쪽만 슬래브 있는 보: 탭2 [삼단면 자동계산] 을 다시 누르면 슬X 가 채워집니다.")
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
