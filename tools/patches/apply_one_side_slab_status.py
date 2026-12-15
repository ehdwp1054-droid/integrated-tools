# -*- coding: utf-8 -*-
r"""
apply_one_side_slab_status.py
[탭3] 한쪽만 슬래브 있는 보의 상태 색 (패치 73)

대상 : integrated.py (같은 폴더)
선행 : apply_one_side_slab_slx.py (패치 72)

[원인]
  탭3 단면 칸 배경색(초록 정상 / 노랑 주의 / 빨강 불가)은 LS <= 0 이면 'LS/YS 미입력' 으로 보고
  색을 칠하지 않았다. [슬래브유무 좌] 를 끄면 LS = 0 이라 그 단면만 색이 빠졌다.
  (우측을 끈 경우는 RS = 0 이어도 판정이 돌아 정상 표시)

[바뀌는 것]
  1. 보 단면(데크 / 계단실 제외)에서 [슬래브유무] 를 끈 쪽은 0 으로 보고 판정한다
     (실행 때 on_confirm 이 LS / RS 를 0 으로 넣는 것과 같은 기준). 좌측 끔 + LS 0 도 판정한다.
  2. [슬래브유무] 체크를 켜고 끌 때도 색을 다시 칠한다.
  체크 둘 다 켜져 있으면(기본) 판정 그대로.

안전 : 자체테스트 -> 앵커 전수 확인(각 1곳) -> 자동 백업 -> 치환 ->
       py_compile -> 실패 시 원복
사용 : python apply_one_side_slab_status.py   (또는 더블클릭)
"""
import os
import sys
import shutil
import datetime
import py_compile

TARGET = "integrated.py"
GUARD = "_one_side and not _sides[0]"
NEED = "_nsx = [len(c) for c in (left_coords, right_coords) if c]"
ENCODINGS = ("utf-8", "cp949")

A_OLD = u"""        if ls <= 0 or ys <= 0:
            return "none", u"LS/YS 미입력"
"""
A_NEW = u"""        # 한쪽 슬래브 없음 (패치 73): [슬래브유무] 끈 쪽은 0 (실행 때 on_confirm 과 같은 기준)
        _sides = slab_side_flags(i)
        try:
            _one_side = (bool(has_v.get()) and not deck_v.get() and not stair_v.get()
                         and not (_sides[0] and _sides[1]))
        except Exception:
            _one_side = False
        _rs_off = _one_side and not _sides[1]
        if _one_side and not _sides[0]:
            ls = 0.0
        if (ls <= 0 and not (_one_side and not _sides[0])) or ys <= 0:
            return "none", u"LS/YS 미입력"
"""
B_OLD = u"""                    _rs3 = float(rs_v.get() or 0)
"""
B_NEW = u"""                    _rs3 = 0.0 if _rs_off else float(rs_v.get() or 0)
"""
C_OLD = u"""                _rs4 = float(rs_v.get() or 0)
"""
C_NEW = u"""                _rs4 = 0.0 if _rs_off else float(rs_v.get() or 0)
"""
D_OLD = u"""                BEAM_SP_VARS[_i].trace_add("write", _schedule_status)
            except Exception:
                pass
"""
D_NEW = u"""                BEAM_SP_VARS[_i].trace_add("write", _schedule_status)
            except Exception:
                pass
        for _v in (SLAB_SIDE_VARS.get(_i) or ()):    # [슬래브유무 좌/우] (패치 73)
            try:
                _v.trace_add("write", _schedule_status)
            except Exception:
                pass
"""

PATCHES = [
    (u"A LS 0 판정 (좌 슬래브 끔)", A_OLD, A_NEW),
    (u"B 하부경사+보 RS", B_OLD, B_NEW),
    (u"C 보 배치 RS", C_OLD, C_NEW),
    (u"D 체크 바뀌면 다시 칠함", D_OLD, D_NEW),
]


class _Var(object):
    def __init__(self, v):
        self.v = v

    def get(self):
        return self.v


def _gate(frag, ls, has, deck, stair, sides):
    src = (u"def f(i, ls, ys, has_v, deck_v, stair_v, slab_side_flags):\n" + frag
           + u"        return ls, _rs_off\n" if u"_sides" in frag else
           u"def f(i, ls, ys, has_v, deck_v, stair_v, slab_side_flags):\n" + frag
           + u"        return ls, False\n")
    ns = {}
    exec(compile(src, "A", "exec"), ns)
    return ns["f"](0, ls, 4000.0, _Var(has), _Var(deck), _Var(stair), lambda i: sides)


def selftest():
    print(u"[자체테스트]")
    try:
        compile(u"def f(i):\n" + A_NEW + u"        return 0\n", "A", "exec")
        compile(u"def f():\n    if 1:\n" + B_NEW.replace(u"                    ", u"        ", 1), "B", "exec")
        compile(u"def f():\n    if 1:\n" + C_NEW.replace(u"                ", u"        ", 1), "C", "exec")
        compile(u"def f():\n    for _i in ():\n        if 1:\n            try:\n" + D_NEW, "D", "exec")
        print(u"   O  A / B / C / D 문법")
    except SyntaxError as e:
        print(u"   X  문법: {0}".format(e))
        print(u"\n   => 실패")
        return False
    ok = True
    same = True
    for ls in (0.0, 3000.0):
        for has in (True, False):
            for deck in (False, True):
                a = _gate(A_OLD, ls, has, deck, False, (True, True))
                b = _gate(A_NEW, ls, has, deck, False, (True, True))
                if a != b:
                    same = False
    print(u"   {0}  체크 둘 다 켬(기본) -> 판정 그대로".format(u"O" if same else u"X"))
    ok = ok and same
    r1 = _gate(A_NEW, 0.0, True, False, False, (False, True))
    r2 = _gate(A_NEW, 2720.0, True, False, False, (True, False))
    r3 = _gate(A_NEW, 0.0, True, True, False, (False, True))
    good = (r1 == (0.0, False) and r2 == (2720.0, True) and r3 == (u"none", u"LS/YS 미입력"))
    print(u"   {0}  좌 끔 LS 0 -> 판정 진행 {1} / 우 끔 -> RS 0 {2} / 데크는 그대로 {3}".format(
        u"O" if good else u"X", r1, r2, r3[0]))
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
        print(u"[중단] apply_one_side_slab_slx.py (패치 72) 까지 먼저 적용하세요.")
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
    print(u"[완료] 한쪽만 슬래브 있는 보도 탭3 상태 색이 칠해집니다.")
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
