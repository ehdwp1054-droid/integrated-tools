# -*- coding: utf-8 -*-
r"""
apply_one_side_slab_count.py
[탭2 / 미리보기] 좌측 슬래브 없는 보의 동바리 개수 (패치 74)

대상 : integrated.py (같은 폴더)
선행 : apply_one_side_slab_status.py (패치 73)

[원인]
  탭2 [삼단면 자동계산] 은 'if not ls or not ys: continue' 로 LS = 0 인 단면을 통째로 건너뛰었다.
  [슬래브유무 좌] 를 끄면 LS = 0 이라 슬X / 슬Y / 보X / 보Y 가 하나도 안 채워져
  엑셀 삼N 시트 BE22 / BE23 / BE27 / BE28 이 비었다. [미리보기] 표도 'LS/YS 미입력' 으로 건너뜀.
  (우측을 끈 경우는 RS = 0 이어도 계산이 돌아 정상)

[바뀌는 것]
  보 단면(데크 / 계단실 제외)에서 [슬래브유무] 를 끈 쪽은 0 으로 보고 계산한다
  (실행 때 on_confirm / 탭3 상태 색과 같은 기준). 좌측 끔 + LS 0 도 개수를 쓴다.
  체크 둘 다 켜져 있으면(기본) 그대로.

안전 : 자체테스트 -> 앵커 전수 확인(각 1곳) -> 자동 백업 -> 치환 ->
       py_compile -> 실패 시 원복
사용 : python apply_one_side_slab_count.py   (또는 더블클릭)
"""
import os
import sys
import shutil
import datetime
import py_compile

TARGET = "integrated.py"
GUARD = "_sam_one and not _sam_sides[0]"
NEED = "_one_side and not _sides[0]"
ENCODINGS = ("utf-8", "cp949")

A_OLD = u"""            if not ls or not ys: continue
"""
A_NEW = u"""            # 한쪽 슬래브 없음 (패치 74): [슬래브유무] 끈 쪽은 0 (실행 / 탭3 색과 같은 기준)
            _sam_sides = slab_side_flags(i)
            try:
                _sam_one = (bool(has_v.get()) and not is_deck and not stair_v.get()
                            and not (_sam_sides[0] and _sam_sides[1]))
            except Exception:
                _sam_one = False
            if _sam_one and not _sam_sides[0]:
                ls = 0.0
            if (not ls and not (_sam_one and not _sam_sides[0])) or not ys: continue
"""
B_OLD = u"""                    rs=float(rs_v.get()); beam_w=float(bw_v.get() or "500")
"""
B_NEW = u"""                    rs=(0.0 if (_sam_one and not _sam_sides[1]) else float(rs_v.get()))
                    beam_w=float(bw_v.get() or "500")
"""
C_OLD = u"""        if ls<=0 or ys<=0:
            rows.append((u"{0}번".format(n), u"-", u"-", u"LS/YS 미입력", u"-", u"-", u"-"))
"""
C_NEW = u"""        # 한쪽 슬래브 없음 (패치 74): [슬래브유무] 끈 쪽은 0
        _pv_sides = slab_side_flags(i)
        try:
            _pv_one = (bool(has_beam) and not is_deck and not stair_v.get()
                       and not (_pv_sides[0] and _pv_sides[1]))
        except Exception:
            _pv_one = False
        if _pv_one and not _pv_sides[0]:
            ls = 0.0
        if (ls<=0 and not (_pv_one and not _pv_sides[0])) or ys<=0:
            rows.append((u"{0}번".format(n), u"-", u"-", u"LS/YS 미입력", u"-", u"-", u"-"))
"""
D_OLD = u"""                rs=float(rs_v.get() or "0"); beam_w=float(bw_v.get() or "500")
"""
D_NEW = u"""                rs=(0.0 if (_pv_one and not _pv_sides[1]) else float(rs_v.get() or "0"))
                beam_w=float(bw_v.get() or "500")
"""

PATCHES = [
    (u"A 삼단면 자동계산 LS 0", A_OLD, A_NEW),
    (u"B 삼단면 자동계산 RS", B_OLD, B_NEW),
    (u"C 미리보기 LS 0", C_OLD, C_NEW),
    (u"D 미리보기 RS", D_OLD, D_NEW),
]


class _Var(object):
    def __init__(self, v):
        self.v = v

    def get(self):
        return self.v


def _gate_a(frag, ls, has, deck, stair, sides):
    src = (u"def f(i, ls, ys, has_v, is_deck, stair_v, slab_side_flags):\n"
           u"    for _k in (0,):\n" + frag + u"            return ls\n"
           u"    return u'skip'\n")
    ns = {}
    exec(compile(src, "A", "exec"), ns)
    return ns["f"](0, ls, 4000.0, _Var(has), deck, _Var(stair), lambda i: sides)


def _gate_c(frag, ls, has, deck, stair, sides):
    src = (u"def f(i, n, ls, ys, has_beam, is_deck, stair_v, slab_side_flags, rows):\n"
           u"    for _k in (0,):\n" + frag + u"            continue\n"
           u"        return ls\n"
           u"    return u'skip'\n")
    ns = {}
    exec(compile(src, "C", "exec"), ns)
    return ns["f"](0, 1, ls, 4000.0, has, deck, _Var(stair), lambda i: sides, [])


def selftest():
    print(u"[자체테스트]")
    try:
        compile(u"def f():\n    for i in ():\n" + A_NEW, "A", "exec")
        compile(u"def f():\n    for i in ():\n        if 1:\n            try:\n" + B_NEW + u"            except: pass\n", "B", "exec")
        compile(u"def f():\n    for i in ():\n" + C_NEW + u"            continue\n", "C", "exec")
        compile(u"def f():\n    if 1:\n        if 1:\n            try:\n" + D_NEW + u"            except: pass\n", "D", "exec")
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
                for stair in (False, True):
                    fl = (True, True)
                    if _gate_a(A_OLD, ls, has, deck, stair, fl) != _gate_a(A_NEW, ls, has, deck, stair, fl):
                        same = False
                    if _gate_c(C_OLD, ls, has, deck, stair, fl) != _gate_c(C_NEW, ls, has, deck, stair, fl):
                        same = False
    print(u"   {0}  체크 둘 다 켬(기본) -> 그대로".format(u"O" if same else u"X"))
    ok = ok and same
    a1 = _gate_a(A_OLD, 0.0, True, False, False, (False, True))
    a2 = _gate_a(A_NEW, 0.0, True, False, False, (False, True))
    c1 = _gate_c(C_OLD, 0.0, True, False, False, (False, True))
    c2 = _gate_c(C_NEW, 0.0, True, False, False, (False, True))
    a3 = _gate_a(A_NEW, 0.0, True, True, False, (False, True))
    good = (a1 == u"skip" and a2 == 0.0 and c1 == u"skip" and c2 == 0.0 and a3 == u"skip")
    print(u"   {0}  좌 끔 LS 0: 삼단면 {1} -> {2}, 미리보기 {3} -> {4} (데크는 그대로 {5})".format(
        u"O" if good else u"X", a1, a2, c1, c2, a3))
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
        print(u"[중단] apply_one_side_slab_status.py (패치 73) 까지 먼저 적용하세요.")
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
    print(u"[완료] 좌측 슬래브 없는 보도 [삼단면 자동계산] / [미리보기] 에서 개수가 나옵니다.")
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
