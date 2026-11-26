# -*- coding: utf-8 -*-
"""
fix_stair_two_flights.py
[계단실] 왕복 계단 2개를 한 번에 선택했을 때 층고가 틀리게 나오던 것 (패치 53)

대상 : integrated.py (같은 폴더)
선행 : apply_beam_form_clip2.py (패치 52)

[문제]
  아래 계단(바닥 -> 계단참) + 위 계단(계단참 -> 위) + 상부 슬래브를 한 번에 선택하면
  find_stair_chain 이 '가장 긴 사슬 하나' 만 찾는다. 두 계단 단수가 같으면 먼저 찾은
  위 계단(+계단참) 만 남고 아래 계단은 버려져, 최저 바닥이 계단참이 된다.
  예) 슬래브 상단 -135162.4, 계단참 -139512.4, 실제 바닥 -140874.9
      층고 4350 (틀림)  ->  5712.5 (맞음)

[바뀌는 것]
  1. find_stair_flights(): 첫 사슬에서 디딤판을 빼고 (계단참 = 가장 긴 수평선은 남김)
     한 번 더 찾는다. 두 사슬이 같은 계단참을 쓰고 둘 다 3단 이상이면 '왕복 계단 2개'.
  2. 단면읽기 판별: 왕복 계단 2개면 두 사슬을 다 넘긴다 (아래 계단 = 최저 바닥이 낮은 쪽).
  3. 단면읽기: 왕복 계단 2개면 한 번 묻고 A-A / B-B 를 둘 다 읽는다.
       예 = 아래 계단 A-A, 위 계단 B-B / 아니오 = 반대 / 취소 = 읽지 않음
  4. A-A / B-B 읽기의 탭1 층고 = 슬래브 상단 - (읽은 A-A / B-B 중 최저 바닥).
     도면 계산(전역 최저 바닥 기준)과 같은 기준. B-B 는 A-A 를 읽은 뒤에만 층고를 쓴다.
  계단 하나만 선택한 경우, 계단실+보, 다른 케이스는 지금과 같다.
  도면 / MGT 계산 함수는 바뀌지 않는다 (읽어 넣는 프로파일 / 층고만 맞아진다).

안전 : 자체테스트 -> 앵커 전수 확인(각 1곳) -> 자동 백업 -> 치환 ->
       py_compile -> 실패 시 원복
사용 : python fix_stair_two_flights.py   (또는 더블클릭)
"""
import os
import sys
import shutil
import datetime
import py_compile

TARGET = "integrated.py"
GUARD = "def find_stair_flights("
NEED = "BEAM_FORM_CLIP_PL_COLOR"
ENCODINGS = ("utf-8", "cp949")

# ── A: 왕복 계단 2개 찾기 (classify_section_lines 앞) ──
A_OLD = u'''

def classify_section_lines(line_pairs, tol=1.0):
'''
A_NEW = u'''

def find_stair_flights(line_pairs, tol=1.0):
    """
    왕복 계단(아래 계단 + 계단참 + 위 계단)을 한 번에 선택했을 때 두 계단을 따로 찾는다.
    find_stair_chain 은 가장 긴 사슬 하나만 돌려주므로, 그 사슬의 디딤판을 빼고
    (계단참 = 사슬에서 가장 긴 수평선은 남긴다) 한 번 더 찾는다.
    두 사슬이 같은 계단참을 쓰고 둘 다 3단 이상이면 왕복 계단 2개.
    반환: [] / [사슬] / [아래 계단 사슬, 위 계단 사슬] (아래 = 최저 바닥이 낮은 쪽).
    """
    ch = find_stair_chain(line_pairs, tol=tol)
    if ch is None:
        return []
    # find_stair_chain 의 lines 앞쪽 N+1 개가 사슬 디딤판(수평선) 이다
    tr1 = ch["lines"][:ch["N"] + 1]
    land = max(tr1, key=lambda l: abs(l[1][0] - l[0][0]))
    drop = [l for l in tr1 if l != land]
    rest = [l for l in line_pairs if l not in drop]
    ch2 = find_stair_chain(rest, tol=tol)
    if ch2 is None or ch2["N"] < 3:
        return [ch]
    tr2 = ch2["lines"][:ch2["N"] + 1]
    if land not in tr2:
        return [ch]

    def _ymin(tr):
        return min(min(l[0][1], l[1][1]) for l in tr)
    fl = [ch, ch2]
    fl.sort(key=lambda c: _ymin(c["lines"][:c["N"] + 1]))
    return fl


def classify_section_lines(line_pairs, tol=1.0):
'''

# ── B: 판별 - 왕복 계단 2개면 두 사슬 다 넘김 ──
B_OLD = u'''        return {"case": "stair", "stair_lines": ch["lines"], "why": why + u" / 보: 없음"}
'''
B_NEW = u'''        _fl = find_stair_flights(lp, tol=tol)
        if len(_fl) == 2:
            return {"case": "stair", "stair_lines": _fl[0]["lines"],
                    "stair_lines2": _fl[1]["lines"],
                    "why": u"바닥: 왕복 계단 2개 (아래 {0}단 / 위 {1}단, 단높이 {2:.0f}, "
                           u"디딤판 {3:.0f}) / 보: 없음".format(
                               _fl[0]["N"], _fl[1]["N"], _fl[0]["R"], _fl[0]["T"])}
        return {"case": "stair", "stair_lines": ch["lines"], "why": why + u" / 보: 없음"}
'''

# ── C: 단면읽기 - 왕복 계단 2개면 A-A / B-B 둘 다 읽기 ──
C_OLD = u'''                elif c == "stair":
'''
C_NEW = u'''                elif c == "stair" and r.get("stair_lines2") and _bb_btn is not None:
                    # 왕복 계단 2개를 한 번에 선택 -> 한 번 묻고 A-A / B-B 둘 다 읽는다
                    _ans = messagebox.askyesnocancel(
                        u"계단 단면 - 왕복 계단 2개",
                        u"계단 2개 (아래 계단 / 위 계단) 를 함께 읽었습니다.\\n{0}\\n\\n"
                        u"예 = 아래 계단 A-A (앞), 위 계단 B-B (뒤)\\n"
                        u"아니오 = 위 계단 A-A (앞), 아래 계단 B-B (뒤)\\n"
                        u"취소 = 읽지 않음".format(r["why"]))
                    if _ans is None:
                        return
                    _lo = r["stair_lines"]; _hi = r["stair_lines2"]
                    if _ans:
                        steps = [(_aa_btn.invoke, _lo), (_bb_btn.invoke, _hi)]
                        r["why"] = r["why"] + u"\\n읽은 단면: 아래 계단 A-A / 위 계단 B-B"
                    else:
                        steps = [(_aa_btn.invoke, _hi), (_bb_btn.invoke, _lo)]
                        r["why"] = r["why"] + u"\\n읽은 단면: 위 계단 A-A / 아래 계단 B-B"
                elif c == "stair":
'''

# ── D: 탭1 층고 = 슬래브 상단 - 읽은 A-A / B-B 중 최저 바닥 ──
D_OLD = u'''                    _hh = prof["slab_top"] - prof["y_min"]
                    if _key == "aa" and _t1_h is not None:
'''
D_NEW = u'''                    # 층고 = 슬래브 상단 - 읽은 A-A / B-B 중 최저 바닥 (도면 계산과 같은 기준)
                    _ys = [p["y_min"] for p in (_box.get("aa"), _box.get("bb")) if p]
                    _hh = prof["slab_top"] - min(_ys + [prof["y_min"]])
                    if (_key == "aa" or _box.get("aa")) and _t1_h is not None:
'''

PATCHES = [
    (u"A 왕복 계단 찾기", A_OLD, A_NEW),
    (u"B 판별 두 사슬", B_OLD, B_NEW),
    (u"C 단면읽기 A-A/B-B 둘 다", C_OLD, C_NEW),
    (u"D 탭1 층고 기준", D_OLD, D_NEW),
]

# 사용자 선 (계단실, 끝점 34개) -> 아래 / 위 계단 2개, 층고 5712.5
_P = {1: (816090.347, -139512.397), 2: (816090.347, -135162.397),
      3: (819160.347, -140874.897), 4: (819160.347, -135162.397),
      5: (817340.347, -139749.897), 6: (817340.347, -139512.397),
      7: (817600.347, -139324.897), 8: (817600.347, -139137.397),
      9: (818900.347, -140874.897), 10: (818900.347, -140687.397),
      11: (818640.347, -140687.397), 12: (818640.347, -140499.897),
      13: (818380.347, -140499.897), 14: (818380.347, -140312.397),
      15: (818120.347, -140312.397), 16: (818120.347, -140124.897),
      17: (817860.347, -140124.897), 18: (817860.347, -139937.397),
      19: (817600.347, -139937.397), 20: (817600.347, -139749.897),
      21: (817340.347, -139324.897), 22: (817860.347, -139137.397),
      23: (817860.347, -138949.897), 24: (818120.347, -138949.897),
      25: (818120.347, -138762.397), 26: (818380.347, -138762.397),
      27: (818380.347, -138574.897), 28: (818640.347, -138574.897),
      29: (818640.347, -138387.397), 30: (818900.347, -138387.397),
      31: (818900.347, -138199.897), 32: (819160.347, -138199.897),
      33: (816090.347, -135312.397), 34: (819160.347, -135312.397)}
_E = [(1, 2), (3, 4), (2, 4), (33, 34), (1, 6), (3, 9), (9, 10), (10, 11), (11, 12),
      (12, 13), (13, 14), (14, 15), (15, 16), (16, 17), (17, 18), (18, 19), (19, 20),
      (20, 5), (5, 6), (6, 21), (21, 7), (7, 8), (8, 22), (22, 23), (23, 24), (24, 25),
      (25, 26), (26, 27), (27, 28), (28, 29), (29, 30), (30, 31), (31, 32)]


def _load_funcs():
    """integrated.py 에서 계단 사슬 함수만 꺼내 A 를 붙여 시험한다."""
    src, _enc = read_src(TARGET)
    ns = {}
    for name in ("def snap_ortho_lines(", "def find_stair_chain("):
        a = src.index(name)
        b = src.index(u"\n\n\n", a)
        exec(src[a:b], ns)
    exec(A_NEW + u"    pass\n", ns)
    return ns


def selftest():
    print(u"[자체테스트]")
    ok = True
    wrap = {
        u"A": lambda n: n + u"    pass\n",
        u"B": lambda n: u"def f(lp, tol, ch, why):\n    if 1:\n" + n,
        u"C": lambda n: u"def f():\n    if 1:\n                if 0:\n                    pass\n"
                        + n + u"                    pass\n",
        u"D": lambda n: u"def f():\n    if 1:\n                if 1:\n" + n + u"                        pass\n",
    }
    for name, _o, new in PATCHES:
        frag = wrap[name.split()[0]](new)
        try:
            compile(frag, name, "exec")
            print(u"   O  {0} 문법".format(name))
        except SyntaxError as e:
            print(u"   X  {0} 문법: {1}".format(name, e)); ok = False
    if not ok:
        print(u"\n   => 실패")
        return False
    try:
        ns = _load_funcs()
    except Exception as e:
        print(u"   X  함수 불러오기: {0}".format(e))
        print(u"\n   => 실패")
        return False
    lp = ns["snap_ortho_lines"]([(_P[a], _P[b]) for a, b in _E])
    fl = ns["find_stair_flights"](lp)
    if len(fl) != 2:
        print(u"   X  왕복 계단 {0}개 (2 이어야 함)".format(len(fl))); ok = False
    else:
        ys = []
        for c in fl:
            tr = c["lines"][:c["N"] + 1]
            ys.append(min(min(l[0][1], l[1][1]) for l in tr))
        top = max(l[0][1] for c in fl for l in c["lines"])
        h = [top - y for y in ys]
        if abs(h[0] - 5712.5) > 0.01 or abs(h[1] - 4350.0) > 0.01:
            print(u"   X  층고 {0}".format(h)); ok = False
        else:
            print(u"   O  왕복 계단 2개: 아래 {0}단 / 위 {1}단, 층고 {2:.1f} (예전 {3:.1f})".format(
                fl[0]["N"], fl[1]["N"], h[0], h[1]))
    # 계단 하나만 (위 계단 + 계단참 + 슬래브) -> 1개
    one = [(1, 2), (3, 4), (2, 4), (33, 34), (1, 6), (6, 21), (21, 7), (7, 8), (8, 22),
           (22, 23), (23, 24), (24, 25), (25, 26), (26, 27), (27, 28), (28, 29), (29, 30),
           (30, 31), (31, 32)]
    fl1 = ns["find_stair_flights"](ns["snap_ortho_lines"]([(_P[a], _P[b]) for a, b in one]))
    if len(fl1) != 1:
        print(u"   X  계단 하나 -> {0}개".format(len(fl1))); ok = False
    else:
        print(u"   O  계단 하나만 선택 -> 1개 (지금과 같음)")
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
    if not os.path.exists(TARGET):
        print(u"[중단] {0} 을 찾을 수 없습니다.".format(TARGET))
        return 1
    src, enc = read_src(TARGET)
    if GUARD in src:
        print(u"[건너뜀] 이미 적용되어 있습니다.")
        return 0
    if not selftest():
        print(u"\n[중단] 자체테스트 실패 - 파일을 건드리지 않았습니다.")
        return 1
    print("")
    print(u"[대상] {0} ({1}, {2:,} chars)".format(TARGET, enc, len(src)))
    if NEED not in src:
        print(u"[중단] apply_beam_form_clip2.py (패치 52) 까지 먼저 적용하세요.")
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
    print(u"[완료] 왕복 계단 2개 한 번에 선택 -> A-A / B-B 둘 다 읽고 층고는 최저 바닥 기준")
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
