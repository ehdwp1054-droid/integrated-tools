# -*- coding: utf-8 -*-
"""
fix_stair_mid_slab_autoread.py
[계단실] 단면읽기(자동 판별) 때 계단 위 중간 슬래브(계단참) 가 빠지던 것 (패치 63)

대상 : integrated.py (같은 폴더)
선행 : apply_deck_ss_and_thick_dims.py (패치 62)

[문제]
  예전 [계단 A-A] / [계단 B-B] 읽기는 고른 선을 전부 넘겨서, 계단 위에 떠 있는
  중간 슬래브(반대편 계단참) 를 '장애물' 로 인식하고 그 아래 수직재를 참 상단에 세웠다
  (stair_profile_normalize -> obst).
  단면읽기 자동 판별(case 1~3) 은 계단 사슬(디딤판 + 단코 + 상부 슬래브 2줄) 만 골라
  넘기므로 중간 슬래브 선이 버려진다 -> 참 인식 0곳, 그 X 의 수직재가 계단 바닥까지
  내려간다 (왕복 계단 2개를 한 번에 읽을 때도 같음).

[바뀌는 것]
  stair_mid_slab_lines() : 사슬 밖 수평선 중 '상단 / 하단 두 줄(간격 30~600, X 절반 이상
  겹침, 폭 300 이상)' 이면서 상부 슬래브보다 낮고 그 계단 디딤판보다 높은 것을 찾아
  계단(A-A / B-B) 마다 선에 붙여 넘긴다. 나머지 판정은 예전 읽기 그대로
  (참 인식 / 수직재가 참 위에 섬 / 층고 기준 이동).
  중간 슬래브가 없는 단면 / 계단실+보 창 / 다른 케이스는 바뀌지 않는다.

안전 : 자체테스트 -> 앵커 전수 확인(각 1곳) -> 자동 백업 -> 치환 ->
       py_compile -> 실패 시 원복
사용 : python fix_stair_mid_slab_autoread.py   (또는 더블클릭)
"""
import os
import sys
import shutil
import datetime
import py_compile

TARGET = "integrated.py"
GUARD = "def stair_mid_slab_lines("
NEED = "def draw_section_ss_blocks_deck("
ENCODINGS = ("utf-8", "cp949")

# ── A: 중간 슬래브 선 찾기 (classify_section_lines 앞) ──
A_OLD = u'''def classify_section_lines(line_pairs, tol=1.0):
'''
A_NEW = u'''def stair_mid_slab_lines(line_pairs, chains, tol=1.0, t_min=30.0, t_max=600.0,
                         w_min=300.0):
    """
    단면읽기 자동 판별(계단) 때 계단 사슬 밖에 있는 중간 슬래브(계단참) 선을 찾아
    사슬마다 붙일 선을 돌려준다. find_stair_chain 은 디딤판 / 단코 / 상부 슬래브만
    넘기므로, 따로 붙이지 않으면 계단 위의 참이 빠져 그 위 수직재가 바닥까지 내려간다.
    중간 슬래브 = 사슬 디딤판이 아닌 수평선 2개(상단 / 하단, 간격 t_min~t_max,
    X 가 절반 이상 겹침, 폭 w_min 이상) 이고, 상부 슬래브 하단보다 낮고,
    그 사슬 바닥(디딤판)보다 겹치는 X 전부에서 높은 것.
    반환: [사슬별 추가 선 목록] (chains 와 같은 순서)
    """
    tread = set()
    for c in chains:
        for l in c["lines"][:c["N"] + 1]:
            tread.add(l)
    hs = []
    for lp_ in line_pairs:
        (x1, y1), (x2, y2) = lp_
        if lp_ in tread or abs(y2 - y1) > tol or abs(x2 - x1) < w_min:
            continue
        hs.append((min(x1, x2), max(x1, x2), (y1 + y2) / 2.0, lp_))

    def _ov(a, b):
        return min(a[1], b[1]) - max(a[0], b[0])

    pairs = []
    for t in hs:
        for b in hs:
            if t is b or not (t_min <= t[2] - b[2] <= t_max):
                continue
            if _ov(t, b) >= 0.5 * min(t[1] - t[0], b[1] - b[0]):
                pairs.append((t, b))
    out = []
    for c in chains:
        tr = c["lines"][:c["N"] + 1]
        fl = [(min(a[0], b[0]), max(a[0], b[0]), (a[1] + b[1]) / 2.0) for a, b in tr]
        yhi = max(f[2] for f in fl)
        sb = [(a[1] + b[1]) / 2.0 for a, b in c["lines"][c["N"] + 1:]
              if abs(a[1] - b[1]) <= tol and min(a[1], b[1]) > yhi + tol]
        y_cap = min(sb) - tol if sb else None
        xlo = min(f[0] for f in fl); xhi = max(f[1] for f in fl)
        add = []
        for t, b in pairs:
            if y_cap is not None and t[2] >= y_cap:
                continue
            if _ov((xlo, xhi), b) <= tol:
                continue
            under = [f for f in fl if _ov(f, b) > tol]
            if not under or any(b[2] <= f[2] + tol for f in under):
                continue
            for s in (t, b):
                if s[3] not in add:
                    add.append(s[3])
        out.append(add)
    return out

def classify_section_lines(line_pairs, tol=1.0):
'''

# ── B: 계단 판별 결과에 중간 슬래브 선을 붙인다 ──
B_OLD = u'''        _fl = find_stair_flights(lp, tol=tol)
        if len(_fl) == 2:
            return {"case": "stair", "stair_lines": _fl[0]["lines"],
                    "stair_lines2": _fl[1]["lines"],
                    "why": u"바닥: 왕복 계단 2개 (아래 {0}단 / 위 {1}단, 단높이 {2:.0f}, "
                           u"디딤판 {3:.0f}) / 보: 없음".format(
                               _fl[0]["N"], _fl[1]["N"], _fl[0]["R"], _fl[0]["T"])}
        return {"case": "stair", "stair_lines": ch["lines"], "why": why + u" / 보: 없음"}
'''
B_NEW = u'''        _fl = find_stair_flights(lp, tol=tol)
        # 계단 위 중간 슬래브(계단참) 선도 같이 넘긴다 (예전 계단 읽기와 같게)
        _mid = stair_mid_slab_lines(lp, _fl if len(_fl) == 2 else [ch], tol=tol)
        _mw = u""
        if any(_mid):
            _mw = u" / 중간 슬래브 선 {0}".format(u" / ".join(
                u"{0}줄".format(len(_m)) for _m in _mid))
        if len(_fl) == 2:
            return {"case": "stair", "stair_lines": _fl[0]["lines"] + _mid[0],
                    "stair_lines2": _fl[1]["lines"] + _mid[1],
                    "why": u"바닥: 왕복 계단 2개 (아래 {0}단 / 위 {1}단, 단높이 {2:.0f}, "
                           u"디딤판 {3:.0f}) / 보: 없음".format(
                               _fl[0]["N"], _fl[1]["N"], _fl[0]["R"], _fl[0]["T"]) + _mw}
        return {"case": "stair", "stair_lines": ch["lines"] + _mid[0],
                "why": why + u" / 보: 없음" + _mw}
'''

PATCHES = [
    (u"A 중간 슬래브 찾기", A_OLD, A_NEW),
    (u"B 계단 판별에 붙이기", B_OLD, B_NEW),
]


def selftest():
    print(u"[자체테스트]")
    ok = True
    wrap = {
        u"A": lambda n: n + u"    pass\n",
        u"B": lambda n: u"def f(lp, ch, why, tol):\n    if 1:\n" + n,
    }
    for name, _o, new in PATCHES:
        try:
            compile(wrap[name.split()[0]](new), name, "exec")
            print(u"   O  {0} 문법".format(name))
        except SyntaxError as e:
            print(u"   X  {0} 문법: {1}".format(name, e)); ok = False
    if not ok:
        print(u"\n   => 실패")
        return False
    ns = {}
    exec(A_NEW + u"    pass\n", ns)
    fn = ns["stair_mid_slab_lines"]
    # 아래 계단 (오른쪽 -> 왼쪽으로 오름) + 참 + 상부 슬래브
    tr = [((0.0, 1500.0), (1250.0, 1500.0))]
    for k in range(7):
        x = 1250.0 + 260.0 * k; y = 1312.5 - 187.5 * k
        tr.append(((x, y), (x + 260.0, y)))
    slab = [((0.0, 5712.5), (3070.0, 5712.5)), ((0.0, 5562.5), (3070.0, 5562.5))]
    ch = {"N": 7, "lines": tr + slab}
    mid = [((1820.0, 3500.0), (3070.0, 3500.0)), ((1820.0, 3300.0), (3070.0, 3300.0))]
    soffit = [((0.0, 1300.0), (1250.0, 1300.0))]          # 참 밑면 (바닥보다 낮음)
    lone = [((100.0, 4000.0), (900.0, 4000.0))]           # 짝 없는 선 (치수 보조선 등)
    got = fn(tr + slab + mid + soffit + lone, [ch])
    if got != [mid]:
        print(u"   X  중간 슬래브 {0}".format(got)); ok = False
    if fn(tr + slab + soffit + lone, [ch]) != [[]]:
        print(u"   X  중간 슬래브 없는데 찾음"); ok = False
    under = [((1820.0, 200.0), (3070.0, 200.0)), ((1820.0, 0.0), (3070.0, 0.0))]
    if fn(tr + slab + under, [ch]) != [[]]:
        print(u"   X  계단보다 낮은 슬래브를 붙임"); ok = False
    if ok:
        print(u"   O  참 2줄 붙임 / 짝 없는 선 / 밑면 / 계단보다 낮은 슬래브 무시")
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
        print(u"[중단] apply_deck_ss_and_thick_dims.py (패치 62) 까지 먼저 적용하세요.")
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
    print(u"[완료] 단면읽기(계단) 가 계단 위 중간 슬래브(계단참)도 함께 읽습니다.")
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
