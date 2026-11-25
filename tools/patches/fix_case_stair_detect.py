# -*- coding: utf-8 -*-
"""
fix_case_stair_detect.py
[케이스 2단계 보완] 실제 도면에서 계단실이 '보' 로 판별되던 문제 (패치 43)

대상 : integrated.py (같은 폴더)
선행 : apply_case_2_autoread.py 까지 적용본 (패치 1~42)

[증상]  계단실 단면을 단면읽기 -> '판별: 보 / 보폭 260 / 보높이 2798' 처럼 나옴
[원인]
  1) 실제 CAD 선은 수평선도 0.01mm 정도 기울어 있는 경우가 흔하다.
     기존 계단 함수는 높이차 0.001mm 미만만 수평선으로 보므로 디딤판을 하나도 못 찾고,
     평탄 판정(1mm 허용)으로 넘어가 디딤판 260 을 보폭으로 읽었다.
     (같은 이유로 계단 밑면 경사선이 '상부경사' 로 오인되기도 함)
  2) 단면 전체를 선택하면 계단참 밑면 / 아래·위층 슬래브 같은 수평선이 섞여
     계단으로는 맞게 판별해도 단수가 12단 -> 16단처럼 부풀 수 있었다.

[고치는 것]
  1) 단면읽기 자동 판별은 먼저 선을 정리한다: 기울기 1mm 이하는 수평 / 수직으로 바로잡음.
     판별과 이어서 도는 읽기 함수 모두 바로잡은 선을 쓴다.
  2) 계단은 '디딤판이 끝-끝으로 이어지며 같은 단높이로 오르는 사슬' 로 찾는다
     (3단 이상). 섞인 다른 수평선은 무시하고, A-A 읽기에는 사슬 + 단코 수직선 +
     상부 슬래브선만 넘긴다.
  3) 그 줄의 [계단실] 체크가 켜져 있는데 판별이 다르면 '계단으로 읽을까요?' 를 묻는다.

안전 : 자체테스트 -> 앵커 전수 확인(각 1곳) -> 자동 백업 -> 치환 ->
       py_compile -> 실패 시 원복
사용 : python fix_case_stair_detect.py   (또는 더블클릭)
"""
import os
import sys
import shutil
import datetime
import py_compile

TARGET = "integrated.py"
GUARD = "def find_stair_chain("
NEED = "def classify_section_lines("
ENCODINGS = ("utf-8", "cp949")

HELPERS = u'''def snap_ortho_lines(line_pairs, tol=1.0):
    """기울기가 tol(mm) 이하인 선을 정확한 수평 / 수직으로 바로잡는다 (CAD 미세 오차 정리)."""
    out = []
    for (x1, y1), (x2, y2) in (line_pairs or []):
        if abs(y2 - y1) <= tol and abs(x2 - x1) > tol:
            ym = (y1 + y2) / 2.0
            y1 = y2 = ym
        elif abs(x2 - x1) <= tol and abs(y2 - y1) > tol:
            xm = (x1 + x2) / 2.0
            x1 = x2 = xm
        out.append(((x1, y1), (x2, y2)))
    # 같은 높이(수평) / 같은 위치(수직)로 보이는 선들(tol 이내)은 한 값으로 맞춘다
    # (보에 쪼개진 슬래브 하단선 조각들이 한 줄로 합쳐지도록)
    def _cluster(vals):
        m = {}
        vs = sorted(set(vals))
        grp = []
        for v in vs:
            if grp and v - grp[0] > tol:
                c = sum(grp) / len(grp)
                for g in grp:
                    m[g] = c
                grp = []
            grp.append(v)
        if grp:
            c = sum(grp) / len(grp)
            for g in grp:
                m[g] = c
        return m
    hy = _cluster([a[1] for a, b in out if a[1] == b[1] and a[0] != b[0]])
    vx = _cluster([a[0] for a, b in out if a[0] == b[0] and a[1] != b[1]])
    res = []
    for (x1, y1), (x2, y2) in out:
        if y1 == y2 and x1 != x2:
            y1 = y2 = hy[y1]
        elif x1 == x2 and y1 != y2:
            x1 = x2 = vx[x1]
        res.append(((x1, y1), (x2, y2)))
    return res


def find_stair_chain(line_pairs, gap=5.0, tol=1.0, rmin=80.0, rmax=300.0):
    """
    디딤판(수평선)이 끝-끝(gap 이내)으로 이어지며 같은 단높이(rmin~rmax)로
    오르거나 내리는 가장 긴 사슬을 찾는다. 3단 이상이면 계단.
    반환: {"R", "T", "N", "lines"} 또는 None.
      lines = 사슬 수평선 + 이음부 수직선(단코) + 상부 슬래브선(사슬 폭의 75% 이상, 위쪽 두 줄)
    """
    hs = []
    for lp_ in line_pairs:
        (x1, y1), (x2, y2) = lp_
        if abs(y2 - y1) <= tol and abs(x2 - x1) > tol:
            hs.append((min(x1, x2), max(x1, x2), (y1 + y2) / 2.0, lp_))
    if len(hs) < 4:
        return None
    hs.sort(key=lambda h: (h[0], h[2]))

    def _nexts(cur):
        return [t for t in hs
                if abs(t[0] - cur[1]) <= gap and rmin <= abs(t[2] - cur[2]) <= rmax]

    best = []
    for s in hs:
        for t in _nexts(s):
            R = t[2] - s[2]
            chain = [s, t]
            cur = t
            while len(chain) < 500:
                c2 = [u for u in _nexts(cur) if abs((u[2] - cur[2]) - R) <= 2.0 * tol]
                if not c2:
                    break
                cur = c2[0]
                chain.append(cur)
            if len(chain) > len(best):
                best = chain
    if len(best) < 4:                                  # 단 3개 이상 (양끝 계단참 포함 4선)
        return None
    # 양끝 한 단은 단높이가 달라도 붙인다 (첫 단 / 끝 단 조정이 흔함)
    _sg = 1.0 if best[1][2] > best[0][2] else -1.0
    _e = [u for u in _nexts(best[-1]) if (u[2] - best[-1][2]) * _sg > 0 and u not in best]
    if _e:
        best.append(_e[0])
    _s = [u for u in hs if abs(u[1] - best[0][0]) <= gap and u not in best
          and rmin <= (best[0][2] - u[2]) * _sg <= rmax]
    if _s:
        best.insert(0, _s[0])
    inner = sorted(c[1] - c[0] for c in best[1:-1])
    T = inner[len(inner) // 2]
    if sum(1 for v in inner if abs(v - T) <= max(5.0, 0.05 * T)) < 2:
        return None
    _rs = sorted(abs(best[k + 1][2] - best[k][2]) for k in range(len(best) - 1))
    R = _rs[len(_rs) // 2]

    joints = set()
    for c in best:
        joints.add(round(c[0], 0)); joints.add(round(c[1], 0))
    ylo = min(c[2] for c in best) - tol
    yhi = max(c[2] for c in best) + tol
    xlo = best[0][0]; xhi = best[-1][1]
    lines = [c[3] for c in best]
    for lp_ in line_pairs:                             # 단코(이음부) 수직선
        (x1, y1), (x2, y2) = lp_
        if abs(x2 - x1) <= tol and min(abs(x1 - j) for j in joints) <= gap \\
                and min(y1, y2) >= ylo and max(y1, y2) <= yhi:
            lines.append(lp_)
    # 상부 슬래브선: 계단 위쪽 수평선 중 가장 높은 두 레벨(간격 30~600 = 슬래브 두께).
    # 계단 개구부 때문에 일부 폭만 덮는 경우가 많아, 길이는 사슬 폭의 30% 이상이면 인정하고
    # 계단 읽기에는 사슬 전폭 길이로 넘긴다 (층고 / 두께는 높이만 쓰므로 같음).
    tys = sorted(set(round((y1 + y2) / 2.0, 3) for (x1, y1), (x2, y2) in line_pairs
                     if abs(y2 - y1) <= tol and min(y1, y2) > yhi + 30.0
                     and abs(x2 - x1) >= 0.3 * (xhi - xlo)), reverse=True)
    if tys:
        lines.append(((xlo, tys[0]), (xhi, tys[0])))
        if len(tys) >= 2 and 30.0 <= tys[0] - tys[1] <= 600.0:
            lines.append(((xlo, tys[1]), (xhi, tys[1])))
    return {"R": R, "T": T, "N": len(best) - 1, "lines": lines}


'''

A_OLD = u'''def classify_section_lines(line_pairs, tol=1.0):
'''
A_NEW = HELPERS + A_OLD

B_OLD = u'''    from collections import Counter
    lp = list(line_pairs or [])
    segs = []
'''
B_NEW = u'''    lp = snap_ortho_lines(line_pairs, tol)             # CAD 미세 기울기 정리
    segs = []
'''

C_OLD = u'''    # 1) 계단: 상부 슬래브 전폭선을 뺀 수평선에서 '같은 단높이 + 같은 디딤판' 3단 이상
    rest, _stop, _sbot, _fw, _nc = split_stair_top_lines(lp)
    sp = build_stair_profile(rest)
    if sp is not None and sp["N"] >= 3:
        _hs = [b - a for a, b, _y in sp["seg"]]
        _n_t = Counter(round(v, 0) for v in _hs).most_common(1)[0][1]
        _ds = []
        for k in range(len(sp["seg"]) - 1):
            d = abs(sp["seg"][k + 1][2] - sp["seg"][k][2])
            if d > tol:
                _ds.append(round(d, 0))
        _n_r = Counter(_ds).most_common(1)[0][1] if _ds else 0
        if _n_r >= 3 and _n_t >= 3:
            _r2, _st2, _sb2, _fw2 = stair_beam_split_slab(lp)
            beam = stair_beam_find_beam(lp, _sb2) if _sb2 is not None else None
            why = u"바닥: 계단 (단높이 {0:.0f} x {1}단, 디딤판 {2:.0f})".format(
                sp["R"], sp["N"], sp["T"])
            if beam:
                return {"case": "sb", "why": why + u" / 보: 있음 (폭 {0:.0f})".format(
                    beam[1] - beam[0])}
            return {"case": "stair", "why": why + u" / 보: 없음"}
'''
C_NEW = u'''    # 1) 계단: 디딤판이 끝-끝으로 이어지며 같은 단높이로 3단 이상 오르는 '사슬'
    #    (계단참 밑면 / 아래·위층 슬래브 / 치수선 같은 다른 수평선은 무시)
    ch = find_stair_chain(lp, tol=tol)
    if ch is not None:
        _r2, _st2, _sb2, _fw2 = stair_beam_split_slab(lp)
        beam = stair_beam_find_beam(lp, _sb2) if _sb2 is not None else None
        why = u"바닥: 계단 (단높이 {0:.0f} x {1}단, 디딤판 {2:.0f})".format(
            ch["R"], ch["N"], ch["T"])
        if beam:
            return {"case": "sb", "stair_lines": ch["lines"],
                    "why": why + u" / 보: 있음 (폭 {0:.0f})".format(beam[1] - beam[0])}
        return {"case": "stair", "stair_lines": ch["lines"], "why": why + u" / 보: 없음"}
'''

D_OLD = u'''        def _make_auto_read(_i, _sec, _slope_btn, _aa_btn, _ups_btn, _sb_btn, _sync, _cv):
            def on_click():
                lp, _pts = _pick_cad_line_points()
                if lp is None:
                    return
                r = classify_section_lines(lp)
                if r.get("error"):
                    messagebox.showwarning(u"단면읽기", r["error"])
                    return
                c = r["case"]
'''
D_NEW = u'''        def _make_auto_read(_i, _sec, _slope_btn, _aa_btn, _ups_btn, _sb_btn, _sync, _cv,
                            _stv=None):
            def on_click():
                lp, _pts = _pick_cad_line_points()
                if lp is None:
                    return
                lp = snap_ortho_lines(lp)            # 미세 기울기 정리 (읽기 함수도 이 선을 씀)
                r = classify_section_lines(lp)
                _st_on = False
                try:
                    _st_on = bool(_stv.get()) if _stv is not None else False
                except Exception:
                    pass
                if _st_on and r.get("case") not in ("stair", "sb"):
                    _was = (SECTION_CASE_NAME.get(r.get("case"), u"판별 실패")
                            if not r.get("error") else u"판별 실패")
                    if messagebox.askyesno(
                            u"단면읽기",
                            u"이 단면은 [계단실] 이 체크되어 있는데 판별은 '{0}' 입니다.\\n\\n"
                            u"계단으로 읽을까요?\\n(아니오 = 판별대로)".format(_was)):
                        r = {"case": "stair",
                             "why": u"계단실 체크 우선 (판별은 {0})".format(_was)}
                if r.get("error"):
                    messagebox.showwarning(u"단면읽기", r["error"])
                    return
                c = r["case"]
'''

E_OLD = u'''                elif c == "stair":
                    steps = [(_aa_btn.invoke, lp)]
'''
E_NEW = u'''                elif c == "stair":
                    steps = [(_aa_btn.invoke, r.get("stair_lines") or lp)]
'''

F_OLD = u'''                sb_btn, _case_sync, _case_v))'''
F_NEW = u'''                sb_btn, _case_sync, _case_v, stair_v))'''

PATCHES = [
    (u"A 선 정리 + 계단 사슬 함수", A_OLD, A_NEW),
    (u"B 판별 전 선 정리", B_OLD, B_NEW),
    (u"C 계단 판별을 사슬 방식으로", C_OLD, C_NEW),
    (u"D 자동 판별: 선 정리 + 계단실 체크 우선 질문", D_OLD, D_NEW),
    (u"E 계단 읽기에 사슬 선만 넘김", E_OLD, E_NEW),
    (u"F 계단실 체크 연결", F_OLD, F_NEW),
]


def _L(*p):
    return [((p[i][0], p[i][1]), (p[i + 1][0], p[i + 1][1])) for i in range(len(p) - 1)]


def _stair(n=12, R=166.667, T=260, land1=1500, land2=1300, ts=150, full=True):
    ln = []
    ln += _L((0, 0), (land1, 0))
    if full:
        ln += _L((0, -ts), (land1, -ts))
    x = land1; y = 0.0
    for k in range(n):
        ln += _L((x, y), (x, y + R)); y += R
        w = T if k < n - 1 else land2
        ln += _L((x, y), (x + w, y)); x += w
    W = x
    if full:
        ln += _L((W - land2, y - ts), (W, y - ts))
        ln += _L((land1, -ts), (W - land2, y - ts))
        ln += _L((0, y + 2800), (W * 0.7, y + 2800)) + _L((0, y + 2650), (W * 0.7, y + 2650))
        ln += _L((-300, -1800), (W + 300, -1800))
        ln += _L((0, -1800), (0, y + 2800)) + _L((W, -1800), (W, y + 2800))
    return ln


def selftest():
    print(u"[자체테스트]")
    ok = True
    import random
    random.seed(7)
    ns = {}
    exec(HELPERS, ns)
    snap = ns["snap_ortho_lines"]; fsc = ns["find_stair_chain"]

    def jit(ln, e):
        return [((a[0], a[1] + random.uniform(-e, e)), (b[0], b[1] + random.uniform(-e, e)))
                for a, b in ln]
    for nm, ln in ((u"계단 외곽만", _stair(full=False)), (u"계단실 전체 단면", _stair())):
        for e in (0.0, 0.01, 0.3):
            ch = fsc(snap(jit(ln, e)))
            good = ch is not None and ch["N"] == 12 and abs(ch["R"] - 166.667) < 1.0 \
                and abs(ch["T"] - 260) < 1.0
            print(u"   {0}  {1}, 선 기울기 ±{2}: {3}".format(
                u"O" if good else u"X", nm, e,
                u"단높이 {0:.1f} / 디딤판 {1:.0f} / 사슬 {2}구간".format(ch["R"], ch["T"], ch["N"])
                if ch else u"못 찾음"))
            ok = ok and good
    # 평탄 단면(보)은 계단이 아니어야 함
    flat = _L((0, 0), (7000, 0)) + _L((0, 4000), (7000, 4000)) + _L((0, 3850), (3000, 3850)) \
        + _L((3500, 3850), (7000, 3850)) + _L((3000, 3850), (3000, 3200), (3500, 3200), (3500, 3850))
    g = fsc(snap(flat)) is None
    print(u"   {0}  보 단면은 계단 아님".format(u"O" if g else u"X")); ok = ok and g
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
        print(u"[중단] apply_case_2_autoread.py 까지 먼저 적용하세요.")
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
    print(u"[완료] 계단실 판별: 선 미세 기울기 정리 + 디딤판 사슬 방식 + 계단실 체크 우선 질문")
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
