# -*- coding: utf-8 -*-
r"""
apply_stair_return_pair.py
[계단실] 왕복 계단 인식 + A-A / B-B 같은 X 구간 + 중간 슬래브 4.2m 기준 (패치 77)

대상 : integrated.py (같은 폴더)
선행 : apply_preview_upslope_beam.py (패치 76)

[바뀌는 것]
  1) 단면읽기 자동 판별: 위층 / 아래층 바닥이 계단참보다 길어도 왕복 계단 2개를 찾는다.
     (예전: 가장 긴 수평선 = 계단참으로 보아 두 번째 계단을 놓침)
  2) 왕복 계단 A-A / B-B 를 벽~벽 같은 X 구간으로 맞춘다 (stair_pair_prepare).
     자기 선이 없는 X 는 다른 단면의 선(계단참 / 바닥)을 쓴다 (예전: A-A 폭 기준 -> B-B 수직재 어긋남).
  3) 위 계단 맨 위 바닥(중간 슬래브) 구간은 두 단면 모두 그 슬래브 위에 선다 (사용자 확정).
     중간 슬래브 상단 ~ 상부 슬래브 하단 > 4200 (STAIR_MID_SLAB_SYS_H) : 중간 슬래브 위도 시스템 동바리
                                         <= 4200 : 계단실(계단 + 계단참)만
  4) 배치는 계단 시작(중간 슬래브 끝) + T/2 부터 계단참 쪽으로 기존 계단 규칙,
     중간 슬래브 쪽은 같은 수평재 규칙으로 바깥으로 연장 (stair_coords).
     도면 / MGT / 엑셀 / 미리보기 / 탭3 색 / 삼단면 자동계산 모두 같은 함수. 읽기 때 LS = 맞춘 폭.
  계단 1개, 두 단면 X 구간이 같고 중간 슬래브 구간이 없는 왕복 계단은 결과 그대로.

안전 : 자체테스트 -> 앵커 전수 확인(각 1곳) -> 자동 백업 -> 치환 ->
       py_compile -> 실패 시 원복
사용 : python apply_stair_return_pair.py   (또는 더블클릭)
"""
import os
import sys
import shutil
import datetime
import py_compile

TARGET = "integrated.py"
GUARD = "def stair_pair_prepare("
NEED = "# 상부경사+보: 도면 / 탭3 상태 색과 같은 upslope_beam_layout (패치 76)"
ENCODINGS = ("utf-8", "cp949")

PATCHES = []


def P(name, a, b):
    PATCHES.append((name, a, b))


P(u"A 계단참 = 공유하는 사슬 끝 선", u"""    tr1 = ch["lines"][:ch["N"] + 1]
    land = max(tr1, key=lambda l: abs(l[1][0] - l[0][0]))
    drop = [l for l in tr1 if l != land]
    rest = [l for l in line_pairs if l not in drop]
    ch2 = find_stair_chain(rest, tol=tol)
    if ch2 is None or ch2["N"] < 3:
        return [ch]
    tr2 = ch2["lines"][:ch2["N"] + 1]
    if land not in tr2:
""", u"""    tr1 = ch["lines"][:ch["N"] + 1]
    land = max(tr1, key=lambda l: abs(l[1][0] - l[0][0]))
    drop = [l for l in tr1 if l != land]
    rest = [l for l in line_pairs if l not in drop]
    ch2 = find_stair_chain(rest, tol=tol)
    if ch2 is None or ch2["N"] < 3:
        ch2 = None
    tr2 = ch2["lines"][:ch2["N"] + 1] if ch2 is not None else []
    if ch2 is None or land not in tr2:
        # 가장 긴 수평선이 계단참이 아니라 위층 / 아래층 바닥일 수 있다 (패치 77):
        # 사슬 양 끝 선(바닥 / 계단참)을 남기고 다시 찾아, 두 번째 계단과 실제로
        # 함께 쓰는 끝 선을 계단참으로 본다.
        _ends = [tr1[0], tr1[-1]]
        _rest2 = [l for l in line_pairs if l not in tr1[1:-1]]
        _ch3 = find_stair_chain(_rest2, tol=tol)
        if _ch3 is not None and _ch3["N"] >= 3:
            _tr3 = _ch3["lines"][:_ch3["N"] + 1]
            _sh = [l for l in _ends if l in _tr3]
            if len(_sh) == 1 and not any(l in _tr3 for l in tr1[1:-1]):
                ch2 = _ch3; tr2 = _tr3; land = _sh[0]
    if ch2 is None:
        return [ch]
    if land not in tr2:
""")

P(u"B 왕복 계단 X 구간 맞춤 함수", u"""STAIR_BB_AUTO_RISE = True   # B-B 미읽음""", u"""# 왕복 계단 A-A / B-B 같은 X 구간 (패치 77, 사용자 확정)
#   두 단면을 벽~벽 같은 구간으로 맞추고, 자기 선이 없는 X 는 다른 단면의 선(계단참 / 바닥)을 쓴다.
#   위 계단 맨 위 바닥(중간 슬래브) 구간은 두 단면 모두 그 슬래브 위에 선다.
#   중간 슬래브 상단 ~ 상부 슬래브 하단이 STAIR_MID_SLAB_SYS_H 를 넘으면 중간 슬래브 위도
#   시스템 동바리, 이내면 계단실(계단 + 계단참)만.
#   배치는 계단 시작(중간 슬래브 끝) + T/2 부터 계단참 쪽으로 계단 규칙, 중간 슬래브 쪽은 바깥으로 연장.
STAIR_MID_SLAB_SYS_H = 4200.0
STAIR_PAIR_ZONE_MIN = 600.0


def _stair_seg_clip(seg, a0, b0):
    out = []
    for a, b, y in seg:
        a1 = max(float(a), float(a0)); b1 = min(float(b), float(b0))
        if b1 - a1 > 1e-6:
            out.append((a1, b1, y))
    return out


def stair_pair_prepare(pa, pb):
    \"\"\"왕복 계단 두 프로파일을 같은 X 구간으로 맞춘다. 여러 번 불러도 같다 (원래 선에서 다시 계산).
    반환: pair 정보 dict (중간 슬래브 구간이 있을 때) / None\"\"\"
    if not pa or not pb or pa is pb:
        return None
    for p in (pa, pb):
        if "_pair_raw" not in p:
            p["_pair_raw"] = {"seg": list(p["seg"]), "x_min": p["x_min"],
                              "x_max": p.get("x_max", p["x_min"] + p["width"]),
                              "width": p["width"], "y_min": p["y_min"], "y_max": p["y_max"]}
        r = p["_pair_raw"]
        p["seg"] = list(r["seg"]); p["x_min"] = r["x_min"]; p["x_max"] = r["x_max"]
        p["width"] = r["width"]; p["y_min"] = r["y_min"]; p["y_max"] = r["y_max"]
        p.pop("pair", None)
    if not pa.get("rise_dir") or pa.get("rise_dir") == pb.get("rise_dir"):
        return None
    if not pa["seg"] or not pb["seg"]:
        return None
    lo, up = (pa, pb) if pa["y_min"] <= pb["y_min"] else (pb, pa)
    S0 = min(float(pa["x_min"]), float(pb["x_min"]))
    S1 = max(float(pa["x_max"]), float(pb["x_max"]))
    right = (lo.get("rise_dir") == "R")          # 계단참이 오른쪽
    useg = sorted(up["seg"])
    top = useg[0] if right else useg[-1]          # 위 계단 맨 위 바닥 = 중간 슬래브
    zone = None
    if right and abs(top[0] - S0) < 1.0 and top[1] - S0 >= STAIR_PAIR_ZONE_MIN:
        zone = (S0, float(top[1]))
    elif (not right) and abs(top[1] - S1) < 1.0 and S1 - top[0] >= STAIR_PAIR_ZONE_MIN:
        zone = (float(top[0]), S1)
    mid_y = float(top[2])
    _tops = [p.get("slab_top") for p in (pa, pb) if p.get("slab_top") is not None]
    _ts = [p.get("slab_t") for p in (pa, pb) if p.get("slab_t")]
    clear = (max(_tops) - (float(_ts[0]) if _ts else 0.0) - mid_y) if _tops else None
    keep = zone is not None and (clear is None or clear > STAIR_MID_SLAB_SYS_H)
    if zone is not None and not keep:
        if right:
            S0 = zone[1]
        else:
            S1 = zone[0]
    for p in (pa, pb):
        q = pb if p is pa else pa
        a0 = float(p["x_min"]); b0 = float(p["x_max"])
        segs = _stair_seg_clip(p["seg"], S0, S1)
        # 자기 선이 없는 X 는 다른 단면의 선 (계단참 / 바닥은 두 계단이 같이 쓴다)
        segs += _stair_seg_clip(q["seg"], S0, a0) + _stair_seg_clip(q["seg"], b0, S1)
        if keep:
            if right:
                segs = _stair_seg_clip(segs, zone[1], S1) + [(S0, zone[1], mid_y)]
            else:
                segs = _stair_seg_clip(segs, S0, zone[0]) + [(zone[0], S1, mid_y)]
        segs.sort()
        p["seg"] = segs
        p["x_min"] = S0; p["x_max"] = S1; p["width"] = S1 - S0
        p["y_min"] = min(s[2] for s in segs); p["y_max"] = max(s[2] for s in segs)
        if zone is not None:
            p["pair"] = {"right": right, "keep": keep, "mid_y": mid_y, "clear": clear,
                         "zone": ((zone[1] - zone[0]) if keep else 0.0)}
    if zone is None:
        return None
    try:
        dlog("STAIR_PAIR", S0=S0, S1=S1, right=right, zone=zone, keep=keep,
             mid_y=mid_y, clear=clear)
    except Exception:
        pass
    return pa.get("pair")


def stair_coords(ref, ls, hl, T, sdir):
    \"\"\"계단실 X 배치. 왕복 계단 + 중간 슬래브(stair_pair_prepare)면 계단 시작부터, 아니면 get_coords_stair.\"\"\"
    pr = ref.get("pair") if ref else None
    if not pr:
        return get_coords_stair(ls, hl, T, sdir)
    L = float(ls); T = float(T)
    if pr["zone"] <= 0:
        return get_coords_stair(L, hl, T, "LR" if pr["right"] else "RL")
    z = float(pr["zone"])
    r = get_coords_stair(L - z, hl, T, "LR")
    if r[2] is None:
        return r
    c = [z + x for x in r[2]]
    e = calc_spacing_one_dir(c[0], hl)
    if e is None:
        return None, None, None, None
    pos = c[0]; ext = []
    for s in e[1]:
        pos -= s
        ext.append(pos)
    c = sorted(ext + c)
    if not pr["right"]:
        c = sorted(L - x for x in c)
    sps = [c[k + 1] - c[k] for k in range(len(c) - 1)]
    sps = [int(round(v)) if abs(v - round(v)) < 1e-6 else v for v in sps]
    return c[0], L - c[-1], c, sps


STAIR_BB_AUTO_RISE = True   # B-B 미읽음""")

P(u"C 도면: 맞춤 + 배치", u"""    _prof_bb = stair_profile_normalize(db.get("stair_profile_bb"))
    _stair_shift = 0.0""", u"""    _prof_bb = stair_profile_normalize(db.get("stair_profile_bb"))
    _pair = stair_pair_prepare(_prof_aa, _prof_bb)    # 왕복 계단 같은 X 구간 (패치 77)
    if _pair:
        print(u"[계단실] 중간 슬래브 위 높이 {0} {1} - {2}".format(
            (u"{0:.0f}".format(_pair["clear"]) if _pair["clear"] is not None else u"?"),
            (u"> {0:.0f}".format(STAIR_MID_SLAB_SYS_H) if _pair["keep"]
             else u"<= {0:.0f}".format(STAIR_MID_SLAB_SYS_H)),
            (u"중간 슬래브 위도 시스템 동바리" if _pair["keep"] else u"계단실만")))
    _stair_shift = 0.0""")

P(u"D 도면 배치 호출", u"""    aa_low_gap, aa_high_gap, aa_coords, aa_spacings = get_coords_stair(
        ls, hl, stair_T, stair_dir)""", u"""    aa_low_gap, aa_high_gap, aa_coords, aa_spacings = stair_coords(
        (_prof_aa or _prof_bb), ls, hl, stair_T, stair_dir)""")

P(u"E 엑셀 배치값", u"""            _pb = stair_profile_normalize(db.get("stair_profile_bb"))
            _ref = _pa if _pa else _pb""", u"""            _pb = stair_profile_normalize(db.get("stair_profile_bb"))
            stair_pair_prepare(_pa, _pb)
            _ref = _pa if _pa else _pb""")
P(u"E2 엑셀 배치 호출", u"""            _lo, _hi, ac, asp = get_coords_stair(ls, hl, T, sdir)""",
  u"""            _lo, _hi, ac, asp = stair_coords(_ref, ls, hl, T, sdir)""")

P(u"F 미리보기 맞춤", u"""            stair_profile_normalize(_prof_aa_p)
            stair_profile_normalize(_prof_bb_p)
""", u"""            stair_profile_normalize(_prof_aa_p)
            stair_profile_normalize(_prof_bb_p)
            stair_pair_prepare(_prof_aa_p, _prof_bb_p)
""")
P(u"F2 미리보기 배치", u"""            low_gap, high_gap, aa_coords_st, aa_spacings_st = get_coords_stair(ls, hl, stair_T, stair_dir_val)
            if aa_coords_st is None:""", u"""            low_gap, high_gap, aa_coords_st, aa_spacings_st = stair_coords(
                _stair_ref, ls, hl, stair_T, stair_dir_val)
            if aa_coords_st is None:""")

P(u"G 탭3 상태 색", u"""                _lo, _hi, _aa, _asp = get_coords_stair(ls, hl, _T, _d)""",
  u"""                _spf = stair_profiles[i] if i < len(stair_profiles) else {}
                _spa = stair_profile_normalize(_spf.get("aa"))
                _spb = stair_profile_normalize(_spf.get("bb"))
                stair_pair_prepare(_spa, _spb)
                _lo, _hi, _aa, _asp = stair_coords(_spa or _spb, ls, hl, _T, _d)""")

P(u"H 삼단면 자동계산", u"""                low_gap, high_gap, aa_coords_st, aa_spacings_st = get_coords_stair(ls, hl, stair_T, stair_dir_val)
                if aa_coords_st:""", u"""                _spf = stair_profiles[i] if i < len(stair_profiles) else {}
                _spa = stair_profile_normalize(_spf.get("aa"))
                _spb = stair_profile_normalize(_spf.get("bb"))
                stair_pair_prepare(_spa, _spb)
                low_gap, high_gap, aa_coords_st, aa_spacings_st = stair_coords(
                    _spa or _spb, ls, hl, stair_T, stair_dir_val)
                if aa_coords_st:""")

P(u"I 읽기: 두 단면 맞춤 + LS", u"""                _box[_key] = prof
""", u"""                _box[_key] = prof
                # 왕복 계단: A-A / B-B 같은 X 구간 (패치 77) -> LS = 맞춘 폭
                if _box.get("aa") and _box.get("bb"):
                    stair_pair_prepare(_box["aa"], _box["bb"])
                    _lsv.set("{0:.0f}".format(_box["aa"]["width"]))
""")


def read_src(path):
    for enc in ENCODINGS:
        try:
            with open(path, "r", encoding=enc) as f:
                return f.read(), enc
        except UnicodeDecodeError:
            continue
    raise IOError(u"인코딩을 판별하지 못했습니다: {0}".format(path))


def _grab(src, head):
    # 최상위 정의 하나(head 로 시작하는 줄 ~ 다음 최상위 줄 전)를 떼어 온다
    i = src.index(head)
    j = i + len(head)
    while True:
        k = src.find("\n", j)
        if k < 0:
            return src[i:]
        nxt = src[k + 1:k + 2]
        if nxt and nxt not in (" ", "\t", "\n", "#"):
            return src[i:k + 1]
        j = k + 1


def _behavior(out):
    # 사용자 예시(38점 왕복 계단)로 배치 / 바닥 레벨 시험
    ns = {"dlog": (lambda *a, **k: None)}
    code = "SPACING = [305, 609, 914, 1219]\n"
    for h in ("def check_gap(", "def calc_spacing_one_dir(", "def get_coords_stair("):
        code += _grab(out, h) + "\n"
    a = out.index("STAIR_MID_SLAB_SYS_H = 4200.0")
    b = out.index("STAIR_BB_AUTO_RISE = True")
    code += out[a:b]
    exec(compile(code, "selftest", "exec"), ns)
    X = [65882.943, 67365.74, 67625.74, 67885.74, 68145.74, 68405.74, 68665.74,
         68925.74, 69185.74, 70485.74]
    ya = [14123.107 + 166.111 * k for k in range(9)]
    yb = [16780.884 - 166.111 * k for k in range(9)]

    def mk(ys, rd):
        seg = [(X[k], X[k + 1], ys[k]) for k in range(9)]
        return {"seg": seg, "x_min": X[0], "x_max": X[-1], "width": X[-1] - X[0],
                "y_min": min(ys), "y_max": max(ys), "rise_dir": rd,
                "slab_top": 21891.19, "slab_t": 150.0, "T": 260.0}
    pa = mk(ya, "R"); pb = mk(yb, "L")
    pr = ns["stair_pair_prepare"](pa, pb)
    r = ns["stair_coords"](pa, pa["width"], 1219, 260.0, "LR")
    got = [round(X[0] + c, 1) for c in r[2]]
    want = [66276.7, 67495.7, 68714.7, 69628.7, 70237.7]
    ok1 = bool(pr) and pr["keep"] and got == want and pa["seg"][0][2] == 16780.884
    print(u"   {0}  중간 슬래브 위 4960 > 4200: 수직재 {1} (기대 {2})".format(
        u"O" if ok1 else u"X", got, want))
    ns["stair_pair_prepare"](pa, pb)          # 두 번 불러도 같음
    ok2 = [round(X[0] + c, 1) for c in ns["stair_coords"](pa, pa["width"], 1219, 260.0, "LR")[2]] == want
    print(u"   {0}  다시 불러도 같음".format(u"O" if ok2 else u"X"))
    pa = mk(ya, "R"); pb = mk(yb, "L")
    pa["slab_top"] = pb["slab_top"] = 21091.19
    pr = ns["stair_pair_prepare"](pa, pb)
    r = ns["stair_coords"](pa, pa["width"], 1219, 260.0, "LR")
    got = [round(pa["x_min"] + c, 1) for c in r[2]]
    want = [67495.7, 68714.7, 69628.7, 70237.7]
    ok3 = bool(pr) and not pr["keep"] and abs(pa["width"] - 3120.0) < 1e-6 and got == want
    print(u"   {0}  4160 <= 4200: 계단실만 폭 {1:.0f}, 수직재 {2}".format(
        u"O" if ok3 else u"X", pa["width"], got))
    pa = mk(ya, "R"); pb = mk(ya, "R")
    ok4 = ns["stair_pair_prepare"](pa, pb) is None and "pair" not in pa
    print(u"   {0}  같은 방향 두 단면은 그대로".format(u"O" if ok4 else u"X"))
    return ok1 and ok2 and ok3 and ok4


def selftest(src=None):
    print(u"[자체테스트]")
    ok = True
    for name, old, new in PATCHES:
        if not old or old == new:
            print(u"   X  {0}: 빈 / 같은 조각".format(name)); ok = False
    if not ok:
        print(u"\n   => 실패"); return False
    print(u"   O  조각 {0}개".format(len(PATCHES)))
    if src is None:
        print(u"   (대상 파일 없음 - 문법 시험 생략)")
        print(u"\n   => 통과"); return True
    out = src
    for name, old, new in PATCHES:
        if out.count(old) != 1:
            print(u"   X  '{0}' 앵커 {1}번".format(name, out.count(old)))
            print(u"\n   => 실패"); return False
        out = out.replace(old, new, 1)
    try:
        compile(out, TARGET, "exec")
        print(u"   O  치환 결과 문법")
    except SyntaxError as e:
        print(u"   X  문법: {0}".format(e)); print(u"\n   => 실패"); return False
    need = [u"def find_stair_chain(", u"def stair_profile_normalize(", u"def get_coords_stair(",
            u"def calc_spacing_one_dir(", u"stair_profiles = [dict()", u"def _tab3_status_of(i):"]
    miss = [s for s in need if s not in src]
    print(u"   {0}  쓰는 이름 모두 있음{1}".format(u"O" if not miss else u"X",
                                            u"" if not miss else u" (없음: " + u", ".join(miss) + u")"))
    ok = ok and not miss
    if ok:
        try:
            ok = _behavior(out) and ok
        except Exception as e:
            print(u"   X  동작 시험 오류: {0}".format(e)); ok = False
    print(u"\n   => {0}".format(u"통과" if ok else u"실패"))
    return ok


def main():
    if not os.path.exists(TARGET):
        print(u"[중단] {0} 을 찾을 수 없습니다.".format(TARGET))
        return 1
    src, enc = read_src(TARGET)
    if GUARD in src:
        print(u"[대상] {0} ({1}, {2:,} chars)".format(TARGET, enc, len(src)))
        print(u"[건너뜀] 이미 적용되어 있습니다.")
        return 0
    if NEED not in src:
        print(u"[중단] apply_preview_upslope_beam.py (패치 76) 까지 먼저 적용하세요.")
        return 1
    if not selftest(src):
        print(u"\n[중단] 자체테스트 실패 - 파일을 건드리지 않았습니다.")
        return 1
    print("")
    print(u"[대상] {0} ({1}, {2:,} chars)".format(TARGET, enc, len(src)))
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
    print(u"[완료] 왕복 계단 두 단면을 같은 X 구간으로 맞춥니다 (중간 슬래브 4.2m 기준).")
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
