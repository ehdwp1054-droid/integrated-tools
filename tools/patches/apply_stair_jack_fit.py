# -*- coding: utf-8 -*-
r"""
apply_stair_jack_fit.py
[계단실] 위치별 잭이 190~400 에 정확히 들도록 공통 잭 자동 조정 (패치 83)

대상 : integrated.py (같은 폴더)
선행 : apply_bb_floor_mgt_brace.py (패치 82)

[원인]
  자동 잭은 동바리가 가장 높은 한 지점만 보고 정한다. 나머지 위치는 잭 + 하부재(0~1507) + P17 로 재분해하는데
  하부재 간격(212~218)이 잭 범위 폭(210)보다 커서, 어떤 높이는 정확한 조합이 없다
  (남은 높이 401~405, 617~621, 1480, 1692~1696, 1908~1914 ...) -> 잭 187~189 / 401~403.
[바뀌는 것]
  stair_jack_fit: 자동 잭이 어떤 위치에서 벗어나면, 가능한 잭 중 가장 가까운 값(같으면 300~350)으로
  모든 위치가 정확히 맞는 잭을 쓴다. 사용자가 잭을 넣었으면 그대로 쓰고 경고 창만.
  도면 / MGT / 배치 검토 (draw_dongbari_stair) + 미리보기 (stair_preview_levels, 같은 바닥 계산).
  예: 42점 계단 잭 350 (위치 1곳 403) -> 340 (202~399).
  계단실+보(pick_stair_beam_jack) 와 다른 모드는 그대로.

안전 : 자체테스트 -> 앵커 전수 확인(각 1곳) -> 자동 백업 -> 치환 ->
       py_compile -> 실패 시 원복
사용 : python apply_stair_jack_fit.py   (또는 더블클릭)
"""
import os
import sys
import shutil
import datetime
import py_compile

TARGET = "integrated.py"
GUARD = "def stair_jack_fit("
NEED = "패치 82: 하부 가변 링크(yext)는 바닥이 다른 바로 그 이웃 사이에만"
ENCODINGS = ("utf-8", "cp949")

PATCHES = []


def P(name, a, b):
    PATCHES.append((name, a, b))



P(u"A: stair_jack_fit / stair_preview_levels",
u'''def calc_stair_section(h_top, st, jack_user=None):
''',
u'''def stair_jack_fit(h_top, st, sec, levels, jack_user=None):
    """계단실 공통 잭 (패치 83): 모든 수직재 위치의 하부 재분해(잭 + 하부재 + P17)가 잭 190~400 에
    정확히 들도록. 자동 잭이 어떤 위치에서 벗어나면 가능한 잭 중 가장 가까운 값(같으면 300~350 쪽)으로.
    사용자 지정 잭은 바꾸지 않는다. 반환 (sec, 벗어난 위치 수)."""
    if sec is None or not levels:
        return sec, 0

    def _nbad(s):
        b = s["jack"] + s["n_p17"] * 1725
        return sum(1 for f in levels if solve_stair_jack_composition(b - f)[3] > 0)
    nb = _nbad(sec)
    if nb == 0 or jack_user is not None:
        return sec, nb
    cands = sorted(find_valid_jacks(h_top, st),
                   key=lambda j: (abs(j - sec["jack"]), 0 if 300 <= j <= 350 else 1, j))
    for j in cands:
        if j == sec["jack"]:
            continue
        s2 = calc_section(h_top, st, jack_user=j)
        if s2 is not None and _nbad(s2) == 0:
            return s2, 0
    return sec, nb


def stair_preview_levels(pa, pb, coords, spacings, R, N, T, sdir, aa_off=0.0, bb_off=0.0):
    """미리보기용 계단 바닥 레벨 (draw_dongbari_stair 와 같은 순서, 패치 83). 값 목록."""
    base_y = min(p["y_min"] for p in (pa, pb) if p) if (pa or pb) else None
    if pa is not None:
        la = stair_floor_levels_from_profile(pa, coords, base_y, label="AA")
    else:
        la = calc_stair_floor_levels(R, N, T, sdir, coords, spacings)
        if aa_off:
            la = dict((x, v + aa_off) for x, v in la.items())
    sdir_bb = "RL" if sdir == "LR" else "LR"
    auto = False
    if pb is None and not bb_off and STAIR_BB_AUTO_RISE:
        bb_off = (float(pa["y_max"]) - float(base_y)) if pa is not None else float(R) * float(N)
        auto = bb_off > 0
    if pb is not None:
        lb = stair_floor_levels_from_profile(pb, coords, base_y, label="BB")
    else:
        lb = calc_stair_floor_levels(R, N, T, sdir_bb, coords, spacings)
        if bb_off:
            lb = dict((x, v + bb_off) for x, v in lb.items())
    sh = stair_profile_shift(pa, pb, coords)
    if sh:
        if pa is not None:
            la = dict((x, v - sh) for x, v in la.items())
        if pb is not None or (auto and pa is not None):
            lb = dict((x, v - sh) for x, v in lb.items())
    return list(la.values()) + list(lb.values())


def calc_stair_section(h_top, st, jack_user=None):
''')

P(u"B: draw_dongbari_stair - 위치별 잭 확인 후 공통 잭 조정",
u'''    load_data = read_load_data(dan_idx) if dan_idx else None

    # ═════════════════════════════════════
    # 평면도''',
u'''    # 계단 위치별 잭이 190~400 에 정확히 들도록 공통 잭 조정 (패치 83)
    _sec_fit, _nbad_j = stair_jack_fit(h, st, sec_high,
                                       list(floor_levels_aa.values()) + list(floor_levels_bb.values()),
                                       jack_user=_jack_user)
    if _sec_fit is not sec_high:
        print(u"[계단실] {0}번 잭 {1} -> {2}: 계단 위치별 잭이 190~400 에 들도록 조정 "
              u"(P17 x{3} / 상부재 {4} / 유헤드 {5:.0f})".format(
                  dan_idx or u"?", sec_high["jack"], _sec_fit["jack"], _sec_fit["n_p17"],
                  _sec_fit["upper"], _sec_fit["top"]))
        sec_high = _sec_fit
    elif _nbad_j:
        _msg_j = (u"{0}번 계단실: 지정한 잭 {1} 로는 {2}곳의 잭이 190~400 을 조금 벗어납니다 "
                  u"(하부재 길이 간격 때문). 잭 칸을 비우면 자동으로 맞는 잭을 찾습니다.".format(
                      dan_idx or u"?", sec_high["jack"], _nbad_j))
        if _jack_user is None:
            _msg_j = (u"{0}번 계단실: 어떤 공통 잭으로도 {1}곳의 잭이 190~400 을 조금 벗어납니다.".format(
                dan_idx or u"?", _nbad_j))
        print(u"[계단실] " + _msg_j)
        try:
            messagebox.showwarning(u"계단실 잭 확인", _msg_j)
        except Exception:
            pass

    load_data = read_load_data(dan_idx) if dan_idx else None

    # ═════════════════════════════════════
    # 평면도''')

P(u"C: 미리보기 계단실 - 같은 잭 조정",
u'''            sec_high = calc_stair_section(h, st, jack_user=jack_user)
            if sec_high:
                _warn_st = u"  ⚠범위외" if (sec_high["top"] < 280 or sec_high["top"] > 400) else u""
''',
u'''            sec_high = calc_stair_section(h, st, jack_user=jack_user)
            _nb_pv = 0
            if sec_high:   # 계단 위치별 잭 190~400 (패치 83, 도면과 같은 조정)
                try:
                    _lv_pv = stair_preview_levels(
                        _prof_aa_p, _prof_bb_p, aa_coords_st, aa_spacings_st,
                        stair_R, stair_N, stair_T, stair_dir_val,
                        float(stair_aa_offset_v.get() or 0), float(stair_bb_offset_v.get() or 0))
                    sec_high, _nb_pv = stair_jack_fit(h, st, sec_high, _lv_pv, jack_user=jack_user)
                except Exception:
                    _log_exc(u"show_preview_window")
            if sec_high:
                _warn_st = u"  ⚠범위외" if (sec_high["top"] < 280 or sec_high["top"] > 400) else u""
                if _nb_pv:
                    _warn_st += u"  ⚠위치별 잭 {0}곳 190~400 밖".format(_nb_pv)
''')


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
    ns = {"UPPER_PARTS": [1507, 1291, 1079, 863, 648, 432, 216]}
    code = ""
    for h in ("def calc_v_coords(", "def calc_section(", "def find_valid_jacks(", "def solve_stair_jack_composition(",
              "def stair_jack_fit("):
        code += _grab(out, h) + "\n"
    exec(compile(code, "selftest", "exec"), ns)
    # 42점 계단: 층고 7290 / 슬래브 150, 수직재 위치 바닥 0 / 1050 / 1890 / 2100 / 2940 / 3780
    lv = [0.0, 1050.0, 1890.0, 2100.0, 2940.0, 3780.0]
    s0 = ns["calc_section"](7290.0, 150.0)
    s1, nb = ns["stair_jack_fit"](7290.0, 150.0, s0, lv)
    b1 = s1["jack"] + s1["n_p17"] * 1725
    js = [ns["solve_stair_jack_composition"](b1 - f)[0] for f in lv]
    ok1 = s0["jack"] == 350 and s1["jack"] == 340 and nb == 0 and 190 <= min(js) and max(js) <= 400
    print(u"   {0}  42점 계단: 잭 {1} -> {2}, 위치별 잭 {3:.0f}~{4:.0f}".format(
        u"O" if ok1 else u"X", s0["jack"], s1["jack"], min(js), max(js)))
    s2, nb2 = ns["stair_jack_fit"](7290.0, 150.0, ns["calc_section"](7290.0, 150.0, jack_user=300), lv, jack_user=300)
    ok2 = s2["jack"] == 300 and nb2 == 1
    print(u"   {0}  사용자 잭 300 은 그대로 (벗어남 {1}곳 -> 경고)".format(u"O" if ok2 else u"X", nb2))
    return ok1 and ok2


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
        print(u"[중단] apply_bb_floor_mgt_brace.py (패치 82) 까지 먼저 적용하세요.")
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
    print(u"[완료] 계단실 위치별 잭이 190~400 에 들도록 공통 잭을 자동 조정합니다.")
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
