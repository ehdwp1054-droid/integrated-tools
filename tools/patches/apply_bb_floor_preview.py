# -*- coding: utf-8 -*-
r"""
apply_bb_floor_preview.py
[미리보기] 보+슬래브 B-B 방향 바닥 경사 / 단차 (패치 81)

대상 : integrated.py (같은 폴더)
선행 : apply_stair_zone_revert.py (패치 80)

[바뀌는 것]
  탭2 [미리보기] 의 보+슬래브 단면에서 탭3 [B-B바닥] 을 읽었으면 도면과 같은 bb_floor_layout 으로
  - 층고 = 동바리가 가장 높은 Y 줄 기준 (X(좌) 줄의 슬 / 보 잭 / P17 / 상부재 / 유헤드가 도면과 같아짐)
  - Y 줄 비고 = B-B바닥 층고 / 최저 Y / 단차 / 위치별 P17 / 하부재 / 잭 범위 + ⚠잭범위외 / ⚠미지지
  - YS 가 읽은 폭과 다르면 "※B-B바닥 폭 ... ≠ YS → 평탄으로 계산"
  새 함수 bb_floor_preview (대화상자 없음, bb_floor_check 와 같은 기준).
  [B-B바닥] 을 안 읽은 단면 / 다른 모드는 그대로.

안전 : 자체테스트 -> 앵커 전수 확인(각 1곳) -> 자동 백업 -> 치환 ->
       py_compile -> 실패 시 원복
사용 : python apply_bb_floor_preview.py   (또는 더블클릭)
"""
import os
import sys
import shutil
import datetime
import py_compile

TARGET = "integrated.py"
GUARD = "def bb_floor_preview("
NEED = "STAIR_PAIR_ZONE_MIN = 600.0  # 위 계단 맨 위 바닥 폭이 이 이상"
ENCODINGS = ("utf-8", "cp949")

PATCHES = []


def P(name, a, b):
    PATCHES.append((name, a, b))



P(u"A: bb_floor_preview (대화상자 없는 위치별 구성 요약)",
u'''def draw_bb_floor_section(ms, ox, oy, L, sec_slab, bb_gap, bb_coords, bb_spacings, ys, st):
''',
u'''def bb_floor_preview(L, sec_slab, sec_beam):
    """미리보기용 (패치 81): B-B 바닥 위치별 하부 구성 요약 + 경고. 대화상자 없음.
    bb_floor_check 와 같은 기준 - 잭 190~400 (슬래브 / 보 단면), 수평재 사이 미지지 1725 이하."""
    lv = L["levels"]
    xs = sorted(lv)
    out = {"lv_max": max(lv.values()) if lv else 0.0, "n17": [], "upper": [], "jack": [],
           "bad_jack": 0, "free": 0.0, "bad_free": False}
    secs = [sec_slab] + ([sec_beam] if sec_beam else [])
    for k, s in enumerate(secs):
        base = s["jack"] + s["n_p17"] * 1725
        for x in xs:
            jl, ul, nl, err = solve_stair_jack_composition(base - lv[x])
            if err > 0 or not (190 <= jl <= 400):
                out["bad_jack"] += 1
            if k == 0:
                out["n17"].append(nl); out["upper"].append(int(ul)); out["jack"].append(jl)
    if len(xs) >= 2:
        base = sec_slab["jack"] + sec_slab["n_p17"] * 1725
        _n, _jt, lk = _slope_link_levels(xs, lv, base)
        for x in xs:
            seq = [lv[x]] + sorted(lk[x])
            if sec_slab["upper"] > 0:
                seq.append(base + sec_slab["upper"])
            for a, b in zip(seq, seq[1:]):
                out["free"] = max(out["free"], b - a)
        out["bad_free"] = out["free"] > 1725.0 + 1e-6
    n17 = out["n17"]; up = sorted(set(out["upper"]), reverse=True); jk = out["jack"]
    txt = u"B-B바닥 층고 {0:,.0f} (최저 Y {1:,.0f}) / 단차 0~{2:,.0f} / P17×{3} / 하부재 {4} / 잭 {5:.0f}~{6:.0f}".format(
        L["h"], L["y_low"], out["lv_max"],
        (u"{0}".format(n17[0]) if min(n17) == max(n17) else u"{0}~{1}".format(min(n17), max(n17))),
        u"·".join(str(v) for v in up), min(jk), max(jk))
    if out["bad_jack"]:
        txt += u"  ⚠잭범위외 {0}곳".format(out["bad_jack"])
    if out["bad_free"]:
        txt += u"  ⚠미지지 {0:,.0f}".format(out["free"])
    out["txt"] = txt
    return out


def draw_bb_floor_section(ms, ox, oy, L, sec_slab, bb_gap, bb_coords, bb_spacings, ys, st):
''')

P(u"B: 미리보기 보+슬래브 - B-B 바닥이면 층고 = 최고 Y 줄",
u'''            sec_slab, sec_beam = calc_section_pair(h, st, beam_h, jack_user=jack_user)
''',
u'''            # B-B 방향 바닥 경사 / 단차 (패치 81): 도면과 같은 bb_floor_layout - 층고 = 동바리가 가장 높은 Y 줄
            _bbf_pv = None; _bbf_note = u""
            _bbf_raw = BB_FLOOR_PROFS.get(i)
            if _bbf_raw:
                try:
                    _bbf_pv = bb_floor_layout({"bb_floor": _bbf_raw, "ys": ys, "hy": hy, "has_beam": True,
                                               "slope_mode": bool(slope_v.get()), "is_deck": False},
                                              dan_idx=n)
                    if _bbf_pv is not None:
                        h = _bbf_pv["h"]
                    elif not slope_v.get() and abs(ys - float(_bbf_raw.get("width") or 0)) > BB_FLOOR_TOL:
                        _bbf_note = u"※B-B바닥 폭 {0:,.0f} ≠ YS → 평탄으로 계산".format(_bbf_raw.get("width") or 0)
                except Exception:
                    _log_exc(u"show_preview_window")
                    _bbf_pv = None
            sec_slab, sec_beam = calc_section_pair(h, st, beam_h, jack_user=jack_user)
            if _bbf_pv is not None and sec_slab:
                try:
                    _bbf_note = bb_floor_preview(_bbf_pv, sec_slab, sec_beam)["txt"]
                except Exception:
                    _log_exc(u"show_preview_window")
''')

P(u"C: 미리보기 보+슬래브 Y 줄에 B-B 바닥 요약",
u'''                u"{0:,.1f} / {0:,.1f}".format(yg),
                u""))

        else:
            xr = calc_spacing(ls, hl)
''',
u'''                u"{0:,.1f} / {0:,.1f}".format(yg),
                _bbf_note))

        else:
            xr = calc_spacing(ls, hl)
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
    for h in ("def solve_stair_jack_composition(", "def _slope_link_levels(", "def bb_floor_preview("):
        code += _grab(out, h) + "\n"
    exec(compile(code, "selftest", "exec"), ns)
    # 직각 피트 예: 층고 6600, 슬 잭210/P17x3/상부재432, 보 잭210/P17x2/상부재1507, 피트 1000 단차
    lv = {}
    for k, y in enumerate([306, 1220, 2134, 3048, 3962, 4876, 5485, 6094]):
        lv[float(y)] = 1000.0 if 1300 <= y <= 2700 or 4700 <= y <= 6100 else 0.0
    L = {"levels": lv, "h": 6600.0, "y_low": 1524.0}
    s1 = {"jack": 210, "n_p17": 3, "upper": 432, "top": 396.0}
    s2 = {"jack": 210, "n_p17": 2, "upper": 1507, "top": 362.0}
    r = ns["bb_floor_preview"](L, s1, s2)
    ok1 = r["bad_jack"] == 0 and min(r["n17"]) == 2 and max(r["n17"]) == 3 and u"층고 6,600" in r["txt"]
    print(u"   {0}  직각 피트: {1}".format(u"O" if ok1 else u"X", r["txt"]))
    lv2 = dict((k, 0.0) for k in lv)
    r2 = ns["bb_floor_preview"]({"levels": lv2, "h": 5600.0, "y_low": 306.0}, s1, s2)
    ok2 = r2["bad_jack"] == 0 and not r2["bad_free"] and min(r2["n17"]) == 3 == max(r2["n17"])
    print(u"   {0}  평탄: {1}".format(u"O" if ok2 else u"X", r2["txt"]))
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
        print(u"[중단] apply_stair_zone_revert.py (패치 80) 까지 먼저 적용하세요.")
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
    print(u"[완료] 미리보기가 B-B 바닥 경사 / 단차를 반영합니다 (보+슬래브).")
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
