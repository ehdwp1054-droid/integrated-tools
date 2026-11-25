# -*- coding: utf-8 -*-
"""
fix_excel_stair_values.py
[수정] 계단실 / 계단실+보 단면의 엑셀 기입값이 도면과 다르던 문제

대상 : integrated.py (같은 폴더)
선행 : fix_stair_section_dims.py 까지 적용본

[증상 1] 계단실+보인데 엑셀은 '보 없음'으로 만들어진다
  엑셀은 탭1 '보폭 / 보높이' 두 칸이 다 차 있어야 보 있음으로 보고,
  비어 있으면 '단면N_보하부OFF' 매크로를 돌린다.
  계단실+보 창 [적용] 은 탭3 보폭/보높이와 보 체크만 쓰고
  탭1 보폭/보높이는 비워둔다 -> 엑셀에서 보가 빠진다.

[증상 2] 엑셀 최대 수평재가 도면 배치와 다르다
  엑셀에 쓰는 최대 수평재(BT/BW 171~ 행)를 도면 배치가 아니라
  일반 단면 계산식(calc_spacing / calc_spacing_with_beam)으로 다시 계산한다.
    - 계단실 Y : 도면은 중간재 + 좌우 대칭(calc_spacing_stair_y),
                 엑셀은 일반 배치 -> YS 에 따라 최대값이 다르다
    - 계단실 X : 도면은 프로파일 폭 + 계단 배치(get_coords_stair), 엑셀은 일반 배치
    - 계단실+보 : 슬래브 X 에 보 하부 609 / 보 옆 gap 까지 섞이고,
                 보 하부 Y 도 일반 배치, LS/RS 직접 입력도 반영 안 됨
  탭2 [삼단면 자동계산] 도 계단실+보를 일반 보 단면으로 셈 (슬Y/보Y 개수 다름)

[고치는 것]
  1) excel_layout_values(db) : 계단실 / 계단실+보 단면의 엑셀 값을
     도면과 같은 배치 계산에서 직접 뽑는다
       슬래브 X최대 = 좌·우 슬래브 수평재 중 최대 (보 하부·gap 제외)
       슬래브 Y최대 = 도면 Y 배치 중 최대
       보 하부 X최대 = 보 하부 수직재 간격, Y최대 = 도면 Y 배치 중 최대
       슬X / 슬Y / 보X / 보Y 개수 = 도면 배치 개수
  2) 엑셀 최대 수평재 기입이 위 값을 쓴다 (다른 단면은 지금 그대로)
  3) 계단실+보 [적용] 때 탭1 보폭/보높이도 채운다
     + 엑셀 실행 때 계단실+보인데 탭1 보폭/보높이가 비어 있으면 배치값으로
       채워 넣고 알린다 (이미 적용해 둔 단면 대비). 탭2 보X/보Y 가 비었으면 같이 채움
  4) 탭2 [삼단면 자동계산] 이 계단실+보 단면은 배치 결과로 개수를 쓴다

안전 : 자체테스트 -> 앵커 전수 확인(각 1곳) -> 자동 백업 -> 치환 ->
       py_compile -> 실패 시 원복
사용 : python fix_excel_stair_values.py   (또는 더블클릭)
"""
import os
import sys
import shutil
import datetime
import py_compile

TARGET = "integrated.py"
GUARD = "def excel_layout_values("
NEED = "def section_dims_col("
ENCODINGS = ("utf-8", "cp949")

A_OLD = u'''def get_max_spacing(db):
    """단면 하나의 X최대, Y최대 수평재 간격(mm) 반환. 계산 실패 시 None."""
    try:
'''
A_NEW = u'''def excel_layout_values(db):
    """
    계단실 / 계단실+보 단면의 엑셀 기입값을 도면과 같은 배치 계산에서 뽑는다.
    해당 모드가 아니거나 배치 실패면 None (호출 쪽은 예전 계산 그대로).
    반환: {"mode", "x_max", "y_max"(슬래브), "beam", "bx_max", "by_max"(보 하부),
           "slx", "sly", "box", "boy"(개수), "bw", "bh"}
    """
    def _mx(v):
        v = [float(s) for s in (v or [])]
        return int(round(max(v))) if v else None
    try:
        if db.get("sb_mode"):
            L = stair_beam_layout(db.get("sb_data") or {})
            if not L.get("ok"):
                return None
            lc = list(L["left_coords"]); bc = list(L["beam_coords"])
            rc = list(L["right_coords"])
            ssp = list(L["left_sp"] or []) + list(L["right_sp"] or [])
            bsp = [float(b) - float(a) for a, b in zip(bc, bc[1:])]
            ysp = list(L["bb_spacings"] or [])
            ns = [n for n in (len(lc), len(rc)) if n > 0]
            nb = len(L["bb_coords"])
            return {"mode": "sb",
                    "x_max": _mx(ssp), "y_max": _mx(ysp),
                    "beam": bool(bc),
                    "bx_max": (_mx(bsp) if bsp else 609), "by_max": _mx(ysp),
                    "slx": (min(ns) if ns else 0), "sly": nb,
                    "box": len(bc), "boy": nb,
                    "bw": float(L["bw"]), "bh": float(L["bh"])}
        if db.get("stair_mode"):
            # draw_dongbari_stair 와 같은 입력 해석 (프로파일 우선)
            ls = float(db["ls"]); hl = float(db["hl"])
            ys = float(db["ys"]); hy = float(db["hy"])
            T = float(db.get("stair_T", 260) or 260)
            sdir = db.get("stair_dir", "LR") or "LR"
            ctr = stair_center_value(db.get("stair_center", 305))
            _pa = stair_profile_normalize(db.get("stair_profile_aa"))
            _pb = stair_profile_normalize(db.get("stair_profile_bb"))
            _ref = _pa if _pa else _pb
            if _ref:
                ls = float(_ref["width"])
                if _ref.get("T"):
                    T = float(_ref["T"])
                sdir = "LR" if _ref.get("rise_dir") == "R" else "RL"
            _lo, _hi, ac, asp = get_coords_stair(ls, hl, T, sdir)
            _yr = calc_spacing_stair_y(ys, hy, center=ctr)
            ysp = list(_yr[1]) if _yr and _yr[1] else []
            _bg, bcy = get_coords_stair_y(ys, hy, center=ctr)
            return {"mode": "stair",
                    "x_max": _mx(asp), "y_max": _mx(ysp),
                    "beam": False, "bx_max": None, "by_max": None,
                    "slx": len(ac or []), "sly": len(bcy or []),
                    "box": 0, "boy": 0, "bw": None, "bh": None}
    except Exception as e:
        print(u"[엑셀 배치값 계산 오류]: {0}".format(e))
    return None


def get_max_spacing(db):
    """단면 하나의 X최대, Y최대 수평재 간격(mm) 반환. 계산 실패 시 None."""
    # 계단실 / 계단실+보 는 도면 배치에서 직접 (일반 계산식과 다르다)
    # (배치가 안 나오는 값은 예전 계산으로 둔다 - 도면도 그 경우 실패한다)
    _ev = excel_layout_values(db)
    if _ev is not None and _ev["x_max"] is not None and _ev["y_max"] is not None:
        return _ev["x_max"], _ev["y_max"]
    try:
'''

B_OLD = u'''            # 보 있는 경우: 보 하부 간격도 별도 계산
            if db["has_beam"]:
'''
B_NEW = u'''            # 보 있는 경우: 보 하부 간격도 별도 계산
            _evb = excel_layout_values(db)
            if _evb is not None and _evb.get("beam"):
                # 계단실+보: 도면 배치의 보 하부 X 간격 / Y 배치 최대
                if _evb["bx_max"] is not None:
                    lines.append(u'ws.Range("BT{0}").Value = {1}'.format(bo_row, _evb["bx_max"]))
                if _evb["by_max"] is not None:
                    lines.append(u'ws.Range("BW{0}").Value = {1}'.format(bo_row, _evb["by_max"]))
            elif db["has_beam"]:
'''

C_OLD = u'''        if d["deck"]:
            lines.append(u'ws.Cells({0},114).Value = True'.format(bo_row))
'''
C_NEW = u'''        # 계단실+보: 엑셀은 탭1 보폭/보높이가 다 있어야 '보 있음'으로 만든다.
        # 비어 있으면 배치값으로 채운다 (탭2 보X/보Y 가 비었으면 같이).
        if (dongbari_data and i < len(dongbari_data) and not d["deck"]
                and dongbari_data[i].get("sb_mode")):
            _evb = excel_layout_values(dongbari_data[i])
            if _evb is not None and _evb.get("beam"):
                d = dict(d)
                if not (d["bo1"] and d["bo2"]):
                    d["bo1"] = u"{0:.0f}".format(_evb["bw"])
                    d["bo2"] = u"{0:.0f}".format(_evb["bh"])
                    print(u"[계단실+보] {0}번 탭1 보폭/보높이가 비어 있어 {1} x {2} 로 "
                          u"엑셀에 넣습니다 (보 있음)".format(n, d["bo1"], d["bo2"]))
                for _k in ("slx", "sly", "box", "boy"):
                    _v = str(_evb[_k])
                    if not d.get(_k):
                        d[_k] = _v
                    elif d[_k] != _v:
                        print(u"[계단실+보] {0}번 탭2 {1} = {2} (도면 배치 {3}) - "
                              u"[삼단면 자동계산] 을 다시 누르세요".format(n, _k, d[_k], _v))
        if d["deck"]:
            lines.append(u'ws.Cells({0},114).Value = True'.format(bo_row))
'''

D_OLD = u'''                       "jack_user": jack_v, "has_beam": has_v,
'''
D_NEW = u'''                       "jack_user": jack_v, "has_beam": has_v,
                       "bo1": tab1_bo1_v, "bo2": tab1_bo2_v,
'''

E_OLD = u'''    _set("beam_h", "{0:.0f}".format(L["bh"]), u"탭3 보높이")
'''
E_NEW = u'''    _set("beam_h", "{0:.0f}".format(L["bh"]), u"탭3 보높이")
    # 엑셀은 탭1 보폭/보높이가 있어야 '보 있음'으로 만든다
    _set("bo1", "{0:.0f}".format(L["bw"]), u"탭1 보폭")
    _set("bo2", "{0:.0f}".format(L["bh"]), u"탭1 보높이")
'''

F_OLD = u'''            deck_v = entries_tab1[i][4]
            is_deck = deck_v.get()
'''
F_NEW = u'''            deck_v = entries_tab1[i][4]
            is_deck = deck_v.get()
            # 계단실+보: 도면과 같은 배치 결과로 개수를 쓴다
            _sbx = sb_boxes[i] if i < len(sb_boxes) else None
            if _sbx and _sbx.get("on") and not is_deck:
                _ev = excel_layout_values({"sb_mode": True, "sb_data": _sbx})
                if _ev is not None:
                    slx_v.set(str(_ev["slx"])); sly_v.set(str(_ev["sly"]))
                    box_v.set(str(_ev["box"]) if _ev["beam"] else "")
                    boy_v.set(str(_ev["boy"]) if _ev["beam"] else "")
                    continue
'''

PATCHES = [
    (u"A 배치값 함수 + 최대 수평재", A_OLD, A_NEW),
    (u"B 보 하부 최대 수평재", B_OLD, B_NEW),
    (u"C 엑셀 실행 때 보 있음 보정", C_OLD, C_NEW),
    (u"D 창 -> 탭1 보폭/보높이 연결", D_OLD, D_NEW),
    (u"E 적용 때 탭1 보폭/보높이 기입", E_OLD, E_NEW),
    (u"F 삼단면 자동계산", F_OLD, F_NEW),
]


def selftest():
    print(u"[자체테스트]")
    ok = True
    import textwrap
    fake_L = {"ok": True, "left_coords": [0, 609, 1523, 2742], "beam_coords": [-304.5, 304.5],
              "right_coords": [0, 609, 914], "left_sp": [609, 914, 1219], "right_sp": [609, 305],
              "bb_spacings": [1219, 305, 1219], "bb_coords": [0, 1, 2, 3], "bw": 400.0, "bh": 600.0}
    ns = {"stair_beam_layout": lambda sb: fake_L}
    exec(compile(A_NEW.split(u"def get_max_spacing(")[0], "<A>", "exec"), ns)
    ev = ns["excel_layout_values"]({"sb_mode": True, "sb_data": {}})
    want = {"x_max": 1219, "y_max": 1219, "bx_max": 609, "by_max": 1219,
            "slx": 3, "sly": 4, "box": 2, "boy": 4, "beam": True}
    bad = [(k, ev.get(k), v) for k, v in want.items() if ev.get(k) != v]
    if bad:
        print(u"   X  계단실+보 값: {0}".format(bad)); ok = False
    else:
        print(u"   O  계단실+보: 슬래브 X/Y 최대 1219/1219, 보 하부 609/1219, 개수 3/4/2/4")
    fake_L["left_sp"] = [305, 305]; fake_L["right_sp"] = [305]
    ev = ns["excel_layout_values"]({"sb_mode": True, "sb_data": {}})
    if ev["x_max"] != 305:
        print(u"   X  보 하부 609 가 슬래브 최대에 섞임: {0}".format(ev["x_max"])); ok = False
    else:
        print(u"   O  슬래브 X최대에 보 하부 609 / gap 이 안 섞임")
    if ns["excel_layout_values"]({"ls": "1"}) is not None:
        print(u"   X  일반 단면은 None 이어야 함"); ok = False
    else:
        print(u"   O  일반 단면은 예전 계산 그대로")
    for nm, o, n in PATCHES[1:]:
        _old = set(o.split(u"\n"))
        _add = u"\n".join(l for l in n.split(u"\n") if l not in _old)
        _add = textwrap.dedent(_add)
        if nm.startswith(u"B"):
            _add += u"\n    pass\n"
        if nm.startswith(u"D"):
            _add = u"x = {" + _add + u"}"
        try:
            compile(_add.replace(u"continue", u"pass"), "<x>", "exec")
        except SyntaxError as e:
            print(u"   X  {0} 문법: {1}".format(nm, e)); ok = False
    if ok:
        print(u"   O  연결 코드 문법")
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
        print(u"[중단] fix_stair_section_dims.py 까지 먼저 적용하세요.")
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
    print(u"[완료] 계단실 / 계단실+보 엑셀 값이 도면 배치를 따릅니다.")
    print(u"       이미 계단실+보를 적용해 둔 단면은 [삼단면 자동계산] 을 한 번 더 누르세요.")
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
