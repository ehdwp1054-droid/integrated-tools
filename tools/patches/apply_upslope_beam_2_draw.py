# -*- coding: utf-8 -*-
"""
apply_upslope_beam_2_draw.py
[기능] 상부경사+보 2단계 - 배치 계산 / 도면(평면·A-A·B-B) / MGT

대상 : integrated.py (같은 폴더)
선행 : apply_upslope_beam_1_read.py 까지 적용본

[지금]
  상부경사에서 '보 있음' 이면 '아직 지원하지 않습니다' 창을 띄우고 도면/MGT 를 건너뛴다.

[규칙] (확정)
  - 보는 경사와 직교 (A-A 에 보 단면). 구간 = LS + 보폭 + RS
  - 보 하단은 수평: 보 하단 = 보 중심의 슬래브 상단 - 보춤
  - 잭은 전 구간(슬래브 + 보 하부) 공통. P17 / 상부재 / 유헤드가 위치별로 맞춘다
  - 슬래브 유헤드 목표 = 슬래브 상단(그 위치) - (슬래브두께 + 187)/cos  (지금 상부경사와 같음)
    보 하부 유헤드 목표 = 보 하단 - 271 (84 + 187, 일반 보와 같은 형틀)
  - X 배치는 일반 보 단면과 같은 calc_spacing_with_beam (gap 305 등)
  - 가새는 일반 보 단면과 같은 패턴
      좌슬래브: 보 쪽 끝부터 %4, 첫 가새 좌 / 보 하부: 왼쪽부터, 첫 좌 /
      우슬래브: 보 쪽 끝부터, 첫 우 / 보 옆 gap 칸: 없음
  - 수평재는 기존 상부경사와 같다 (양쪽 기둥에 다 부재가 있는 레벨 + 상부재 어긋남 한 단)
  - B-B 는 슬래브 쪽 가장 높은 기둥 기준 (지금 상부경사와 같음)
  - MGT 는 도면과 같은 기둥/수평재/가새, 하중은 슬래브 절점 / 보 하부 절점 따로

[바뀌는 것]
  - upslope_beam_layout(db) : 배치·기둥 계산 (도면 / 상태색 / 엑셀이 같이 씀)
  - draw_dongbari_upper_slope_beam : 평면(보) / A-A(경사 + 보) / B-B / MGT
  - draw_section_upslope / generate_mgt_upslope 에 선택 인자 추가
      brace_sides(스팬별 가새 방향), uhead_map(기둥별 유헤드 블록), beam_xs(보 하중 절점)
    인자를 안 주면 지금과 완전히 같다 (보 없는 상부경사 그대로)

안전 : 자체테스트 -> 앵커 전수 확인(각 1곳) -> 자동 백업 -> 치환 ->
       py_compile -> 실패 시 원복
사용 : python apply_upslope_beam_2_draw.py   (또는 더블클릭)
"""
import os
import sys
import shutil
import datetime
import py_compile

TARGET = "integrated.py"
GUARD = "def upslope_beam_layout("
NEED = "def upslope_detect_beam("
ENCODINGS = ("utf-8", "cp949")

A_OLD = u'''def draw_dongbari_upper_slope(ms, ox, oy, db, mgt_path, dan_idx=None):
'''
A_NEW = r'''# ============================================================
# 상부 경사 + 보 (보는 경사와 직교, 보 하단 수평, 잭 전 구간 공통)
# ============================================================
UPSLOPE_BEAM_FORM_H = 271.0    # 보 하단 ~ 유헤드 상단 (84 + 187, 일반 보와 같음)


def upslope_beam_brace_sides(n_l, n_b, n_r, spacings):
    """
    스팬별 가새 방향 (일반 보 단면과 같은 패턴). 반환 길이 = 전체 스팬 수.
      좌슬래브: 보 쪽 끝부터 %4, 첫 'l' / 보 하부: 왼쪽부터, 첫 'l' /
      우슬래브: 보 쪽(왼쪽) 끝부터, 첫 'r' / 그룹 사이 gap: None
    BRACE_H 가 아닌 칸은 None.
    """
    def _s(idx, first):
        if idx % 4 == 0:
            return first
        if idx % 4 == 2:
            return "r" if first == "l" else "l"
        return None
    out = []
    if n_l > 1:
        out += [_s(n_l - 2 - k, "l") for k in range(n_l - 1)]
    if n_l > 0 and n_b > 0:
        out.append(None)
    if n_b > 1:
        out += [_s(k, "l") for k in range(n_b - 1)]
    if n_b > 0 and n_r > 0:
        out.append(None)
    if n_r > 1:
        out += [_s(k, "r") for k in range(n_r - 1)]
    for k in range(len(out)):
        sp = int(round(spacings[k])) if k < len(spacings) else 0
        if sp not in BRACE_H:
            out[k] = None
    return out


def upslope_beam_layout(db):
    """
    상부경사+보 배치 / 기둥 계산 (ZWCAD 불필요). 도면 / 탭3 상태색 / 엑셀이 같이 쓴다.
    반환: {"ok": True, ...} 또는 {"ok": False, "msg": 사유}
    좌표: 'c' 는 보 중심 기준(calc_spacing_with_beam), 'x' 는 구간 왼쪽 끝 기준.
    """
    try:
        ls = float(db["ls"]); hl = float(db["hl"] or 1219)
        ys = float(db["ys"]); hy = float(db["hy"] or 1219)
        h = float(db["h"]); st = float(db["st"])
        rs = float(db.get("rs") or 0)
        bw = float(db.get("beam_w") or 0); bh = float(db.get("beam_h") or 0)
        bg = float(db.get("beam_gap") or 305)
        bgr = float(db.get("beam_gap_r") or bg)
        drop = float(db.get("upslope_drop") or 0)
    except Exception:
        return {"ok": False, "msg": u"LS / RS / 보폭 / 보높이 / 층고 / 낙차 입력값을 확인하세요."}
    high = (db.get("upslope_high") or "R").upper()
    _jr = db.get("jack_user")
    ju = int(_jr) if _jr else None
    if db.get("is_deck"):
        return {"ok": False, "msg": u"데크 + 상부경사는 아직 지원하지 않습니다."}
    if drop <= 0:
        return {"ok": False, "msg": u"낙차가 0 입니다."}
    if bw <= 0 or bh <= 0:
        return {"ok": False, "msg": u"보폭 / 보높이를 입력하세요 ([상부읽기] 로 읽으면 자동)."}
    if bh <= st + 1.0:
        return {"ok": False, "msg": u"보높이 {0:.0f} 가 슬래브 두께 {1:.0f} 보다 작습니다 "
                                    u"(보높이는 슬래브 상단부터의 전체 춤).".format(bh, st)}
    total = ls + bw + rs

    br = calc_spacing_with_beam(ls, rs, bw, bg, hl, beam_gap_r=bgr)
    if br[0] is None:
        return {"ok": False, "msg": u"X 배치 실패 (LS {0:.0f} / RS {1:.0f} / 보폭 {2:.0f} / "
                                    u"gap {3:.0f}/{4:.0f})".format(ls, rs, bw, bg, bgr)}
    left_gap, aa_coords, aa_spacings, left_sp, right_sp, right_gap, beam_half = br
    bb_gap, bb_coords = get_coords(ys, hy)
    _, bb_spacings = calc_spacing(ys, hy)
    if bb_coords is None:
        return {"ok": False, "msg": u"Y 배치 실패 (YS / HY 확인)"}

    x_off = ls + bw / 2.0
    left_c = [float(c) for c in aa_coords if c < -beam_half - 1e-6]
    right_c = [float(c) for c in aa_coords if c > beam_half + 1e-6]
    beam_c = [-beam_half + k * 609.0 for k in range(get_beam_vert_count(bw))]

    _cos = upslope_cos(drop, total)
    _form_v = (st + UPSLOPE_FORM_H) / _cos
    beam_top = upslope_h_at(h, drop, high, total, ls + bw / 2.0)
    beam_bot = beam_top - bh
    targets = {}; group = {}
    for c in left_c + right_c:
        x = round(c + x_off, 3)
        targets[x] = upslope_h_at(h, drop, high, total, x) - _form_v
        group[x] = "slab"
    for c in beam_c:
        x = round(c + x_off, 3)
        targets[x] = beam_bot - UPSLOPE_BEAM_FORM_H
        group[x] = "beam"

    jack, cols = build_upper_slope_columns(targets, jack_user=ju)
    if not cols:
        return {"ok": False, "msg": u"기둥 구성 계산 실패"}
    x_ord = sorted(cols.keys())
    sp_all = [round(b - a, 1) for a, b in zip(x_ord, x_ord[1:])]
    spans = upslope_span_links(x_ord, cols, jack)
    # 미지지는 도면 / MGT 에 실제로 들어가는 '상부재 어긋남 한 단'(UPSLOPE_LINK_ODD)까지
    # 넣고 센다. 보 옆 슬래브 기둥은 상부재가 길어 이 한 단이 없으면 과다 경고가 난다.
    _sp_draw = []
    for _k in range(len(x_ord) - 1):
        _a = cols[x_ord[_k]]; _b = cols[x_ord[_k + 1]]
        _lv = list(spans[_k])
        if UPSLOPE_LINK_ODD and abs(_a["jjo"] - _b["jjo"]) > 1e-6:
            _lo = min(_a["jjo"], _b["jjo"])
            if _lo > (max(_lv) if _lv else float(jack)) + 1e-6:
                _lv.append(_lo)
        _sp_draw.append(_lv)
    free = upslope_free_lengths(x_ord, cols, _sp_draw)
    sides = upslope_beam_brace_sides(len(left_c), len(beam_c), len(right_c), sp_all)

    slab_x = [x for x in x_ord if group[x] == "slab"] or list(x_ord)
    beam_x = [x for x in x_ord if group[x] == "beam"]
    x_tall = max(slab_x, key=lambda k: cols[k]["head"])

    def _sec(x):
        c = cols[x]
        return {"jack": jack, "n_p17": c["n_p17"], "upper": c["upper"], "top": c["top"]}
    sec_tall = _sec(x_tall)
    h_bb = cols[x_tall]["head"] + UPSLOPE_FORM_H + st
    return {"ok": True, "ls": ls, "rs": rs, "bw": bw, "bh": bh, "bg": bg, "bgr": bgr,
            "hl": hl, "ys": ys, "hy": hy, "h": h, "st": st, "drop": drop, "high": high,
            "total": total, "x_off": x_off, "cos": _cos,
            "beam_top": beam_top, "beam_bot": beam_bot,
            "left_gap": left_gap, "right_gap": right_gap, "beam_half": beam_half,
            "aa_coords": aa_coords, "aa_spacings": aa_spacings,
            "left_sp": left_sp, "right_sp": right_sp,
            "left_c": left_c, "beam_c": beam_c, "right_c": right_c,
            "bb_gap": bb_gap, "bb_coords": bb_coords, "bb_spacings": bb_spacings,
            "jack": jack, "cols": cols, "x_ord": x_ord, "sp_all": sp_all,
            "spans": spans, "free": free, "sides": sides, "group": group,
            "slab_x": slab_x, "beam_x": beam_x, "x_tall": x_tall,
            "sec_tall": sec_tall, "sec_of": _sec, "h_bb": h_bb,
            "uhead_map": dict((x, ("_uhb" if group[x] == "beam" else "_uha"))
                              for x in x_ord)}


def draw_upslope_beam_outline(ms, ox, oy, length, h_high, drop, high, slab_t,
                              beam_x, beam_w, beam_h):
    """
    상부경사+보 A-A 외곽선. 슬래브 상단은 경사 한 줄, 슬래브 하단 / 형틀선(12/62/187)은
    보에서 끊긴다(형틀선은 보 측면에서 63.5 띄움 - 일반 보와 같음).
    보: 측면 수직, 하단 수평 (보 하단 = 보 중심 슬래브 상단 - 보춤).
    장선(js50)은 슬래브 구간에만, 경사를 따라 회전.
    """
    import math
    ox = float(ox); oy = float(oy); length = float(length); slab_t = float(slab_t)
    bx0 = float(beam_x); bx1 = bx0 + float(beam_w)

    def yt(x):
        return upslope_h_at(h_high, drop, high, length, x)
    y0 = yt(0.0); y1 = yt(length)
    draw_line(ms, ox, oy, ox + length, oy)                 # 바닥
    draw_line(ms, ox, oy, ox, oy + y0)                     # 좌측
    draw_line(ms, ox + length, oy, ox + length, oy + y1)   # 우측
    draw_line(ms, ox, oy + y0, ox + length, oy + y1)       # 슬래브 상단
    _cos = upslope_cos(abs(y1 - y0), length)
    sv = slab_t / _cos
    yb = yt((bx0 + bx1) / 2.0) - float(beam_h)
    # 슬래브 하단 (보에서 끊김)
    if bx0 > 1e-6:
        draw_line(ms, ox, oy + y0 - sv, ox + bx0, oy + yt(bx0) - sv)
    if bx1 < length - 1e-6:
        draw_line(ms, ox + bx1, oy + yt(bx1) - sv, ox + length, oy + y1 - sv)
    # 보
    draw_line(ms, ox + bx0, oy + yt(bx0) - sv, ox + bx0, oy + yb)
    draw_line(ms, ox + bx0, oy + yb, ox + bx1, oy + yb)
    draw_line(ms, ox + bx1, oy + yb, ox + bx1, oy + yt(bx1) - sv)
    # 형틀선 (보 측면에서 63.5 띄움)
    segs = []
    if bx0 - 63.5 > 1e-6:
        segs.append((0.0, bx0 - 63.5))
    if bx1 + 63.5 < length - 1e-6:
        segs.append((bx1 + 63.5, length))
    for off in (slab_t + 12, slab_t + 62, slab_t + 187):
        _v = off / _cos
        for a, b in segs:
            draw_line(ms, ox + a, oy + yt(a) - _v, ox + b, oy + yt(b) - _v)
    # 장선 - 구간마다 가운데부터 경사면 180 간격
    ang = math.atan2(y1 - y0, length)
    _step = 180.0 * _cos
    for a, b in segs:
        cx = (a + b) / 2.0
        pos = [cx]
        p = cx + _step
        while p <= b:
            pos.append(p); p += _step
        p = cx - _step
        while p >= a:
            pos.append(p); p -= _step
        for px in pos:
            insert_block(ms, "js50", ox + px, oy + yt(px) - (slab_t + 62) / _cos,
                         rotation=ang)


def draw_dongbari_upper_slope_beam(ms, ox, oy, db, mgt_path, dan_idx=None):
    """상부경사 + 보 도면 / MGT. 규칙은 upslope_beam_layout 참고."""
    L = upslope_beam_layout(db)
    if not L.get("ok"):
        print(u"[상부경사+보] {0}".format(L.get("msg")))
        try:
            messagebox.showwarning(u"도면 생성 건너뜀",
                                   u"상부경사+보 단면: {0}".format(L.get("msg")))
        except Exception:
            pass
        return 0
    cols = L["cols"]; x_ord = L["x_ord"]; jack = L["jack"]
    x_off = L["x_off"]; total = L["total"]
    try:
        dlog_section("UPSLOPE_BEAM dan_idx={0}".format(dan_idx))
        dlog("UPSLOPE_BEAM_INPUT", ls=L["ls"], rs=L["rs"], bw=L["bw"], bh=L["bh"],
             total=total, h=L["h"], st=L["st"], drop=L["drop"], high=L["high"],
             beam_top=L["beam_top"], beam_bot=L["beam_bot"], jack=jack,
             x_tall=L["x_tall"], h_bb=L["h_bb"])
        dlog_table("UPSLOPE_BEAM_COLUMNS",
                   ["x", "group", "n_p17", "upper", "top", "err", "head", "free", "brace"],
                   [[x, L["group"][x], cols[x]["n_p17"], cols[x]["upper"], cols[x]["top"],
                     cols[x]["err"], cols[x]["head"], L["free"][x],
                     (L["sides"][k] if k < len(L["sides"]) else "-")]
                    for k, x in enumerate(x_ord)])
    except Exception:
        pass

    if not check_upper_slope(cols, free_len=L["free"], label=u"A-A"):
        print(u"[상부경사+보] 사용자가 중단")
        return 0

    gap_between = 5000.0
    _sec_b = L["sec_of"](L["beam_x"][0]) if L["beam_x"] else L["sec_tall"]

    # ═════ 평면도 ═════
    plan_left_end = ox
    plan_ox = ox + x_off
    draw_plan_beam(ms, plan_ox, oy, L["aa_coords"], L["aa_spacings"],
                   L["bb_gap"], L["bb_coords"], L["bb_spacings"],
                   L["ls"], L["rs"], L["bw"], L["ys"],
                   L["left_sp"], L["right_sp"], L["left_gap"], L["right_gap"], L["bg"],
                   _sec_b, L["beam_half"], beam_gap_r=L["bgr"])
    draw_dims_plan(ms, plan_left_end, oy, L["left_gap"],
                   [c + x_off for c in L["aa_coords"]], L["aa_spacings"],
                   "x", total, L["ys"])
    draw_dims_plan(ms, plan_left_end, oy, L["bb_gap"], L["bb_coords"], L["bb_spacings"],
                   "y", L["ys"], L["ys"])
    draw_plan_markers_beam(ms, plan_left_end, oy, total, L["ys"])

    # ═════ A-A (경사 + 보) ═════
    outline_ox = plan_left_end + total + gap_between
    draw_upslope_beam_outline(ms, outline_ox, oy, total, L["h"], L["drop"], L["high"],
                              L["st"], L["ls"], L["bw"], L["bh"])
    draw_section_upslope(ms, outline_ox, oy, jack, cols, x_ord, L["sp_all"],
                         label="A-A", brace_sides=L["sides"], uhead_map=L["uhead_map"])
    # 치수는 B-B 기준 (지금 상부경사와 같음: 잭+P17+상부재+유헤드+형틀+슬래브 = 층고)
    draw_dims_section(ms, outline_ox, oy, L["left_gap"],
                      [c + x_off for c in L["aa_coords"]], L["aa_spacings"],
                      total, L["h_bb"], L["st"], L["sec_tall"],
                      gap_off=300, beam_gap=L["bg"])
    _x_first = x_ord[0]
    _c_first = [c for c in (L["left_c"] or L["beam_c"])]
    try:
        draw_section_ss_blocks(ms, outline_ox + x_off, oy, L["sec_of"](_x_first),
                               _c_first, (L["left_sp"] or [609]),
                               has_beam=bool(L["beam_x"]), sec_beam=_sec_b,
                               beam_left_x=(L["beam_c"][0] if L["beam_c"] else None),
                               beam_h=L["bh"], beam_gap=L["bg"],
                               beam_half=L["beam_half"], outline_ox=outline_ox,
                               height=L["beam_top"], ls=L["ls"], beam_w=L["bw"])
    except Exception as _e:
        print(u"[상부경사+보] 상세 블록 생략: {0}".format(_e))

    # ═════ B-B (슬래브 쪽 가장 높은 기둥, 균일) ═════
    sec_ox_bb = outline_ox + total + gap_between
    draw_section(ms, sec_ox_bb, oy, L["sec_tall"], L["bb_coords"], L["bb_spacings"], "B-B")
    draw_section_outline(ms, sec_ox_bb, oy, L["ys"], L["h_bb"], L["st"], "B-B")
    draw_dims_section(ms, sec_ox_bb, oy, L["bb_gap"], L["bb_coords"], L["bb_spacings"],
                      L["ys"], L["h_bb"], L["st"], L["sec_tall"])
    draw_section_ss_blocks(ms, sec_ox_bb, oy, L["sec_tall"], L["bb_coords"], L["bb_spacings"])

    generate_mgt_upslope(mgt_path, jack, cols, x_ord, L["sp_all"],
                         L["bb_coords"], L["bb_spacings"],
                         brace_sides=L["sides"], beam_xs=L["beam_x"],
                         load_data=(read_load_data(dan_idx) if dan_idx else None))
    print(u"[상부경사+보] 잭 {0} / 슬래브 P17 {1}~{2}개 / 보 하부 P17 {3}개".format(
        jack, min(cols[x]["n_p17"] for x in L["slab_x"]),
        max(cols[x]["n_p17"] for x in L["slab_x"]),
        (u"~".join(sorted(set(str(cols[x]["n_p17"]) for x in L["beam_x"])))
         if L["beam_x"] else u"-")))
    return total + gap_between + total + gap_between + L["ys"]


def draw_dongbari_upper_slope(ms, ox, oy, db, mgt_path, dan_idx=None):
'''

B_OLD = u'''    if db.get("has_beam"):
        try:
            messagebox.showwarning(
                u"도면 생성 건너뜀",
                u"상부 경사 + 보 있는 단면은 아직 지원하지 않습니다.\\n"
                u"보 없는 슬래브 단면으로만 사용해주세요.")
        except Exception:
            pass
        return 0
'''
B_NEW = u'''    if db.get("has_beam"):
        # 상부경사 + 보 (보는 경사와 직교, 보 하단 수평, 잭 전 구간 공통)
        return draw_dongbari_upper_slope_beam(ms, ox, oy, db, mgt_path, dan_idx=dan_idx)
'''

C_OLD = u'''def draw_section_upslope(ms, ox, oy, jack, cols, x_ord, h_spacings,
                         label="A-A", uhead="_uha", brace_from_right=False):
'''
C_NEW = u'''def draw_section_upslope(ms, ox, oy, jack, cols, x_ord, h_spacings,
                         label="A-A", uhead="_uha", brace_from_right=False,
                         brace_sides=None, uhead_map=None):
'''
D_OLD = u'''        insert_block(ms, "jjo", col_x, oy + c["jjo"])
        insert_block(ms, uhead, col_x, oy + c["head"])
'''
D_NEW = u'''        insert_block(ms, "jjo", col_x, oy + c["jjo"])
        insert_block(ms, (uhead_map or {}).get(x, uhead), col_x, oy + c["head"])
'''
E_OLD = u'''        for y in lv:
            insert_block(ms, get_h_block_name_section(sp), ox + float(x_ord[k]), oy + y)
'''
E_NEW = u'''        _hb = (get_h_block_name_section(sp) if int(round(sp)) in (305, 609, 914, 1219)
               else "_H{0}".format(int(round(sp))))      # 보 옆 gap 이 비표준일 때
        for y in lv:
            insert_block(ms, _hb, ox + float(x_ord[k]), oy + y)
'''
F_OLD = u'''        side = _side((n_spans - 1 - k) if brace_from_right else k)
        if not side:
            continue
        a = cols[x_ord[k]]; b = cols[x_ord[k + 1]]
'''
F_NEW = u'''        if brace_sides is not None:
            side = brace_sides[k] if k < len(brace_sides) else None
        else:
            side = _side((n_spans - 1 - k) if brace_from_right else k)
        if not side:
            continue
        a = cols[x_ord[k]]; b = cols[x_ord[k + 1]]
'''
G_OLD = u'''def generate_mgt_upslope(filepath, jack, cols, x_ord, aa_spacings,
                         bb_coords, bb_spacings, brace_from_right=False,
                         load_data=None):
'''
G_NEW = u'''def generate_mgt_upslope(filepath, jack, cols, x_ord, aa_spacings,
                         bb_coords, bb_spacings, brace_from_right=False,
                         load_data=None, brace_sides=None, beam_xs=None):
'''
H_OLD = u'''        side = _side((n_spans - 1 - k) if brace_from_right else k)
        if not side:
            continue
        a = cols[xs[k]]; b = cols[xs[k + 1]]
'''
H_NEW = u'''        if brace_sides is not None:
            side = brace_sides[k] if k < len(brace_sides) else None
        else:
            side = _side((n_spans - 1 - k) if brace_from_right else k)
        if not side:
            continue
        a = cols[xs[k]]; b = cols[xs[k + 1]]
'''
I_OLD = u'''        top_nodes = []
        for yi in range(ny):
            for xi in range(nx):
                _n = nd(xi, yi, cols[xs[xi]]["head"])
                if _n:
                    top_nodes.append(_n)
        try:
            lines += make_load_block(load_data, top_nodes, None,
                                     elem_ids=range(1, el_id))
        except TypeError:
            # 풍하중 패치 미적용 버전 호환
            lines += make_load_block(load_data, top_nodes, None)
'''
I_NEW = u'''        top_nodes = []
        beam_nodes = []        # 상부경사+보: 보 하부 기둥은 보 하중
        _bxs = set(round(float(v), 3) for v in (beam_xs or []))
        for yi in range(ny):
            for xi in range(nx):
                _n = nd(xi, yi, cols[xs[xi]]["head"])
                if _n:
                    if round(xs[xi], 3) in _bxs:
                        beam_nodes.append(_n)
                    else:
                        top_nodes.append(_n)
        try:
            lines += make_load_block(load_data, top_nodes, (beam_nodes or None),
                                     elem_ids=range(1, el_id))
        except TypeError:
            # 풍하중 패치 미적용 버전 호환
            lines += make_load_block(load_data, top_nodes, (beam_nodes or None))
'''

PATCHES = [
    (u"A 상부경사+보 배치/외곽/도면 함수", A_OLD, A_NEW),
    (u"B 보 있음 -> 상부경사+보로", B_OLD, B_NEW),
    (u"C 단면 함수 인자", C_OLD, C_NEW),
    (u"D 기둥별 유헤드", D_OLD, D_NEW),
    (u"E 비표준 gap 수평재", E_OLD, E_NEW),
    (u"F 단면 가새 방향", F_OLD, F_NEW),
    (u"G MGT 함수 인자", G_OLD, G_NEW),
    (u"H MGT 가새 방향", H_OLD, H_NEW),
    (u"I MGT 보 하중 절점", I_OLD, I_NEW),
]


def selftest():
    print(u"[자체테스트]")
    ok = True
    ns = {"BRACE_H": [609, 914, 1219]}
    src = A_NEW.split(u"def upslope_beam_layout(")[0]
    exec(compile(src, "<A>", "exec"), ns)
    f = ns["upslope_beam_brace_sides"]
    # 좌 4기둥(3칸) / gap / 보 2기둥(1칸) / gap / 우 3기둥(2칸)
    sp = [1219, 914, 609, 305, 609, 305, 609, 1219]
    got = f(4, 2, 3, sp)
    want = ["r", None, "l", None, "l", None, "r", None]
    if got != want:
        print(u"   X  가새 방향 {0} (기대 {1})".format(got, want)); ok = False
    else:
        print(u"   O  가새: 좌(보쪽부터 l) / gap 없음 / 보(l) / 우(보쪽부터 r)")
    try:
        compile(A_NEW + u"    pass\n", "<A_all>", "exec")
        print(u"   O  새 함수 문법")
    except SyntaxError as e:
        print(u"   X  새 함수 문법: {0}".format(e)); ok = False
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
        print(u"[중단] apply_upslope_beam_1_read.py 까지 먼저 적용하세요.")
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
    print(u"[완료] 상부경사 + 보 단면의 도면 / MGT 가 생성됩니다.")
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
