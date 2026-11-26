# -*- coding: utf-8 -*-
"""
apply_slab_lr_thickness.py
[좌우 슬래브 두께] 보 양옆 슬래브 두께가 다른 단면 (상단 같음, 하단만 100 이내로 다름) (패치 61)

대상 : integrated.py (같은 폴더)
선행 : apply_joist_spacing_input.py (패치 60)

[사용자 확정]
  1. 슬래브 상단은 같고 하단만 다르다.
  2. 엑셀 / MGT 는 두꺼운 쪽 두께로 양쪽 다.
  3. B-B 는 두꺼운 쪽.

[바뀌는 것]
  입력  탭3 3행 끝(14열) [슬래브 좌/우] 칸. 예 "150/250". 비우면 지금과 같음 (탭1 슬래브 한 값).
        탭1 슬래브 = 두꺼운 쪽 (엑셀 / MGT / B-B 가 이 값을 쓴다 - 코드 그대로).
  읽기  단면읽기: 슬래브 하단선이 보 양쪽에서 다른 높이(100 이내)면 좌 / 우 두께를 따로 읽어
        탭1 슬래브 = 두꺼운 쪽, [슬래브 좌/우] = "좌/우". (예전엔 두꺼운 쪽 하단선을 보로 봐서
        '보 없음' 으로 잘못 읽었다)
  도면  일반 보 단면 A-A 만: 좌 / 우 슬래브 하단선 · 형틀선(12/62/187) · 슬래브 장선을 각자 높이에,
        얇은 쪽 수직재는 같은 잭으로 다시 맞춘 구성(P17 / 상부재 / 유헤드), 보 거푸집 유로폼은
        좌 / 우 각자 높이에서 사각으로 자른다 (경사가 아니라 계단 차이). 플랫타이는 두꺼운 쪽 기준.
        치수 / 상세표시(ss) 는 왼쪽 슬래브 기준.
  그 외 케이스(데크 / 경사 / 상부경사 / 계단실) 는 [슬래브 좌/우] 를 쓰지 않고 탭1 한 값 (콘솔 안내).
  [슬래브 좌/우] 가 비어 있거나 좌=우면 도면 / MGT / 엑셀 모두 지금과 같다.

안전 : 자체테스트 -> 앵커 전수 확인(각 1곳) -> 자동 백업 -> 치환 ->
       py_compile -> 실패 시 원복
사용 : python apply_slab_lr_thickness.py   (또는 더블클릭)
"""
import os
import re
import sys
import shutil
import datetime
import py_compile

TARGET = "integrated.py"
GUARD = "def slab_lr_parse("
NEED = "def joist_sp_apply("
ENCODINGS = ("utf-8", "cp949")

# ── A: 설정값 + 입력 해석 (build_section_geometry_lines 앞) ──
A_OLD = u'''def build_section_geometry_lines(line_pairs, tol=1.0):
'''
A_NEW = u'''SLAB_LR_MAX       = 100.0   # 좌우 슬래브 두께 차이로 인정하는 최대값 (넘으면 다른 선으로 본다)
SLAB_LR_MIN_RATIO = 0.15    # 반대쪽 슬래브 하단선 최소 길이 (슬래브 상단선 대비)


def slab_lr_parse(db, quiet=False):
    """
    탭3 [슬래브 좌/우] ("150/250", "150,250", "150 250") -> (좌, 우) 또는 None (비었거나 잘못됨).
    quiet=True 면 안내를 찍지 않는다 (탭3 상태 판정처럼 자주 부르는 곳).
    """
    raw = str(db.get("st_lr") or "").strip()
    if not raw:
        return None
    parts = [p for p in re.split(r"[/,\\s]+", raw) if p]
    try:
        if len(parts) != 2:
            raise ValueError
        a = float(parts[0]); b = float(parts[1])
        if not (0 < a <= SECTION_ST_MAX and 0 < b <= SECTION_ST_MAX):
            raise ValueError
    except Exception:
        if quiet:
            return None
        print(u"[좌우 슬래브] '{0}' 을 읽지 못했습니다 (예: 150/250). 탭1 슬래브 한 값으로 그립니다.".format(raw))
        return None
    if abs(a - b) > SLAB_LR_MAX + 0.5 and not quiet:
        print(u"[좌우 슬래브] 좌 {0:g} / 우 {1:g} - 차이가 {2:g} 를 넘습니다. 그대로 그리지만 확인하세요.".format(
            a, b, SLAB_LR_MAX))
    return (a, b)


def calc_section_triple(h, st, beam_h, st2, jack_user=None):
    """
    calc_section_pair 와 같은 잭 탐색 순서로, 슬래브(st) / 보 하부 / 반대쪽 슬래브(st2) 세 곳이
    함께 쓸 수 있는 잭을 찾는다. 반환 (sec_slab, sec_beam, sec_slab2) 또는 None.
    """
    if jack_user is not None:
        jacks = [int(jack_user)]
    else:
        jacks = (list(range(300, 351, 10)) + list(range(190, 300, 10)) + list(range(350, 401, 10))
                 + list(range(300, 351)) + list(range(190, 300)) + list(range(350, 401)))
    for jack in jacks:
        s1 = calc_section(h, st, jack_fixed=jack)
        if not s1:
            continue
        s2 = calc_section(h - beam_h, 84, jack_fixed=jack)
        if not s2:
            continue
        s3 = calc_section(h, st2, jack_fixed=jack)
        if s3:
            return s1, s2, s3
    return None


def build_section_geometry_lines(line_pairs, tol=1.0):
'''

# ── B: 단면읽기 - 반대쪽 슬래브 하단선 ──
B_OLD = u'''    below = [s for s in M if s[2] < sb_y - tol]
'''
B_NEW = u'''    # 좌우 슬래브 두께가 다른 단면 (상단 같음, 하단만 SLAB_LR_MAX 이내로 다름):
    # 슬래브 하단 바로 아래(SLAB_LR_MAX 안)에 sb 와 X 가 겹치지 않는 긴 수평선 = 반대쪽 슬래브 하단.
    # (예전엔 이 선을 보 하단으로 보고 구간 밖으로 밀어내 '보 없음' 으로 읽었다)
    st_l = st_r = None; _sb2 = None
    for s in sorted(M, key=lambda s: -s[2]):
        if not (sb_y - SLAB_LR_MAX - tol <= s[2] < sb_y - tol):
            continue
        if any(s[0] < b[1] - tol and s[1] > b[0] + tol for b in sb):
            continue
        if (s[1] - s[0]) < SLAB_LR_MIN_RATIO * span:
            continue
        if not (s[0] <= tx0 + 0.05 * span or s[1] >= tx1 - 0.05 * span):
            continue                     # 단면 끝까지 가는 선만 (보 하단과 구별)
        _sb2 = s
        break
    if _sb2 is not None:
        _t2 = top_y - _sb2[2]
        if _sb2[0] > min(b[0] for b in sb):
            st_l, st_r = st, _t2
        else:
            st_l, st_r = _t2, st
        sb = sb + [_sb2]
        st = max(st_l, st_r)
    below = [s for s in M if s[2] < sb_y - tol and s is not _sb2]
'''

C_OLD = u'''    ys = [floor_y] + sorted(set([b[2] for b in inner])) + [sb_y, top_y]
'''
C_NEW = u'''    ys = [floor_y] + sorted(set([b[2] for b in inner])) + [sb_y, top_y]
    if _sb2 is not None:
        ys = sorted(set(ys + [_sb2[2]]))
        note.append(u"슬래브 좌 {0:.0f} / 우 {1:.0f} (엑셀 / MGT / B-B 는 두꺼운 쪽 {2:.0f})".format(
            st_l, st_r, st))
'''

D_OLD = u'''                "h": h, "st": st, "xs": xs, "ys": ys, "n_x": 4, "n_y": len(ys),
'''
D_NEW = u'''                "h": h, "st": st, "xs": xs, "ys": ys, "n_x": 4, "n_y": len(ys),
                "st_l": st_l, "st_r": st_r,
'''

# ── E: 보 거푸집 - 계단 차이(step) 면 경사 사다리꼴이 아니라 좌우 각자 사각 ──
E_OLD = u'''def draw_beam_form_detail(ms, xl, xr, yb, ytl, ytr=None):
'''
E_NEW = u'''def draw_beam_form_detail(ms, xl, xr, yb, ytl, ytr=None, step=False):
    # step=True: 좌 / 우 슬래브 두께가 달라 하단 높이가 계단식으로 다름 (경사 아님)
'''
F_OLD = u'''    k_sl = (ytr - ytl) / (xr - xl) if (xr - xl) > 1e-6 else 0.0
'''
F_NEW = u'''    k_sl = 0.0 if step else ((ytr - ytl) / (xr - xl) if (xr - xl) > 1e-6 else 0.0)
'''

# ── G: 단면 외곽 - 좌 / 우 두께 ──
G_OLD = u'''is_deck=False,no_rect=False,joist=None):
'''
G_NEW = u'''is_deck=False,no_rect=False,joist=None,st_l=None,st_r=None):
    # st_l / st_r: 보 좌 / 우 슬래브 두께가 다를 때 (상단 같음). None 이면 slab_t.
'''
H_OLD = u'''    if has_beam:
        bx1=ox+beam_x; bx2=ox+beam_x+beam_w
        by_top=oy+height-slab_t; by_bot=oy+height-beam_h
        draw_line(ms,bx1,by_top,bx1,by_bot); draw_line(ms,bx1,by_bot,bx2,by_bot); draw_line(ms,bx2,by_bot,bx2,by_top)
        if BEAM_FORM_DETAIL and (BEAM_FORM_DECK or not is_deck):
            draw_beam_form_detail(ms, bx1, bx2, by_bot, by_top)
        draw_line(ms,ox,oy+height-slab_t,ox+beam_x,oy+height-slab_t)
        draw_line(ms,ox+beam_x+beam_w,oy+height-slab_t,ox+length,oy+height-slab_t)
        left_x2=ox+beam_x-63.5; right_x1=ox+beam_x+beam_w+63.5
        # 데크 모드: 보만 받침(슬래브 미지지)이므로 슬래브구간 옵셋 라인(형틀 겹층 표시)은 그리지 않음
        if not is_deck:
            for offset in [slab_t+12,slab_t+62,slab_t+187]:
                y=oy+height-offset; draw_line(ms,ox,y,left_x2,y); draw_line(ms,right_x1,y,ox+length,y)
        if (label=="A-A" if joist is None else joist) and not is_deck:
            js_y=oy+height-slab_t-62
            for x1,x2 in [(ox,left_x2),(right_x1,ox+length)]:
'''
H_NEW = u'''    if has_beam:
        _stl = slab_t if st_l is None else float(st_l)
        _str = slab_t if st_r is None else float(st_r)
        bx1=ox+beam_x; bx2=ox+beam_x+beam_w
        by_top=oy+height-_stl; by_bot=oy+height-beam_h
        by_top_r=oy+height-_str
        draw_line(ms,bx1,by_top,bx1,by_bot); draw_line(ms,bx1,by_bot,bx2,by_bot); draw_line(ms,bx2,by_bot,bx2,by_top_r)
        if BEAM_FORM_DETAIL and (BEAM_FORM_DECK or not is_deck):
            if abs(by_top_r - by_top) < 1e-6:
                draw_beam_form_detail(ms, bx1, bx2, by_bot, by_top)
            else:
                draw_beam_form_detail(ms, bx1, bx2, by_bot, by_top, by_top_r, step=True)
        draw_line(ms,ox,oy+height-_stl,ox+beam_x,oy+height-_stl)
        draw_line(ms,ox+beam_x+beam_w,oy+height-_str,ox+length,oy+height-_str)
        left_x2=ox+beam_x-63.5; right_x1=ox+beam_x+beam_w+63.5
        # 데크 모드: 보만 받침(슬래브 미지지)이므로 슬래브구간 옵셋 라인(형틀 겹층 표시)은 그리지 않음
        if not is_deck:
            for offset, offset_r in zip([_stl+12,_stl+62,_stl+187], [_str+12,_str+62,_str+187]):
                y=oy+height-offset; y_r=oy+height-offset_r
                draw_line(ms,ox,y,left_x2,y); draw_line(ms,right_x1,y_r,ox+length,y_r)
        if (label=="A-A" if joist is None else joist) and not is_deck:
            for x1,x2,js_y in [(ox,left_x2,oy+height-_stl-62),(right_x1,ox+length,oy+height-_str-62)]:
'''

# ── I: 일반 보 A-A - 좌 / 우 수직재 구성 ──
I_OLD = u'''        plan_ox    = ox + ls + beam_w/2.0
'''
I_NEW = u'''        # 좌우 슬래브 두께가 다르면 A-A 는 각자 두께로 (상단 같음, 잭 공통).
        # 엑셀 / MGT / B-B 는 탭1 슬래브(두꺼운 쪽) 그대로 - sec_slab.
        _st_l = st; _st_r = st; sec_slab_l = sec_slab; sec_slab_r = sec_slab
        _lr = None if is_deck else slab_lr_parse(db)
        if _lr is not None and abs(_lr[0] - _lr[1]) > 0.5:
            _st_l, _st_r = _lr
            if abs(max(_lr) - st) > 0.5:
                print(u"[좌우 슬래브] 탭1 슬래브 {0:g} 가 두꺼운 쪽 {1:g} 과 다릅니다. "
                      u"엑셀 / MGT / B-B 는 탭1 값을 씁니다.".format(st, max(_lr)))
            _thin = _st_l if abs(_st_l - st) >= 0.5 else _st_r
            _tri = None
            if sec_beam:
                _tri = calc_section_triple(h, st, beam_h, _thin, jack_user=_jack_user)
            if _tri is not None:
                if _tri[0]["jack"] != sec_slab["jack"]:
                    print(u"[좌우 슬래브] 세 곳(좌 / 보 / 우) 공통 잭 {0} (한 두께일 때 {1}).".format(
                        _tri[0]["jack"], sec_slab["jack"]))
                sec_slab, sec_beam, _sec_thin = _tri
            else:
                print(u"[좌우 슬래브] 슬래브 {0:g} 쪽은 공통 잭 조합이 없어 {1:g} 구성으로 그립니다.".format(
                    _thin, st))
                _sec_thin = sec_slab
            _sides = [(sec_slab if abs(_s - st) < 0.5 else _sec_thin) for _s in (_st_l, _st_r)]
            sec_slab_l, sec_slab_r = _sides
            print(u"[좌우 슬래브] 좌 {0:g} / 우 {1:g} - A-A 는 각자 두께, 엑셀 / MGT / B-B 는 {2:g}. "
                  u"P17 좌 {3} / 우 {4}, 유헤드 좌 {5:g} / 우 {6:g}".format(
                      _st_l, _st_r, st, sec_slab_l["n_p17"], sec_slab_r["n_p17"],
                      sec_slab_l["top"], sec_slab_r["top"]))
        plan_ox    = ox + ls + beam_w/2.0
'''
J_OLD = u'''            draw_section(ms,sec_ox,oy,sec_slab,left_coords,left_sp,"A-A",brace_start="left")
'''
J_NEW = u'''            draw_section(ms,sec_ox,oy,sec_slab_l,left_coords,left_sp,"A-A",brace_start="left")
'''
K_OLD = u'''            draw_section(ms,sec_ox,oy,sec_slab,right_coords,right_sp,"A-A",brace_start="right")
'''
K_NEW = u'''            draw_section(ms,sec_ox,oy,sec_slab_r,right_coords,right_sp,"A-A",brace_start="right")
'''
L_OLD = u'''        draw_section_outline(ms,outline_ox,oy,plan_total,h,st,"A-A",has_beam=True,beam_x=ls,beam_w=beam_w,beam_h=beam_h,is_deck=is_deck)
'''
L_NEW = u'''        draw_section_outline(ms,outline_ox,oy,plan_total,h,st,"A-A",has_beam=True,beam_x=ls,beam_w=beam_w,beam_h=beam_h,is_deck=is_deck,
                             st_l=_st_l,st_r=_st_r)
'''
M_OLD = u'''        _dim_st_aa = beam_h if is_deck else st
        _dim_sec_aa = sec_beam if (is_deck and sec_beam) else sec_slab
'''
M_NEW = u'''        _dim_st_aa = beam_h if is_deck else _st_l
        _dim_sec_aa = sec_beam if (is_deck and sec_beam) else sec_slab_l
'''
N_OLD = u'''            draw_section_ss_blocks(ms,sec_ox,oy,sec_slab,left_coords,left_sp,
'''
N_NEW = u'''            draw_section_ss_blocks(ms,sec_ox,oy,sec_slab_l,left_coords,left_sp,
'''

# ── O: 다른 케이스는 안내만 ──
O_OLD = u'''    joist_sp_apply(db)          # 탭3 장선 간격 (슬래브 / 보 하부)
'''
O_NEW = u'''    joist_sp_apply(db)          # 탭3 장선 간격 (슬래브 / 보 하부)
    _lr0 = slab_lr_parse(db)
    if _lr0 is not None and abs(_lr0[0] - _lr0[1]) > 0.5 and section_case(db) != "beam":
        print(u"[좌우 슬래브] {0}번 '{1}' 단면은 아직 좌 / 우 두께를 따로 그리지 않습니다 - "
              u"탭1 슬래브 {2} 한 값으로 그립니다.".format(
                  dan_idx or u"?", SECTION_CASE_NAME.get(section_case(db), u"?"), db.get("st")))
'''

# ── P~T: 입력칸 / 단면읽기 / db ──
P_OLD = u'''    joist_vars = [None] * total_qty     # 단면별 (슬래브 장선, 보 하부 장선) StringVar
'''
P_NEW = u'''    joist_vars = [None] * total_qty     # 단면별 (슬래브 장선, 보 하부 장선) StringVar
    stlr_vars = [None] * total_qty      # 단면별 [슬래브 좌/우] StringVar
'''
Q_OLD = u'''        _sec_click = _make_read_section(ls_v, rs_v, bw_v, bh_v, has_v,
'''
Q_NEW = u'''        _stlr_v = tk.StringVar(value=u"")       # 좌 / 우 슬래브 두께 (다를 때만, 예 150/250)
        stlr_vars[i] = _stlr_v
        _sec_click = _make_read_section(ls_v, rs_v, bw_v, bh_v, has_v,
'''
R_OLD = u'''                                        slope_profiles[i])
'''
R_NEW = u'''                                        slope_profiles[i], _stlr=_stlr_v)
'''
S_OLD = u'''                               _t1_bo2, _t1_h, _slopebox=None):
'''
S_NEW = u'''                               _t1_bo2, _t1_h, _slopebox=None, _stlr=None):
'''
T_OLD = u'''                _t1_slab.set("{0:.0f}".format(geo["st"]))
'''
T_NEW = u'''                _t1_slab.set("{0:.0f}".format(geo["st"]))
                if _stlr is not None:
                    if (geo.get("st_l") is not None and geo.get("st_r") is not None
                            and abs(geo["st_l"] - geo["st_r"]) > 0.5):
                        _stlr.set(u"{0:.0f}/{1:.0f}".format(geo["st_l"], geo["st_r"]))
                    else:
                        _stlr.set(u"")
'''
U_OLD = u'''        dark_entry(tab3, textvariable=_jsv[1], width=7).grid(row=_r3, column=13, padx=3, pady=2)
'''
U_NEW = u'''        dark_entry(tab3, textvariable=_jsv[1], width=7).grid(row=_r3, column=13, padx=3, pady=2)
        # ── 좌 / 우 슬래브 두께 (다를 때만, 예 150/250). 비우면 탭1 슬래브 한 값 ──
        dark_label(tab3, text=u"슬래브 좌/우").grid(row=_rh3, column=14, padx=3, pady=2)
        dark_entry(tab3, textvariable=stlr_vars[i], width=9).grid(row=_r3, column=14, padx=3, pady=2)
'''
V_OLD = u'''                "js_beam":(joist_vars[i][1].get().strip() if joist_vars[i] else "")}
'''
V_NEW = u'''                "js_beam":(joist_vars[i][1].get().strip() if joist_vars[i] else ""),
                "st_lr":(stlr_vars[i].get().strip() if stlr_vars[i] else "")}
'''

# ── W: 탭3 상태 판정도 공통 잭으로 ──
W_OLD = u'''                _s1, _s2 = calc_section_pair(_h2, st, _bh5, jack_user=jack_user)
                if _s1 is None or _s2 is None:
                    return "bad", u"잭/유헤드 계산 불가 (슬래브+보 동시)"
                _tops = [_s1["top"], _s2["top"]]
'''
W_NEW = u'''                _s1, _s2 = calc_section_pair(_h2, st, _bh5, jack_user=jack_user)
                _lrs = slab_lr_parse({"st_lr": (stlr_vars[i].get() if stlr_vars[i] else u"")},
                                     quiet=True)
                _s3 = None
                if _lrs is not None and abs(_lrs[0] - _lrs[1]) > 0.5:
                    _thin_s = _lrs[0] if abs(_lrs[0] - st) >= 0.5 else _lrs[1]
                    _t3 = calc_section_triple(_h2, st, _bh5, _thin_s, jack_user=jack_user)
                    if _t3 is None:
                        return "bad", u"잭/유헤드 계산 불가 (좌/우 슬래브 + 보 동시)"
                    _s1, _s2, _s3 = _t3
                if _s1 is None or _s2 is None:
                    return "bad", u"잭/유헤드 계산 불가 (슬래브+보 동시)"
                _tops = [_s1["top"], _s2["top"]] + ([_s3["top"]] if _s3 else [])
'''

PATCHES = [
    (u"A 설정값 / 입력 해석 / 공통 잭", A_OLD, A_NEW),
    (u"B 읽기 반대쪽 슬래브", B_OLD, B_NEW),
    (u"C 읽기 ys / 안내", C_OLD, C_NEW),
    (u"D 읽기 반환", D_OLD, D_NEW),
    (u"E 거푸집 step 인자", E_OLD, E_NEW),
    (u"F 거푸집 step 기울기", F_OLD, F_NEW),
    (u"G 외곽 인자", G_OLD, G_NEW),
    (u"H 외곽 좌우 두께", H_OLD, H_NEW),
    (u"I 좌우 수직재 구성", I_OLD, I_NEW),
    (u"J 좌 슬래브 수직재", J_OLD, J_NEW),
    (u"K 우 슬래브 수직재", K_OLD, K_NEW),
    (u"L A-A 외곽 호출", L_OLD, L_NEW),
    (u"M A-A 치수", M_OLD, M_NEW),
    (u"N A-A 상세표시", N_OLD, N_NEW),
    (u"O 다른 케이스 안내", O_OLD, O_NEW),
    (u"P 입력 변수", P_OLD, P_NEW),
    (u"Q 단면읽기 변수", Q_OLD, Q_NEW),
    (u"R 단면읽기 호출", R_OLD, R_NEW),
    (u"S 단면읽기 인자", S_OLD, S_NEW),
    (u"T 단면읽기 기입", T_OLD, T_NEW),
    (u"U 탭3 입력칸", U_OLD, U_NEW),
    (u"V 입력값 -> db", V_OLD, V_NEW),
    (u"W 탭3 상태 공통 잭", W_OLD, W_NEW),
]

# 시험용 단면: 좌 150 / 우 250, 슬래브 상단 4000, 보 3000~3500 하단 3200, 바닥 0
_TEST_LINES = [((0, 0), (6500, 0)), ((0, 0), (0, 4000)), ((6500, 0), (6500, 4000)),
               ((0, 4000), (6500, 4000)), ((0, 3850), (3000, 3850)), ((3000, 3850), (3000, 3200)),
               ((3000, 3200), (3500, 3200)), ((3500, 3200), (3500, 3750)),
               ((3500, 3750), (6500, 3750))]


def selftest(src):
    print(u"[자체테스트]")
    ok = True
    # 1) 패치 적용본 전체 문법 (조각이 들어갈 자리 그대로)
    out = src
    for name, old, new in PATCHES:
        if out.count(old) != 1:
            print(u"   X  {0} 앵커 {1}회".format(name, out.count(old)))
            print(u"\n   => 실패")
            return False
        out = out.replace(old, new, 1)
    try:
        compile(out, TARGET, "exec")
        print(u"   O  패치 적용본 문법 ({0}곳)".format(len(PATCHES)))
    except SyntaxError as e:
        print(u"   X  패치 적용본 문법: {0}".format(e))
        print(u"\n   => 실패")
        return False
    # 2) 단면읽기: 함수만 꺼내 시험
    ns = {"re": re}
    for line in out.splitlines():
        if re.match(r"^(SECTION_(FULL_RATIO|ST_MAX|FLOOR_GAP)|SLAB_LR_\w+)\s*=", line):
            exec(line.split("#")[0], ns)
    for nm in ("def slab_lr_parse(", "def build_section_geometry_lines("):
        a = out.index(nm)
        b = out.index(u"\n\n\n", a)
        exec(out[a:b], ns)
    g = ns["build_section_geometry_lines"](_TEST_LINES)
    if (not g or not g.get("has_beam") or abs(g["beam_h"] - 800) > 0.5 or abs(g["st"] - 250) > 0.5
            or abs(g["st_l"] - 150) > 0.5 or abs(g["st_r"] - 250) > 0.5
            or abs(g["ls"] - 3000) > 0.5 or abs(g["rs"] - 3000) > 0.5):
        print(u"   X  단면읽기 좌150/우250 -> {0}".format(
            dict((k, g.get(k)) for k in ("has_beam", "ls", "rs", "beam_h", "st", "st_l", "st_r")) if g else g))
        ok = False
    else:
        print(u"   O  단면읽기 좌150/우250: 보 있음, 보높이 800, LS/RS 3000, 슬래브 250 (좌150/우250)")
    flat = [l for l in _TEST_LINES if l != ((3500, 3750), (6500, 3750))] + [((3500, 3850), (6500, 3850)),
                                                                              ((3500, 3850), (3500, 3200))]
    flat = [l for l in flat if l != ((3500, 3200), (3500, 3750))]
    g2 = ns["build_section_geometry_lines"](flat)
    if not g2 or g2.get("st_l") is not None or abs(g2["st"] - 150) > 0.5 or not g2.get("has_beam"):
        print(u"   X  같은 두께 단면 -> {0}".format(g2)); ok = False
    else:
        print(u"   O  같은 두께 단면은 지금과 같음 (st_l 없음, 슬래브 150)")
    p = ns["slab_lr_parse"]
    for raw, want in ((u"", None), (u"150/250", (150.0, 250.0)), (u"150, 200", (150.0, 200.0)),
                      (u"150 180", (150.0, 180.0)), (u"abc", None), (u"150", None)):
        if p({"st_lr": raw}) != want:
            print(u"   X  입력 '{0}' -> {1}".format(raw, p({"st_lr": raw}))); ok = False
    if ok:
        print(u"   O  [슬래브 좌/우] 입력 해석 6건")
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
    print(u"[대상] {0} ({1}, {2:,} chars)".format(TARGET, enc, len(src)))
    if GUARD in src:
        print(u"[건너뜀] 이미 적용되어 있습니다.")
        return 0
    if NEED not in src:
        print(u"[중단] apply_joist_spacing_input.py (패치 60) 까지 먼저 적용하세요.")
        return 1
    for name, old, _new in PATCHES:
        c = src.count(old)
        if c != 1:
            print(u"[중단] '{0}' 앵커가 {1}번 발견됨 (1이어야 함).".format(name, c))
            return 1
    print(u"[확인] 앵커 {0}곳 모두 1회 발견\n".format(len(PATCHES)))
    if not selftest(src):
        print(u"\n[중단] 자체테스트 실패 - 파일을 건드리지 않았습니다.")
        return 1
    print("")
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
    print(u"[완료] 탭3 [슬래브 좌/우] (예 150/250) - 일반 보 A-A 를 좌 / 우 두께로 그립니다.")
    print(u"       엑셀 / MGT / B-B 는 탭1 슬래브(두꺼운 쪽).")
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
