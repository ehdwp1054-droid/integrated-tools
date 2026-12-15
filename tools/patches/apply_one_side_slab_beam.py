# -*- coding: utf-8 -*-
r"""
apply_one_side_slab_beam.py
[보] 한쪽에만 슬래브가 있는 보 (패치 71)

대상 : integrated.py (같은 폴더)
선행 : apply_excel_bracket_path.py (패치 70)

[바뀌는 것]
  1. 탭3 [슬래브유무 좌/우] 체크 2개 (기본 둘 다 켬). 끄면 그쪽 LS / RS = 0.
  2. LS 또는 RS = 0 인 보: 그쪽은 수직재 없음 - 보 하부 수직재에서 배치가 끝난다
     (gap 열 / 슬래브 간격 / 수평재 연결 없음). 평면 / A-A / MGT 같은 기준.
  3. 슬래브 없는 쪽 보 거푸집(유로폼)은 보 전체 높이 (슬래브 상단까지).
     A-A 수직 치수 / 층고선은 슬래브 있는 쪽.
  4. B-B 는 슬래브 쪽 수직재 중 바닥이 가장 낮은 곳(동바리 최고 지점, 하부경사)에서 자르고,
     평면 B-B 선도 같은 X 로 옮긴다. 평탄이면 슬래브 쪽 끝에서 800 안쪽.
  5. [단면읽기]: 체크를 끈 쪽 끝 보를 구간 안 보로 읽는다 (예전 방식 / 자동 판별 모두).
  6. 상부경사+보는 아직 지원 안 함 (안내 문구). 데크 / 계단실+보는 그대로.
  LS / RS 가 0 이 아닌 기존 입력은 결과 불변 (예전엔 배치 실패로 None 이던 입력만 달라짐).

안전 : 자체테스트 -> 앵커 전수 확인(각 1곳) -> 자동 백업 -> 치환 ->
       py_compile -> 실패 시 원복
사용 : python apply_one_side_slab_beam.py   (또는 더블클릭)
"""
import os
import sys
import ast
import shutil
import datetime
import py_compile

TARGET = "integrated.py"
GUARD = "def slab_side_flags("
NEED = "def excel_work_copy("
ENCODINGS = ("utf-8", "cp949")

PATCHES = []


def P(name, a, b):
    PATCHES.append((name, a, b))


P(u"A1 배치 한쪽 없음", u"""    left_result  = calc_spacing_one_dir(left_length,  max_hl)
    right_result = calc_spacing_one_dir(right_length, max_hl)
    if left_result is None or right_result is None: return None,None,None,None,None,None,half
""",u"""    # 한쪽 슬래브 없음 (패치 71): LS / RS = 0 -> 그쪽은 보 하부 수직재에서 끝
    #   (gap 열 / 슬래브 간격 없음, 끝 여유 = 보 옆면 ~ 보 하부 바깥 수직재)
    _no_l = float(ls) <= 0.5; _no_r = float(rs) <= 0.5
    if _no_l and _no_r: return None,None,None,None,None,None,half
    _edge = max(beam_w / 2.0 - half, 0.0)
    left_result  = (_edge, []) if _no_l else calc_spacing_one_dir(left_length,  max_hl)
    right_result = (_edge, []) if _no_r else calc_spacing_one_dir(right_length, max_hl)
    if left_result is None or right_result is None: return None,None,None,None,None,None,half
""")
P(u"A2 3종 혼용", u"""    _alt_l = calc_spacing_one_dir(left_length,  max_hl, prefer_variety=True)
    _alt_r = calc_spacing_one_dir(right_length, max_hl, prefer_variety=True)
""",u"""    _alt_l = None if _no_l else calc_spacing_one_dir(left_length,  max_hl, prefer_variety=True)
    _alt_r = None if _no_r else calc_spacing_one_dir(right_length, max_hl, prefer_variety=True)
""")
P(u"A3 X간격 지정", u"""            _u = sp_user[_k]
            if not _u:
                continue
""",u"""            _u = sp_user[_k]
            if not _u or (_no_l if _k == 0 else _no_r):
                continue
""")
P(u"A4 위치", u"""    left_positions = []
    pos = first_slab_left; left_positions.append(pos)
    for sp in left_spacings: pos -= sp; left_positions.insert(0, pos)
    right_sp_place = list(right_spacings)
    right_positions = []
    pos = first_slab_right; right_positions.append(pos)
    for sp in right_sp_place: pos += sp; right_positions.append(pos)
""",u"""    left_positions = []
    if not _no_l:
        pos = first_slab_left; left_positions.append(pos)
        for sp in left_spacings: pos -= sp; left_positions.insert(0, pos)
    right_sp_place = list(right_spacings)
    right_positions = []
    if not _no_r:
        pos = first_slab_right; right_positions.append(pos)
        for sp in right_sp_place: pos += sp; right_positions.append(pos)
""")
P(u"A5 간격", u"""    beam_inner_sp = [beam_gap_l] + [609] * n_span + [beam_gap_r]
""",u"""    beam_inner_sp = ([] if _no_l else [beam_gap_l]) + [609] * n_span + ([] if _no_r else [beam_gap_r])
""")
P(u"B1 draw_section 빈 그룹", u"""def draw_section(ms,ox,oy,sec,h_coords,h_spacings,label="",brace_start="l",is_beam=False,force_uha=False,brace_all=False,brace_map=None,no_cap_coords=None,narrow_exception=False):
    ox,oy=float(ox),float(oy)
""",u"""def draw_section(ms,ox,oy,sec,h_coords,h_spacings,label="",brace_start="l",is_beam=False,force_uha=False,brace_all=False,brace_map=None,no_cap_coords=None,narrow_exception=False):
    ox,oy=float(ox),float(oy)
    if not h_coords:
        return                   # 한쪽 슬래브 없음 (패치 71): 그 쪽 수직재 없음
""")
P(u"B2 보-슬래브 연결 한쪽", u"""    _put(gap_int,   last_left_x)   # 좌측 gap
    _put(gap_int_r, half)          # 우측 gap
""",u"""    # 한쪽 슬래브 없음 (패치 71): 그 쪽은 last_left_x / first_right_x = None -> 연결 없음
    if last_left_x is not None:
        _put(gap_int,   last_left_x)   # 좌측 gap
    if first_right_x is not None:
        _put(gap_int_r, half)          # 우측 gap
""")
P(u"B3 평면 gap 블록", u"""        insert_block(ms,_block_h,plan_ox+first_left,oy+y)
        n_vert = get_beam_vert_count(beam_w)
        inner_verts = [-beam_half + k*609.0 for k in range(n_vert)]
        for bx in inner_verts: insert_block(ms,"_v",plan_ox+bx,oy+y)
        for k in range(n_vert-1):
            mid_x = -beam_half + k*609.0
            insert_block(ms,"_H06_h",plan_ox+mid_x,oy+y)
        insert_block(ms,_block_h_r,plan_ox+(first_right-beam_gap_r),oy+y)
""",u"""        if float(ls) > 0.5:          # 한쪽 슬래브 없음 (패치 71): gap 수평재도 없음
            insert_block(ms,_block_h,plan_ox+first_left,oy+y)
        n_vert = get_beam_vert_count(beam_w)
        inner_verts = [-beam_half + k*609.0 for k in range(n_vert)]
        for bx in inner_verts: insert_block(ms,"_v",plan_ox+bx,oy+y)
        for k in range(n_vert-1):
            mid_x = -beam_half + k*609.0
            insert_block(ms,"_H06_h",plan_ox+mid_x,oy+y)
        if float(rs) > 0.5:
            insert_block(ms,_block_h_r,plan_ox+(first_right-beam_gap_r),oy+y)
""")
P(u"B4 외곽 슬래브선 한쪽", u"""        draw_line(ms,ox,oy+height-_stl,ox+beam_x,oy+height-_stl)
        draw_line(ms,ox+beam_x+beam_w,oy+height-_str,ox+length,oy+height-_str)
        left_x2=ox+beam_x-63.5; right_x1=ox+beam_x+beam_w+63.5
        # 데크 모드: 보만 받침(슬래브 미지지)이므로 슬래브구간 옵셋 라인(형틀 겹층 표시)은 그리지 않음
        if not is_deck:
            for offset, offset_r in zip([_stl+12,_stl+62,_stl+187], [_str+12,_str+62,_str+187]):
                y=oy+height-offset; y_r=oy+height-offset_r
                draw_line(ms,ox,y,left_x2,y); draw_line(ms,right_x1,y_r,ox+length,y_r)
        if (label=="A-A" if joist is None else joist) and not is_deck:
            for x1,x2,js_y in [(ox,left_x2,oy+height-_stl-62),(right_x1,ox+length,oy+height-_str-62)]:
""",u"""        # 한쪽 슬래브 없음 (패치 71): 그 쪽 슬래브선 / 형틀선 / 장선 없음
        _has_l = float(beam_x) > 0.5
        _has_r = float(length) - float(beam_x) - float(beam_w) > 0.5
        if _has_l:
            draw_line(ms,ox,oy+height-_stl,ox+beam_x,oy+height-_stl)
        if _has_r:
            draw_line(ms,ox+beam_x+beam_w,oy+height-_str,ox+length,oy+height-_str)
        left_x2=ox+beam_x-63.5; right_x1=ox+beam_x+beam_w+63.5
        # 데크 모드: 보만 받침(슬래브 미지지)이므로 슬래브구간 옵셋 라인(형틀 겹층 표시)은 그리지 않음
        if not is_deck:
            for offset, offset_r in zip([_stl+12,_stl+62,_stl+187], [_str+12,_str+62,_str+187]):
                y=oy+height-offset; y_r=oy+height-offset_r
                if _has_l: draw_line(ms,ox,y,left_x2,y)
                if _has_r: draw_line(ms,right_x1,y_r,ox+length,y_r)
        if (label=="A-A" if joist is None else joist) and not is_deck:
            for x1,x2,js_y in [_s for _s, _h in ((( ox,left_x2,oy+height-_stl-62), _has_l),
                                                 ((right_x1,ox+length,oy+height-_str-62), _has_r)) if _h]:
""")
P(u"C1 일반보 연결", u"""            draw_beam_connect(ms,sec_ox,oy,sec_beam if sec_beam else sec_slab,
                              left_coords[-1],right_coords[0],beam_gap,_upper_beam,beam_half,is_deck=is_deck,
                              beam_gap_r=beam_gap_r)
        draw_section_outline(ms,outline_ox,oy,plan_total,h,st,"A-A",has_beam=True,beam_x=ls,beam_w=beam_w,beam_h=beam_h,is_deck=is_deck,
                             st_l=_st_l,st_r=_st_r)
        # 좌우 슬래브 두께가 다르면 수직 치수는 두꺼운 쪽 (오른쪽이 두꺼우면 오른쪽에)
        _dim_side = "R" if (not is_deck and _st_r > _st_l + 0.5) else "L"
""",u"""            draw_beam_connect(ms,sec_ox,oy,sec_beam if sec_beam else sec_slab,
                              left_coords[-1] if left_coords else None,
                              right_coords[0] if right_coords else None,
                              beam_gap,_upper_beam,beam_half,is_deck=is_deck,
                              beam_gap_r=beam_gap_r)
        # 한쪽 슬래브 없음 (패치 71): 그 쪽 두께 0 = 보 옆면 / 유로폼이 슬래브 상단까지
        _no_l = (not is_deck) and ls <= 0.5; _no_r = (not is_deck) and rs <= 0.5
        draw_section_outline(ms,outline_ox,oy,plan_total,h,st,"A-A",has_beam=True,beam_x=ls,beam_w=beam_w,beam_h=beam_h,is_deck=is_deck,
                             st_l=(0.0 if _no_l else _st_l),st_r=(0.0 if _no_r else _st_r))
        # 좌우 슬래브 두께가 다르면 수직 치수는 두꺼운 쪽 (오른쪽이 두꺼우면 오른쪽에)
        _dim_side = "R" if (not is_deck and _st_r > _st_l + 0.5) else "L"
        if _no_l: _dim_side = "R"          # 슬래브 있는 쪽에 수직 치수
        if _no_r: _dim_side = "L"
""")
P(u"C2 일반보 상세표시", u"""        if not is_deck:
            draw_section_ss_blocks(ms,sec_ox,oy,sec_slab_l,left_coords,left_sp,
                                   has_beam=True, sec_beam=sec_beam,
""",u"""        if not is_deck:
            _ssg = ((sec_slab_l, left_coords, left_sp) if left_coords
                    else (sec_slab_r, right_coords, right_sp))   # 좌 슬래브 없음 -> 우측 (패치 71)
            draw_section_ss_blocks(ms,sec_ox,oy,_ssg[0],_ssg[1],_ssg[2],
                                   has_beam=True, sec_beam=sec_beam,
""")
P(u"D1 MGT 보 상부재 절점 한쪽", u"""        for yi,y in enumerate(ys):
            lines.append("{0}, {1}, {2}, {3}".format(node_id, left_xs[nxl-1], y, _zbu))
            gap_extra[("L",yi)] = node_id; node_id += 1
            lines.append("{0}, {1}, {2}, {3}".format(node_id, right_xs[0], y, _zbu))
            gap_extra[("R",yi)] = node_id; node_id += 1
""",u"""        for yi,y in enumerate(ys):
            if nxl:      # 한쪽 슬래브 없음 (패치 71): 그 쪽 절점 없음
                lines.append("{0}, {1}, {2}, {3}".format(node_id, left_xs[nxl-1], y, _zbu))
                gap_extra[("L",yi)] = node_id; node_id += 1
            if nxr:
                lines.append("{0}, {1}, {2}, {3}".format(node_id, right_xs[0], y, _zbu))
                gap_extra[("R",yi)] = node_id; node_id += 1
""")
P(u"D2 MGT gap 수평재 한쪽", u"""                nl = node_map[("sl_left",_szi,nxl-1,yi)]
                nr = node_map[("sl_right",_szi,0,yi)]
            elif lvl_bu is not None and abs(z_beam[bzi]-lvl_bu) < 1e-6:
                nl = gap_extra[("L",yi)]       # 기둥 몸통에 클램프
                nr = gap_extra[("R",yi)]
            else:
                _n_skip += 1; continue         # 슬래브 쪽에 받을 레벨이 없음
            n2=node_map[("bm",bzi,0,yi)]
            lines.append("{0}, BEAM  ,    2,     2,    {1},    {2},    0".format(el_id,nl,n2))
            release_els.append(el_id); el_id+=1
            n1=node_map[("bm",bzi,nxb-1,yi)]
            lines.append("{0}, BEAM  ,    2,     2,    {1},    {2},    0".format(el_id,n1,nr))
            release_els.append(el_id); el_id+=1
            _n_gap += 2
""",u"""                nl = node_map.get(("sl_left",_szi,nxl-1,yi)) if nxl else None
                nr = node_map.get(("sl_right",_szi,0,yi)) if nxr else None
            elif lvl_bu is not None and abs(z_beam[bzi]-lvl_bu) < 1e-6:
                nl = gap_extra.get(("L",yi))   # 기둥 몸통에 클램프
                nr = gap_extra.get(("R",yi))
            else:
                _n_skip += 1; continue         # 슬래브 쪽에 받을 레벨이 없음
            # 한쪽 슬래브 없음 (패치 71): 없는 쪽(nl / nr = None)은 연결하지 않는다
            if nl is not None:
                n2=node_map[("bm",bzi,0,yi)]
                lines.append("{0}, BEAM  ,    2,     2,    {1},    {2},    0".format(el_id,nl,n2))
                release_els.append(el_id); el_id+=1; _n_gap += 1
            if nr is not None:
                n1=node_map[("bm",bzi,nxb-1,yi)]
                lines.append("{0}, BEAM  ,    2,     2,    {1},    {2},    0".format(el_id,n1,nr))
                release_els.append(el_id); el_id+=1; _n_gap += 1
""")
P(u"E1 평면 B-B 선 위치", u"""def draw_plan_markers(ms, ox, oy, ls, ys):
    \"\"\"평면도 단부 표시선 및 블록 (end-A/A-A, end-B/B-B)\"\"\"
    ox = float(ox); oy = float(oy); ls = float(ls); ys = float(ys)
""",u"""def draw_plan_markers(ms, ox, oy, ls, ys, bb_x=None):
    \"\"\"평면도 단부 표시선 및 블록 (end-A/A-A, end-B/B-B)
    bb_x: B-B 절단선 X (좌측 끝 기준). None 이면 예전처럼 우측 끝 - 800 (패치 71)\"\"\"
    ox = float(ox); oy = float(oy); ls = float(ls); ys = float(ys)
""")
P(u"E2 평면 B-B 선 X", u"""    y_line_x  = ox + ls - 800.0
    y_line_y1 = oy - 300.0
""",u"""    y_line_x  = (ox + ls - 800.0) if bb_x is None else (ox + float(bb_x))
    y_line_y1 = oy - 300.0
""")
P(u"E3 평면 B-B 보 있는 경우", u"""def draw_plan_markers_beam(ms, plan_left_end, oy, plan_total, ys):
    \"\"\"보 있는 경우 평면도 단부 표시선 및 블록\"\"\"
    draw_plan_markers(ms, plan_left_end, oy, plan_total, ys)
""",u"""def draw_plan_markers_beam(ms, plan_left_end, oy, plan_total, ys, bb_x=None):
    \"\"\"보 있는 경우 평면도 단부 표시선 및 블록\"\"\"
    draw_plan_markers(ms, plan_left_end, oy, plan_total, ys, bb_x=bb_x)


def plan_bb_line_x(total, ls, rs):
    \"\"\"평면 B-B 절단선 X (좌측 끝 기준). 우측 슬래브가 없으면(RS=0) 우측 끝 - 800 이
    보 위라서 좌측 슬래브 안으로 (패치 71). 그 밖에는 None = 예전 자리.\"\"\"
    if float(rs) <= 0.5 and float(ls) > 0.5:
        return max(float(ls) - 800.0, float(ls) / 2.0)
    return None
""")
P(u"E4 일반 보 평면 B-B", u"""        draw_plan_markers_beam(ms,plan_left_end,oy,plan_total,ys)
""",u"""        draw_plan_markers_beam(ms,plan_left_end,oy,plan_total,ys,
                               bb_x=(None if is_deck else plan_bb_line_x(plan_total,ls,rs)))
""")
# ---- 하부경사 + 보 ----
P(u"F1 경사보 B-B 위치 계산", u"""    gap_between = 5000.0

    # ===== 평면도 =====
    plan_left_end = ox
    plan_ox = ox + x_off
    draw_plan_beam(ms, plan_ox, oy, aa_coords, aa_spacings,
""",u"""    gap_between = 5000.0

    # B-B 절단 위치 (패치 71): 슬래브 수직재 중 바닥이 가장 낮은 곳 (= 가장 높은 슬래브 동바리).
    # 한쪽 슬래브가 없어 가장 낮은 바닥이 보 하부면 그 높이의 슬래브 동바리는 없다.
    # 양쪽 다 슬래브면 가장 낮은 곳이 늘 슬래브 끝(높이 0)이라 예전과 같다.
    _slab_cs = [float(c) for c in list(left_coords) + list(right_coords)]
    _bb_xm = min(_slab_cs, key=lambda c: (floor_levels[c], c)) if _slab_cs else None
    _bb_rise = floor_levels[_bb_xm] if _bb_xm is not None else 0.0
    if _bb_rise < 0.5:
        _bb_rise = 0.0
    _bb_plan_x = (x_off + _bb_xm) if _bb_rise > 0.0 else plan_bb_line_x(total_ls, ls, rs)

    # ===== 평면도 =====
    plan_left_end = ox
    plan_ox = ox + x_off
    draw_plan_beam(ms, plan_ox, oy, aa_coords, aa_spacings,
""")
P(u"F2 경사보 평면 B-B", u"""    draw_plan_markers_beam(ms, plan_left_end, oy, total_ls, ys)

    # ===== A-A (경사) =====
""",u"""    draw_plan_markers_beam(ms, plan_left_end, oy, total_ls, ys, bb_x=_bb_plan_x)

    # ===== A-A (경사) =====
""")
P(u"F3 경사보 외곽 한쪽", u"""    draw_section_outline(ms, outline_ox, oy, total_ls, h_eff, st, "A-A",
                         has_beam=True, beam_x=ls, beam_w=beam_w,
                         beam_h=beam_h, no_rect=True)
""",u"""    draw_section_outline(ms, outline_ox, oy, total_ls, h_eff, st, "A-A",
                         has_beam=True, beam_x=ls, beam_w=beam_w,
                         beam_h=beam_h, no_rect=True,
                         st_l=(0.0 if ls <= 0.5 else None),     # 한쪽 슬래브 없음 (패치 71)
                         st_r=(0.0 if rs <= 0.5 else None))
""")
P(u"F4 경사보 치수 / 상세표시 한쪽", u"""                      total_ls, h_eff, st, sec_slab,
                      gap_off=300, beam_gap=beam_gap)
    if left_coords:
        draw_section_ss_blocks(ms, sec_ox, oy, sec_slab, left_coords, left_sp,
""",u"""                      total_ls, h_eff, st, sec_slab,
                      gap_off=300, beam_gap=beam_gap,
                      side=("R" if ls <= 0.5 else "L"))
    if not left_coords and right_coords:
        # 좌 슬래브 없음 (패치 71): 상세표시는 우측 슬래브 그룹에
        draw_section_ss_blocks(ms, sec_ox, oy, sec_slab, right_coords, right_sp,
                               has_beam=True, sec_beam=sec_beam,
                               beam_left_x=beam_coords[0],
                               beam_h=beam_h, beam_gap=beam_gap,
                               beam_half=beam_half,
                               outline_ox=outline_ox, height=h_eff,
                               ls=ls, beam_w=beam_w,
                               floor_rise=floor_levels.get(
                                   float(right_coords[0]), 0.0))
    if left_coords:
        draw_section_ss_blocks(ms, sec_ox, oy, sec_slab, left_coords, left_sp,
""")
P(u"F5 경사보 B-B", u"""    sec_ox2 = outline_ox + total_ls + gap_between
    draw_section(ms, sec_ox2, oy, sec_slab, bb_coords, bb_spacings, "B-B")
    draw_section_outline(ms, sec_ox2, oy, ys, h_eff, st, "B-B")
    draw_dims_section(ms, sec_ox2, oy, bb_gap, bb_coords, bb_spacings,
                      ys, h_eff, st, sec_slab)
    draw_section_ss_blocks(ms, sec_ox2, oy, sec_slab, bb_coords, bb_spacings)
""",u"""    sec_ox2 = outline_ox + total_ls + gap_between
    if _bb_rise > 0.0:
        # 가장 높은 슬래브 동바리(_bb_xm) 자리 (패치 71). 바닥을 B-B 아래에 두고
        # 그 수직재와 같은 구성(잭 / 하부재 / P17 위치별, 상부재 / 유헤드 공통)으로.
        _h_bb = h_eff - _bb_rise
        _lv_bb = dict((float(c), _bb_rise) for c in bb_coords)
        draw_section_stair(ms, sec_ox2, oy - _bb_rise, sec_slab, bb_coords, bb_spacings,
                           _lv_bb, label="B-B", uhead="_uhb",
                           brace_from_right=y_brace_rev(bb_spacings),
                           brace_first_side="l")
        draw_section_outline(ms, sec_ox2, oy, ys, _h_bb, st, "B-B")
        _jl_bb, _ul_bb, _nl_bb, _e_bb = solve_stair_jack_composition(
            sec_slab["jack"] + sec_slab["n_p17"] * 1725 - _bb_rise)
        _sec_dim = dict(sec_slab)
        _sec_dim["jack"] = sec_slab["jack"] - _bb_rise
        draw_dims_section(ms, sec_ox2, oy, bb_gap, bb_coords, bb_spacings,
                          ys, _h_bb, st, _sec_dim,
                          col={"fr": 0.0, "jack": _jl_bb, "lower": _ul_bb, "n": _nl_bb})
        draw_section_ss_blocks(ms, sec_ox2, oy - _bb_rise, sec_slab, bb_coords, bb_spacings,
                               floor_rise=_bb_rise,
                               ssb_at=_ss_pick_brace(sec_ox2, bb_coords))
        print(u"[경사/보] B-B = 가장 높은 슬래브 동바리 자리 (A-A X {0:.0f}, 높이 {1:.0f}). "
              u"가장 낮은 바닥은 보 하부라 그 높이의 슬래브 동바리는 없습니다.".format(
                  x_off + _bb_xm, _h_bb))
    else:
        draw_section(ms, sec_ox2, oy, sec_slab, bb_coords, bb_spacings, "B-B")
        draw_section_outline(ms, sec_ox2, oy, ys, h_eff, st, "B-B")
        draw_dims_section(ms, sec_ox2, oy, bb_gap, bb_coords, bb_spacings,
                          ys, h_eff, st, sec_slab)
        draw_section_ss_blocks(ms, sec_ox2, oy, sec_slab, bb_coords, bb_spacings)
""")
P(u"G1 상부경사+보 미지원", u"""    total = ls + bw + rs

    br = calc_spacing_with_beam(ls, rs, bw, bg, hl, beam_gap_r=bgr,
                                sp_user=beam_sp_user(db))
""",u"""    total = ls + bw + rs
    if ls <= 0.5 or rs <= 0.5:
        return {"ok": False, "msg": u"상부경사+보 는 한쪽 슬래브 없음(LS / RS = 0)을 아직 "
                                    u"지원하지 않습니다 (패치 71 은 일반 보 / 하부경사+보)."}

    br = calc_spacing_with_beam(ls, rs, bw, bg, hl, beam_gap_r=bgr,
                                sp_user=beam_sp_user(db))
""")
P(u"H1 전역 (슬래브 유무)", u"""BEAM_SP_VARS = {}          # 단면 번호(0부터) -> 탭3 [X간격 좌/우] StringVar (입력창이 채운다)
_BEAM_SP_SAID = set()
""",u"""BEAM_SP_VARS = {}          # 단면 번호(0부터) -> 탭3 [X간격 좌/우] StringVar (입력창이 채운다)
_BEAM_SP_SAID = set()

# ── 한쪽 슬래브 없는 보 (패치 71) ──
# 탭3 [슬래브 좌 / 우] 체크를 끈 쪽 = 슬래브 없음 (LS / RS = 0).
# 단면읽기 동안 SECTION_READ_NO_SLAB 에 그 쪽("L" / "R")을 넣어 두면, 단면 끝 보를
# 구간 밖으로 빼지 않고 '보 + 반대쪽 슬래브' 로 읽는다.
SLAB_SIDE_VARS = {}        # 단면 번호(0부터) -> (좌 BooleanVar, 우 BooleanVar)
SECTION_READ_NO_SLAB = set()


def slab_side_flags(idx):
    \"\"\"(좌 슬래브 있음, 우 슬래브 있음). 체크 변수가 없으면 둘 다 있음.\"\"\"
    _v = SLAB_SIDE_VARS.get(idx)
    if not _v:
        return True, True
    try:
        return bool(_v[0].get()), bool(_v[1].get())
    except Exception:
        return True, True


def section_read_no_slab_wrap(idx, fn):
    \"\"\"단면읽기 버튼 명령을 감싸 그 단면의 [슬래브 좌 / 우] 체크를 읽기에 반영한다.\"\"\"
    def wrapped(*a, **k):
        _l, _r = slab_side_flags(idx)
        SECTION_READ_NO_SLAB.clear()
        if not _l:
            SECTION_READ_NO_SLAB.add("L")
        if not _r:
            SECTION_READ_NO_SLAB.add("R")
        try:
            return fn(*a, **k)
        finally:
            SECTION_READ_NO_SLAB.clear()
    return wrapped
""")
P(u"H2 선 역할 읽기: 끝 보 포함", u"""    lo = min(s[0] for s in sb); hi = max(s[1] for s in sb)
    edge = []
    changed = True
    while changed:
        changed = False
        for b in beams:
            if b in edge:
                continue
""",u"""    lo = min(s[0] for s in sb); hi = max(s[1] for s in sb)
    edge = []
    # 한쪽 슬래브 없음 (패치 71): 그 쪽 끝 보(슬래브 끝에 붙은 보)를 구간 안으로
    _own = []
    _ntol = max(tol, 5.0)
    if "L" in SECTION_READ_NO_SLAB:
        _c = [b for b in beams if b[0] < lo - tol and abs(b[1] - lo) <= _ntol]
        if _c:
            _b = min(_c, key=lambda b: abs(b[1] - lo))
            _own.append(_b); lo = _b[0]
    if "R" in SECTION_READ_NO_SLAB:
        _c = [b for b in beams if b[1] > hi + tol and abs(b[0] - hi) <= _ntol and b not in _own]
        if _c:
            _b = min(_c, key=lambda b: abs(b[0] - hi))
            _own.append(_b); hi = _b[1]
    changed = True
    while changed:
        changed = False
        for b in beams:
            if b in edge or b in _own:
                continue
""")
P(u"H3 선 역할 읽기 안내", u"""    if edge:
        note.append(u"끝 보 {0}개는 구간 밖 (보 안쪽 면부터)".format(len(edge)))
""",u"""    if edge:
        note.append(u"끝 보 {0}개는 구간 밖 (보 안쪽 면부터)".format(len(edge)))
    if _own:
        note.append(u"[슬래브 좌/우] 체크 끔 -> {0} 끝 보 포함 (그 쪽 슬래브 없음)".format(
            u" / ".join((u"좌" if b[0] <= lo + tol else u"우") for b in _own)))
""")
P(u"H4 끝점 읽기: 한쪽 없음", u"""    has_beam = (len(xs) >= 4)
    if has_beam:
        ls = x_gaps[0]
        beam_w = x_gaps[1]
        rs = x_gaps[2] if len(x_gaps) > 2 else 0.0
""",u"""    has_beam = (len(xs) >= 4)
    # 한쪽 슬래브 없음 (패치 71): X 가 3개(끝 - 보 면 - 끝)면 체크를 끈 쪽 끝이 보
    _one = ((not has_beam) and len(xs) == 3
            and (("L" in SECTION_READ_NO_SLAB) != ("R" in SECTION_READ_NO_SLAB)))
    if _one:
        has_beam = True
    if has_beam:
        ls = x_gaps[0]
        beam_w = x_gaps[1]
        rs = x_gaps[2] if len(x_gaps) > 2 else 0.0
        _bx0 = xs[1]; _bx1 = xs[2]
        if _one and "L" in SECTION_READ_NO_SLAB:
            ls = 0.0; beam_w = x_gaps[0]; rs = x_gaps[1]; _bx0 = xs[0]; _bx1 = xs[1]
        elif _one:
            ls = x_gaps[0]; beam_w = x_gaps[1]; rs = 0.0
""")
P(u"H5 끝점 읽기 보 구간", u"""        _bx0 = xs[1]; _bx1 = xs[2]
        _sb = ys_desc[0] - st
""",u"""        _sb = ys_desc[0] - st
""")
P(u"H6 탭3 [슬래브 좌 / 우] 체크", u"""        dark_entry(tab3, textvariable=BEAM_SP_VARS[i], width=12).grid(row=_r3, column=15, padx=3, pady=2)
""",u"""        dark_entry(tab3, textvariable=BEAM_SP_VARS[i], width=12).grid(row=_r3, column=15, padx=3, pady=2)
        # ── 보 좌 / 우 슬래브 유무 (패치 71). 끄면 그 쪽 슬래브 없음 = LS / RS 0 ──
        _slr = (tk.BooleanVar(value=True), tk.BooleanVar(value=True))
        SLAB_SIDE_VARS[i] = _slr
        dark_label(tab3, text=u"슬래브유무 좌/우").grid(row=_rh3, column=16, columnspan=2, padx=3, pady=2)

        def _make_slab_side(_v, _len_v, _has):
            def on_toggle():
                # 끄면 그 쪽 길이 0 (보 있는 단면만). 다시 켜면 [단면읽기] 로 다시 읽는다
                try:
                    if not _v.get() and _has.get():
                        _len_v.set("0")
                except Exception:
                    pass
            return on_toggle
        dark_check(tab3, _slr[0], command=_make_slab_side(_slr[0], ls_v, has_v)).grid(
            row=_r3, column=16, padx=1, pady=2)
        dark_check(tab3, _slr[1], command=_make_slab_side(_slr[1], rs_v, has_v)).grid(
            row=_r3, column=17, padx=1, pady=2)
""")
P(u"H7 단면읽기 버튼 감싸기", u"""        sec_read_btn = dark_button(
            tab3, text=u"단면읽기",
            command=_sec_click,
""",u"""        sec_read_btn = dark_button(
            tab3, text=u"단면읽기",
            command=section_read_no_slab_wrap(i, _sec_click),
""")
P(u"H8 자동 판별 버튼 감싸기", u"""            sec_read_btn.config(command=_make_auto_read(
                i, _sec_click, slope_read_btn, stair_read_btn, _ups_read_btn,
                sb_btn, _case_sync, _case_v, stair_v, stair_bb_off_btn))
""",u"""            sec_read_btn.config(command=section_read_no_slab_wrap(i, _make_auto_read(
                i, _sec_click, slope_read_btn, stair_read_btn, _ups_read_btn,
                sb_btn, _case_sync, _case_v, stair_v, stair_bb_off_btn)))
""")
P(u"H9 확인 db 슬래브 유무", u"""                "sp_lr":(BEAM_SP_VARS[i].get().strip() if i in BEAM_SP_VARS else "")}
            if db["upslope_mode"]:
""",u"""                "sp_lr":(BEAM_SP_VARS[i].get().strip() if i in BEAM_SP_VARS else "")}
            # 탭3 [슬래브 좌 / 우] 체크를 끈 쪽 = 슬래브 없음 (패치 71)
            _sl71, _sr71 = slab_side_flags(i)
            if db.get("has_beam") and not is_deck:
                if not _sl71: db["ls"] = "0"
                if not _sr71: db["rs"] = "0"
            if db["upslope_mode"]:
""")
P(u"H10 상태 지정 간격 안내", u"""                        _u4 = _spu4[_k4]
                        if not _u4:
                            continue
""",u"""                        _u4 = _spu4[_k4]
                        if not _u4 or not _sp4:      # 슬래브 없는 쪽 (패치 71)
                            continue
""")
P(u"H11 끝점 읽기: 보 하단 없으면 보 아님", u"""        if _bb:
            beam_h = ys_desc[0] - max(_bb)
    else:
        ls = x_gaps[0]
        beam_w = 0.0; rs = 0.0; beam_h = 0.0
""",u"""        if _bb:
            beam_h = ys_desc[0] - max(_bb)
        elif _one:
            has_beam = False     # 체크를 끈 쪽 끝에 보 하단선이 없다 -> 예전처럼 슬래브만 (패치 71)
    if not has_beam:
        ls = x_gaps[0]
        beam_w = 0.0; rs = 0.0; beam_h = 0.0
""")


def read_src(path):
    for enc in ENCODINGS:
        try:
            with open(path, "r", encoding=enc) as f:
                return f.read(), enc
        except UnicodeDecodeError:
            continue
    raise IOError(u"인코딩을 판별하지 못했습니다: {0}".format(path))


def _layout_ns(src):
    """치환한 소스에서 배치 함수만 떼어 실행 (GUI / COM 없이)."""
    tree = ast.parse(src)
    want = ("calc_spacing_one_dir", "calc_spacing_with_beam", "check_gap", "get_beam_vert_count")
    body = []
    for n in tree.body:
        if isinstance(n, ast.FunctionDef) and n.name in want:
            body.append(n)
        elif isinstance(n, ast.Assign) and any(isinstance(t, ast.Name) and t.id in ("SPACING", "_BEAM_SP_SAID") for t in n.targets):
            body.append(n)
    mod = ast.Module(body=body)
    if hasattr(ast, "type_ignores") or sys.version_info >= (3, 8):
        mod.type_ignores = []
    ns = {}
    exec(compile(mod, "layout", "exec"), ns)
    return ns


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
        print(u"   (대상 파일 없음 - 동작 시험 생략)")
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
        a = _layout_ns(src); b = _layout_ns(out)
        f0 = a["calc_spacing_with_beam"]; f1 = b["calc_spacing_with_beam"]
        same = True
        for args in ((2930, 2174.7, 800, 305, 1219), (4000, 3000, 500, 305, 914),
                     (1500, 6100, 1240, 400, 1219), (3955, 2445, 1000, 609, 914)):
            if f0(*args) != f1(*args):
                same = False
        print(u"   {0}  양쪽 슬래브 있는 보 배치 불변".format(u"O" if same else u"X"))
        ok = ok and same
        r = f1(0, 3955, 2445, 305, 1219)
        good = (r[1] is not None and r[3] == [] and abs(r[0] - 4.5) < 0.01
                and [round(v) for v in r[1]][:5] == [-1218, -609, 0, 609, 1218])
        print(u"   {0}  예시 1 (좌 슬래브 없음, 보 2445): 좌 끝 여유 {1}, 좌 수직재 없음".format(
            u"O" if good else u"X", r[0]))
        ok = ok and good
        r = f1(2720, 0, 1240, 305, 1219)
        good = (r[1] is not None and r[4] == [] and abs(r[5] - 11.0) < 0.01
                and round(r[1][-1]) == 609)
        print(u"   {0}  예시 2 (우 슬래브 없음, 보 1240): 끝 수직재 {1}, 우 끝 여유 {2}".format(
            u"O" if good else u"X", r[1][-1] if r[1] else None, r[5]))
        ok = ok and good
        both = f1(0, 0, 800, 305, 1219)
        print(u"   {0}  양쪽 다 없음 -> 배치 없음".format(u"O" if both[0] is None else u"X"))
        ok = ok and both[0] is None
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
        print(u"[중단] apply_excel_bracket_path.py (패치 70) 까지 먼저 적용하세요.")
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
    print(u"[완료] 한쪽만 슬래브 있는 보: 탭3 [슬래브유무 좌/우] 체크를 끄고 단면읽기 / 실행하세요.")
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
