# -*- coding: utf-8 -*-
import os
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
import tkinter.simpledialog
import base64
import re
import json
import subprocess
import win32com.client
import pythoncom
import anthropic

# ============================================================
# API 키
# ============================================================
API_KEY = os.environ.get("ANTHROPIC_API_KEY", "")

# ============================================================
# 상수
# ============================================================
SPACING  = [305, 609, 914, 1219]
V_CODE   = {1725:"17", 1507:"15", 1291:"12", 1079:"10", 863:"08"}
H_CODE   = {1219:"12", 914:"09", 609:"06"}
BRACE_V  = [863, 1079, 1291, 1507, 1725]
BRACE_H  = [609, 914, 1219]
UPPER_PARTS = [1507, 1291, 1079, 863, 648, 432, 216]

# ============================================================
# 파일 선택
# ============================================================
def select_jpg():
    root = tk.Tk(); root.withdraw()
    path = filedialog.askopenfilename(
        title=u"\uacac\uc801\uc11c \uc774\ubbf8\uc9c0 \ud30c\uc77c \uc120\ud0dd",
        initialdir=r"C:\Users\HBT\Desktop\반디카메라",
        filetypes=[("이미지 파일", "*.jpg *.jpeg *.png")]
    )
    root.destroy(); return path

def select_excel():
    root = tk.Tk(); root.withdraw()
    path = filedialog.askopenfilename(
        title=u"\uae30\uc785\ud560 \uc5d1\uc140 \ud30c\uc77c \uc120\ud0dd",
        filetypes=[("엑셀 파일", "*.xlsx *.xlsm")]
    )
    root.destroy(); return path

# ============================================================
# Claude API 이미지 분석
# ============================================================
def analyze_image(jpg_path):
    client = anthropic.Anthropic(api_key=API_KEY)
    with open(jpg_path, "rb") as f:
        image_data = base64.b64encode(f.read()).decode("utf-8")
    ext = jpg_path.lower().split(".")[-1]
    media_type = "image/jpeg" if ext in ["jpg","jpeg"] else "image/png"
    prompt = """This is a Korean construction estimate document. Extract information and respond ONLY with valid JSON.
Format:
{"title":"full title text","items":[{"name":"item name","quantity":0,"note":"note text"}]}
Rules: title from 제목 label, items all rows with 품명/수량/비고, note exactly as written."""
    response = client.messages.create(
        model="claude-opus-4-5", max_tokens=2000,
        messages=[{"role":"user","content":[
            {"type":"image","source":{"type":"base64","media_type":media_type,"data":image_data}},
            {"type":"text","text":prompt}
        ]}]
    )
    text = re.sub(r"```json|```","",response.content[0].text.strip()).strip()
    return json.loads(text)

# ============================================================
# 동바리 계산 함수들
# ============================================================
def check_gap(gap, last_h):
    if gap < 200: return False
    if last_h == 305: return True
    if gap > last_h / 2.0: return False
    return True

def calc_spacing(length, max_h):
    length = float(length); max_h = int(max_h)
    candidates = [s for s in SPACING if s <= max_h]; candidates.sort(reverse=True)
    for main_h in candidates:
        max_count = int(length // main_h)
        for n_main in range(max_count, 0, -1):
            remaining = length - n_main * main_h
            gap = remaining / 2.0
            if check_gap(gap, main_h): return gap, [main_h] * n_main
        sub_candidates = [s for s in candidates if s < main_h]
        for sub_h in sub_candidates:
            for n_main in range(max_count, 0, -1):
                for n_sub in range(1, 4):
                    total = n_main * main_h + n_sub * sub_h
                    gap = (length - total) / 2.0
                    if gap < 0: break
                    if check_gap(gap, main_h): return gap, [sub_h]*n_sub + [main_h]*n_main
    return None

def get_coords(length, max_h):
    result = calc_spacing(length, max_h)
    if result is None: return None, None
    gap, spacings = result
    coords = [gap]; pos = gap
    for s in spacings: pos += s; coords.append(pos)
    return gap, coords

def calc_spacing_one_dir(length, max_h):
    candidates = [s for s in SPACING if s <= int(max_h)]; candidates.sort(reverse=True)
    results = []
    def dfs(remaining, spacings, depth):
        if depth > 20: return
        last_sp = spacings[-1] if spacings else candidates[0]
        if remaining == 0: results.append((0, list(spacings))); return
        if check_gap(remaining, last_sp): results.append((remaining, list(spacings))); return
        for sp in candidates:
            if remaining - sp < 0: continue
            spacings.append(sp); dfs(remaining-sp, spacings, depth+1); spacings.pop()
    dfs(float(length), [], 0)
    if not results: return None
    def is_valid(sp):
        """중간에 작은 부재가 끼는 패턴 제거: 큰→작→큰 불가"""
        for i in range(1, len(sp)-1):
            if sp[i] < sp[i-1] and sp[i] < sp[i+1]:
                return False
        return True
    results = [r for r in results if is_valid(r[1])]
    if not results: return None
    def sort_key(r):
        gap, sp = r
        if not sp: return (0, 0, gap, 0, 0)
        s = sorted(sp, reverse=True)
        mean = sum(sp) / len(sp)
        std = (sum((x - mean)**2 for x in sp) / len(sp)) ** 0.5
        # 305 개수 최소 → max 부재 최대 → gap 최소 → 표준편차 최소 → sum 최대
        return (sp.count(305), -s[0], gap, round(std, 1), -sum(sp))
    results.sort(key=sort_key)
    best_gap, best_sp = results[0]
    # 보 옆(첫 위치)부터 큰 값이 오도록 내림차순 정렬 고정
    # (DFS 탐색 순서에 따라 동일 멀티셋이라도 순서가 뒤바뀌어 나올 수 있으므로 강제 보정)
    best_sp = sorted(best_sp, reverse=True)
    return best_gap, best_sp

def get_beam_vert_count(beam_w):
    """보폭(beam_w)에 따른 하부 수직재 개수 반환.
    900 미만: 2개, 900↑: 3개, 1300↑: 4개, 1900↑: 5개, 2500↑: 6개"""
    beam_w = float(beam_w)
    if beam_w >= 2500: return 6
    if beam_w >= 1900: return 5
    if beam_w >= 1300: return 4
    if beam_w >= 900:  return 3
    return 2

def calc_spacing_with_beam(ls, rs, beam_w, beam_gap, max_hl):
    # 보폭에 따라 하부 수직재 개수(n_vert)를 구간별로 결정.
    # 수직재 n_vert개 -> 609 스팬 (n_vert-1)개, half(중심~끝 수직재 거리) = (n_vert-1)*609/2
    n_vert = get_beam_vert_count(beam_w)
    n_span = n_vert - 1
    half = n_span * 609.0 / 2.0

    first_slab_left  = -(half + beam_gap)
    first_slab_right = +(half + beam_gap)
    left_length  = ls + beam_w/2.0 - beam_gap - half
    right_length = rs + beam_w/2.0 - beam_gap - half
    left_result  = calc_spacing_one_dir(left_length,  max_hl)
    right_result = calc_spacing_one_dir(right_length, max_hl)
    if left_result is None or right_result is None: return None,None,None,None,None,None,half
    left_gap,  left_spacings  = left_result
    right_gap, right_spacings = right_result

    left_positions = []
    pos = first_slab_left; left_positions.append(pos)
    for sp in left_spacings: pos -= sp; left_positions.insert(0, pos)
    right_sp_place = list(right_spacings)
    right_positions = []
    pos = first_slab_right; right_positions.append(pos)
    for sp in right_sp_place: pos += sp; right_positions.append(pos)

    # 하부 수직재(보 하부): -half ~ +half 사이 609 간격으로 n_vert개
    inner_coords = [-half + k * 609.0 for k in range(n_vert)]
    coords        = left_positions + inner_coords + right_positions
    beam_inner_sp = [beam_gap] + [609] * n_span + [beam_gap]

    left_sp_display  = list(reversed(left_spacings))
    right_sp_display = list(right_sp_place)
    spacings = left_sp_display + beam_inner_sp + list(right_sp_display)
    left_sp_place = list(reversed(left_spacings))
    return left_gap, coords, spacings, left_sp_place, right_sp_place, right_gap, half

def calc_section(height, slab_t, jack_min=190, jack_max=400, jack_fixed=None, jack_user=None):
    real_h = height - slab_t - 187
    # P17 개수 탐색 상한을 고정 10개가 아니라 층고(real_h)에 맞춰 동적으로 계산.
    # (기존에는 n in range(10,0,-1) 로 고정돼 있어, 층고가 매우 높은 경우
    #  P17을 10개 이상 써야 하는데도 탐색 자체가 안 되어 계산불가로 나왔음)
    n_max = int(real_h // 1725) + 1

    if jack_user is not None:
        jack_fixed = int(jack_user)

    if jack_fixed is not None:
        # jack 고정 시 P17 최대 탐색
        for n in range(n_max, 0, -1):
            for upper in [0] + UPPER_PARTS:
                remaining = real_h - n*1725 - upper
                if remaining < 0: continue
                top = remaining - jack_fixed
                if 280 <= top <= 400:
                    return {"jack":jack_fixed,"n_p17":n,"upper":upper,"top":top,
                            "coords":calc_v_coords(jack_fixed,n,upper,top)}
        return None

    # jack 범위 우선 → P17 최대 → upper → top 범위
    for jack_range, top_range in [
        (range(300, 351), (300, 350)),   # 1순위: jack 300~350, top 300~350
        (range(300, 351), (280, 400)),   # 2순위: jack 300~350, top 280~400
        (range(190, 300), (280, 400)),   # 3순위: jack 190~299
        (range(350, jack_max+1), (280, 400)),  # 4순위: jack 350~400
    ]:
        for jack in jack_range:
            for n in range(n_max, 0, -1):
                for upper in [0] + UPPER_PARTS:
                    remaining = real_h - n*1725 - upper
                    if remaining < 0: continue
                    top = remaining - jack
                    if top_range[0] <= top <= top_range[1]:
                        return {"jack":jack,"n_p17":n,"upper":upper,"top":top,
                                "coords":calc_v_coords(jack,n,upper,top)}
    return None

def calc_section_pair(h, st, beam_h, jack_user=None):
    if jack_user is not None:
        sec_slab = calc_section(h,       st, jack_user=jack_user)
        sec_beam = calc_section(h-beam_h, 84, jack_user=jack_user)
        return (sec_slab, sec_beam) if sec_slab and sec_beam else (sec_slab, None)
    for jack in list(range(300,351))+list(range(190,300))+list(range(350,401)):
        sec_slab = calc_section(h,    st, jack_fixed=jack)
        sec_beam = calc_section(h-beam_h, 84, jack_fixed=jack)
        if sec_slab and sec_beam: return sec_slab, sec_beam
    return calc_section(h,st), calc_section(h-beam_h,84)

def calc_v_coords(jack, n_p17, upper, top):
    coords=[0,jack]; pos=jack
    for _ in range(n_p17): pos+=1725; coords.append(pos)
    if upper>0: pos+=upper; coords.append(pos)
    pos+=top; coords.append(pos)
    return coords

# ============================================================
# ZWCAD 함수들 (기존과 동일)
# ============================================================
def insert_block(ms, name, x, y, z=0.0, scale=1.0, rotation=0.0):
    pt = win32com.client.VARIANT(pythoncom.VT_ARRAY|pythoncom.VT_R8,[float(x),float(y),float(z)])
    try: ms.InsertBlock(pt, name, scale, scale, scale, rotation)
    except Exception as e: print("블록 오류 [{0}]: {1}".format(name,str(e)))

def get_h_block_name_plan(spacing, direction):
    mapping={1219:"_H12",914:"_H09",609:"_H06",305:"_H03"}
    base=mapping.get(int(spacing),"_H12")
    return base+("_h" if direction=="x" else "_v")

def get_h_block_name_section(spacing):
    mapping={1219:"_H12",914:"_H09",609:"_H06",305:"_H03"}
    return mapping.get(int(spacing),"_H12")

def get_brace_name(v_height, h_spacing, side):
    vc=V_CODE.get(int(v_height)); hc=H_CODE.get(int(h_spacing))
    if vc and hc: return "b{0}{1}{2}".format(vc,hc,side)
    return None

def add_dim(ms, x1,y1,x2,y2,dx,dy,text):
    pt1=win32com.client.VARIANT(pythoncom.VT_ARRAY|pythoncom.VT_R8,[float(x1),float(y1),0.0])
    pt2=win32com.client.VARIANT(pythoncom.VT_ARRAY|pythoncom.VT_R8,[float(x2),float(y2),0.0])
    ptl=win32com.client.VARIANT(pythoncom.VT_ARRAY|pythoncom.VT_R8,[float(dx),float(dy),0.0])
    try:
        dim=ms.AddDimAligned(pt1,pt2,ptl); dim.TextOverride=text
    except Exception as e: print("치수 오류: {0}".format(str(e)))

def format_dim_group(cnt, sp):
    if cnt==1: return "<>"
    return "{0} @ {1:,}\n=<>".format(cnt,int(sp))

def draw_line(ms,x1,y1,x2,y2):
    pt1=win32com.client.VARIANT(pythoncom.VT_ARRAY|pythoncom.VT_R8,[float(x1),float(y1),0.0])
    pt2=win32com.client.VARIANT(pythoncom.VT_ARRAY|pythoncom.VT_R8,[float(x2),float(y2),0.0])
    try: ms.AddLine(pt1,pt2)
    except Exception as e: print("선 오류: {0}".format(str(e)))

def draw_rect(ms,x1,y1,x2,y2):
    draw_line(ms,x1,y1,x2,y1); draw_line(ms,x2,y1,x2,y2)
    draw_line(ms,x2,y2,x1,y2); draw_line(ms,x1,y2,x1,y1)

def draw_dims_plan(ms,ox,oy,gap,coords,spacings,direction,length,ys,gap_off=None):
    DIM_OFF = 600; DIM_GAP = 300
    G_OFF = gap_off if gap_off is not None else DIM_GAP
    if direction=="x":
        dim_y=oy+ys+DIM_OFF; add_dim(ms,ox,dim_y,ox+gap,dim_y,ox+gap/2.0,dim_y+G_OFF,"<>")
        pos=gap; idx=0
        while idx<len(spacings):
            sp=spacings[idx]; cnt=1
            while idx+cnt<len(spacings) and spacings[idx+cnt]==sp: cnt+=1
            total=cnt*sp; add_dim(ms,ox+pos,dim_y,ox+pos+total,dim_y,ox+pos+total/2.0,dim_y+DIM_OFF,format_dim_group(cnt,sp))
            pos+=total; idx+=cnt
        add_dim(ms,ox+pos,dim_y,ox+length,dim_y,ox+pos+gap/2.0,dim_y+G_OFF,"<>")
    else:
        dim_x=ox-DIM_OFF; add_dim(ms,dim_x,oy,dim_x,oy+gap,dim_x-G_OFF,oy+gap/2.0,"<>")
        pos=gap; idx=0
        while idx<len(spacings):
            sp=spacings[idx]; cnt=1
            while idx+cnt<len(spacings) and spacings[idx+cnt]==sp: cnt+=1
            total=cnt*sp; add_dim(ms,dim_x,oy+pos,dim_x,oy+pos+total,dim_x-DIM_OFF,oy+pos+total/2.0,format_dim_group(cnt,sp))
            pos+=total; idx+=cnt
        add_dim(ms,dim_x,oy+pos,dim_x,oy+length,dim_x-G_OFF,oy+pos+gap/2.0,"<>")

def draw_dims_section(ms,ox,oy,gap,coords,spacings,length,height,slab_t,sec,gap_off=None,beam_gap=0):
    DIM_OFF = 600; DIM_GAP = 300
    G_OFF = gap_off if gap_off is not None else DIM_GAP
    jack=sec["jack"]; n_p17=sec["n_p17"]; upper=sec["upper"]; top=sec["top"]
    # X방향 수평재 간격
    dim_y=oy+height+DIM_OFF
    add_dim(ms,ox,dim_y,ox+gap,dim_y,ox+gap/2.0,dim_y+G_OFF,"<>")
    pos=gap; idx=0
    while idx<len(spacings):
        sp=spacings[idx]; cnt=1
        while idx+cnt<len(spacings) and spacings[idx+cnt]==sp: cnt+=1
        total=cnt*sp
        # beam_gap 구간은 치수보조선 300, 나머지 600
        sp_off = DIM_GAP if (beam_gap and int(sp)==int(beam_gap)) else DIM_OFF
        add_dim(ms,ox+pos,dim_y,ox+pos+total,dim_y,ox+pos+total/2.0,dim_y+sp_off,format_dim_group(cnt,sp))
        pos+=total; idx+=cnt
    add_dim(ms,ox+pos,dim_y,ox+length,dim_y,ox+pos+gap/2.0,dim_y+G_OFF,"<>")
    # Y방향 수직재 구간
    dim_x=ox-DIM_OFF
    add_dim(ms,dim_x,oy,dim_x,oy+jack,dim_x-DIM_OFF,(oy+oy+jack)/2.0,"<>")
    y1=oy+jack; y2=oy+jack+n_p17*1725
    text="<>" if n_p17==1 else "{0} @ 1,725 = <>".format(n_p17)
    add_dim(ms,dim_x,y1,dim_x,y2,dim_x-DIM_OFF,(y1+y2)/2.0,text)
    if upper>0:
        y1=oy+jack+n_p17*1725; y2=y1+upper
        add_dim(ms,dim_x,y1,dim_x,y2,dim_x-DIM_OFF,(y1+y2)/2.0,"<>")
    top_y=oy+jack+n_p17*1725+upper
    add_dim(ms,dim_x,top_y,dim_x,top_y+top,dim_x-DIM_GAP,top_y+top/2.0,"<>")
    add_dim(ms,dim_x,oy+height-slab_t,dim_x,oy+height,dim_x-DIM_OFF,oy+height-slab_t/2.0,"<>")
    add_dim(ms,ox-1200,oy,ox-1200,oy+height,ox-1200-DIM_OFF,oy+height/2.0,"<>")  # 층고선: ox-1200

def draw_plan(ms,ox,oy,aa_gap,aa_coords,aa_spacings,bb_gap,bb_coords,bb_spacings,ls,ys):
    ox,oy=float(ox),float(oy)
    for x in aa_coords:
        for y in bb_coords: insert_block(ms,"_v",ox+x,oy+y)
    for y in bb_coords:
        pos=aa_gap
        for sp in aa_spacings: insert_block(ms,get_h_block_name_plan(sp,"x"),ox+pos,oy+y); pos+=sp
    for x in aa_coords:
        pos=bb_gap
        for sp in bb_spacings: insert_block(ms,get_h_block_name_plan(sp,"v"),ox+x,oy+pos); pos+=sp
    for y in bb_coords:
        side_idx=0; pos=aa_gap
        for sp in aa_spacings:
            mid_x=pos+sp/2.0
            if side_idx%4==0: insert_block(ms,"gs_l",ox+mid_x,oy+y)
            elif side_idx%4==2: insert_block(ms,"gs_r",ox+mid_x,oy+y)
            side_idx+=1; pos+=sp
    for x in aa_coords:
        side_idx=0; pos=bb_gap
        for sp in bb_spacings:
            mid_y=pos+sp/2.0
            if side_idx%4==0: insert_block(ms,"gs_u",ox+x,oy+mid_y)
            elif side_idx%4==2: insert_block(ms,"gs_d",ox+x,oy+mid_y)
            side_idx+=1; pos+=sp
    draw_rect(ms,ox,oy,ox+float(ls),oy+float(ys))

def draw_plan_deck(ms,plan_ox,oy,deck_coords,deck_spacings,brace_map,bb_gap,bb_coords,bb_spacings,ls,rs,beam_w,ys):
    """데크 전용 평면도: 슬래브 지지 없이 보+양옆 1219 확장 수직재만 배치.
    가새는 A-A 단면과 동일한 brace_map(양끝 L/R 고정, 가운데 609구간 %4패턴)을 따른다."""
    for x in deck_coords:
        for y in bb_coords: insert_block(ms,"_v",plan_ox+x,oy+y)
    for y in bb_coords:
        pos=deck_coords[0]
        for sp in deck_spacings:
            insert_block(ms,get_h_block_name_plan(sp,"x"),plan_ox+pos,oy+y); pos+=sp
    for x in deck_coords:
        pos=bb_gap
        for sp in bb_spacings:
            insert_block(ms,get_h_block_name_plan(sp,"v"),plan_ox+x,oy+pos); pos+=sp
    for y in bb_coords:
        pos=deck_coords[0]
        for i,sp in enumerate(deck_spacings):
            side=brace_map[i] if i<len(brace_map) else None
            if side=="l": insert_block(ms,"gs_l",plan_ox+pos+sp/2.0,oy+y)
            elif side=="r": insert_block(ms,"gs_r",plan_ox+pos+sp/2.0,oy+y)
            pos+=sp
    for x in deck_coords:
        side_idx=0; pos=bb_gap
        for sp in bb_spacings:
            mid_y=pos+sp/2.0
            if side_idx%4==0: insert_block(ms,"gs_u",plan_ox+x,oy+mid_y)
            elif side_idx%4==2: insert_block(ms,"gs_d",plan_ox+x,oy+mid_y)
            side_idx+=1; pos+=sp
    left_end=plan_ox-(beam_w/2.0+ls); right_end=plan_ox+(beam_w/2.0+rs)
    draw_rect(ms,left_end,oy,right_end,oy+float(ys))

def draw_plan_beam(ms,plan_ox,oy,aa_coords,aa_spacings,bb_gap,bb_coords,bb_spacings,ls,rs,beam_w,ys,left_sp,right_sp,left_gap,right_gap,beam_gap,sec_beam=None,beam_half=304.5):
    half=beam_half
    for x in aa_coords:
        for y in bb_coords: insert_block(ms,"_v",plan_ox+x,oy+y)
    first_left=-(half+beam_gap); first_right=+(half+beam_gap)
    for y in bb_coords:
        pos=aa_coords[0]
        for sp in left_sp: insert_block(ms,get_h_block_name_plan(sp,"x"),plan_ox+pos,oy+y); pos+=sp
        _upper_bm=sec_beam["upper"] if sec_beam else 0
        _gap_int=int(beam_gap); _STANDARD=[305,609,914,1219]
        if _gap_int not in _STANDARD or _upper_bm>0:
            _block_h="_H{0}_h".format(_gap_int)
        else:
            _block_h=get_h_block_name_plan(_gap_int,"x")  # 실제 gap 크기에 맞는 블록(기존 하드코딩 _H03_h 버그 수정)
        insert_block(ms,_block_h,plan_ox+first_left,oy+y)
        n_vert = get_beam_vert_count(beam_w)
        inner_verts = [-beam_half + k*609.0 for k in range(n_vert)]
        for bx in inner_verts: insert_block(ms,"_v",plan_ox+bx,oy+y)
        for k in range(n_vert-1):
            mid_x = -beam_half + k*609.0
            insert_block(ms,"_H06_h",plan_ox+mid_x,oy+y)
        insert_block(ms,_block_h,plan_ox+(first_right-beam_gap),oy+y)
        pos=first_right
        for sp in right_sp: insert_block(ms,get_h_block_name_plan(sp,"x"),plan_ox+pos,oy+y); pos+=sp
    for x in aa_coords:
        pos=bb_gap
        for sp in bb_spacings: insert_block(ms,get_h_block_name_plan(sp,"v"),plan_ox+x,oy+pos); pos+=sp
    n_vert = get_beam_vert_count(beam_w)
    beam_verts = [-beam_half + k*609.0 for k in range(n_vert)]
    for x in beam_verts:
        pos=bb_gap
        for sp in bb_spacings: insert_block(ms,get_h_block_name_plan(sp,"v"),plan_ox+x,oy+pos); pos+=sp
    for y in bb_coords:
        left_sp_rev=list(reversed(left_sp)); side_left=0; pos=first_left
        for sp in left_sp_rev:
            if sp in BRACE_H:
                mid_x=pos-sp/2.0
                if side_left%4==0: insert_block(ms,"gs_l",plan_ox+mid_x,oy+y)
                elif side_left%4==2: insert_block(ms,"gs_r",plan_ox+mid_x,oy+y)
            side_left+=1; pos-=sp
        insert_block(ms,"gs_l",plan_ox+(-beam_half+609/2.0),oy+y)
        side_right=0; pos=first_right
        for sp in right_sp:
            if sp in BRACE_H:
                mid_x=pos+sp/2.0
                if side_right%4==0: insert_block(ms,"gs_r",plan_ox+mid_x,oy+y)
                elif side_right%4==2: insert_block(ms,"gs_l",plan_ox+mid_x,oy+y)
            side_right+=1; pos+=sp
    for x in aa_coords:
        side_idx=0; pos=bb_gap
        for sp in bb_spacings:
            mid_y=pos+sp/2.0
            if side_idx%4==0: insert_block(ms,"gs_u",plan_ox+x,oy+mid_y)
            elif side_idx%4==2: insert_block(ms,"gs_d",plan_ox+x,oy+mid_y)
            side_idx+=1; pos+=sp
    left_end=plan_ox-(beam_w/2.0+ls); right_end=plan_ox+(beam_w/2.0+rs)
    draw_rect(ms,left_end,oy,right_end,oy+float(ys))

def draw_section(ms,ox,oy,sec,h_coords,h_spacings,label="",brace_start="l",is_beam=False,force_uha=False,brace_all=False,brace_map=None,no_cap_coords=None,narrow_exception=False):
    ox,oy=float(ox),float(oy)
    jack=sec["jack"]; n_p17=sec["n_p17"]; upper=sec["upper"]; top=sec["top"]
    upper_name={1507:"p_15",1291:"p_12",1079:"p_10",863:"p_08",648:"p_06",432:"p_04",216:"p_02"}
    # 데크 모드: B-B가 보 하부를 받치는 Y방향이 되므로 _uhb 대신 _uha 강제
    uhead="_uha" if force_uha else ("_uhb" if (label=="B-B" or is_beam) else "_uha")
    no_cap_set = set(no_cap_coords) if no_cap_coords else set()
    for x in h_coords:
        col_x=ox+x; insert_block(ms,"_jb",col_x,oy); insert_block(ms,"p_02v",col_x,oy+jack)
        for i in range(n_p17): insert_block(ms,"p_17",col_x,oy+jack+i*1725)
        if upper>0: insert_block(ms,upper_name.get(upper,"p_17"),col_x,oy+jack+n_p17*1725)
        top_y=jack+n_p17*1725+upper
        # 데크 양옆 확장 수직재: 최상단 jjo/유헤드 생략 (형틀에 닿지 않는 보조 지지대)
        if x not in no_cap_set:
            insert_block(ms,"jjo",col_x,oy+top_y)
            insert_block(ms,uhead,col_x,oy+top_y+top)
    for i in range(n_p17+1):
        pos=h_coords[0]; cy=oy+jack+i*1725
        for sp in h_spacings: insert_block(ms,get_h_block_name_section(sp),ox+pos,cy); pos+=sp
    if upper>0:
        pos=h_coords[0]; cy=oy+jack+n_p17*1725+upper
        for sp in h_spacings: insert_block(ms,get_h_block_name_section(sp),ox+pos,cy); pos+=sp
    brace_offset=130.25
    def get_brace_side(side_idx,first_side):
        if brace_map is not None:
            return brace_map[side_idx] if side_idx < len(brace_map) else None
        if brace_all:
            # 데크 등: 모든 스팬에 가새, 스팬마다 좌우 교대
            if side_idx%2==0: return first_side
            return "r" if first_side=="l" else "l"
        if first_side=="l":
            if side_idx%4==0: return "l"
            if side_idx%4==2: return "r"
        else:
            if side_idx%4==0: return "r"
            if side_idx%4==2: return "l"
        return None
    n_spans=len(h_coords)-1
    def get_side_idx(x_idx):
        if brace_map is not None: return x_idx  # brace_map은 스팬 순서 그대로(x_idx) 매칭
        if brace_start=="left": return n_spans-1-x_idx
        return x_idx
    def get_first_side():
        if brace_start=="left": return "l"
        elif brace_start=="right": return "r"
        elif brace_start=="l": return "l"
        return "r"
    first_side=get_first_side()
    # 최대 수평재 크기 파악 (보 없는 슬래브에서 609가 "단 1개"만 다른 부재와
    # 섞여 좁은 폭을 채우는 경우에만 609 칸의 가새를 생략하고 더 넓은 부재
    # 쪽에만 가새를 넣는다. 보가 있는 섹션/데크/가새맵 지정 등은 narrow_exception=False로
    # 호출되어 이 예외가 적용되지 않고 항상 가새를 넣는다. 609가 2개 이상 반복
    # 배치된 경우(예: 609,609,914)는 좁은 폭 케이스가 아니라 일반 배치이므로
    # 마찬가지로 예외 없이 전부 가새를 넣는다.
    max_sp = max(h_spacings) if h_spacings else 0
    single_narrow_609 = (narrow_exception and h_spacings.count(609) == 1
                          and len(set(h_spacings)) > 1)
    def should_brace(h_sp):
        if h_sp not in BRACE_H: return False
        if brace_map is not None or brace_all: return True  # 데크 등: 혼합배치 예외 없이 명시된 대로 가새
        if single_narrow_609:
            return h_sp == max_sp
        return True
    for i in range(n_p17):
        v_base=oy+jack+i*1725
        for x_idx in range(n_spans):
            h_sp=h_spacings[x_idx] if x_idx<len(h_spacings) else h_spacings[-1]
            side_idx=get_side_idx(x_idx)
            if should_brace(h_sp):
                side=get_brace_side(side_idx,first_side)
                if side:
                    bname=get_brace_name(1725,h_sp,side)
                    if bname: insert_block(ms,bname,ox+h_coords[x_idx]+brace_offset,v_base)
    if upper in BRACE_V and upper>0:
        v_base=oy+jack+n_p17*1725
        for x_idx in range(n_spans):
            h_sp=h_spacings[x_idx] if x_idx<len(h_spacings) else h_spacings[-1]
            side_idx=get_side_idx(x_idx)
            if should_brace(h_sp):
                side=get_brace_side(side_idx,first_side)
                if side:
                    bname=get_brace_name(upper,h_sp,side)
                    if bname: insert_block(ms,bname,ox+h_coords[x_idx]+brace_offset,v_base)

# ============================================================
# 계단실 모드 함수들
# ============================================================

def calc_stair_section(h_top, st, jack_user=None):
    """가장 높은 구간 기준으로 공통 단면 계산"""
    return calc_section(h_top, st, jack_user=jack_user)

def calc_stair_floor_levels(stair_R, stair_N, stair_T, stair_dir, h_coords, h_spacings,
                            round_up_threshold=83.0):
    """
    각 수직재 X좌표 위치에서 바닥 레벨(mm) 반환 — 실제 계단 단(段) 형상 기준.

    계단 슬래브는 step function: x좌표가 어느 단(段) 구간에 속하는지에 따라
    바닥 높이가 계단식으로 증가함 (선형 경사가 아님).

    단 경계 기준점: 계단참(첫 단) 폭의 "중앙"이 0 기준점이 됨.
    예) stair_T=280이면 x=140 지점에서 첫 단 경계가 시작 (x=0~140은 0단,
        x=140~140+280=420은 1단, ...). 즉 전체적으로 stair_T/2만큼 오프셋되어
        계산된다 — 동바리 수직재 격자가 계단참 폭 중앙에 맞춰 시작하기 때문.

    수직재 X좌표 "그 지점" 의 정확한 계단 바닥 레벨을 그대로 채택한다(방식 A).
    구간을 넓혀 가장 높은 단을 고르는 보정은 하지 않음 — 수직재 간격이 계단
    단너비보다 넓을 때 인접 수직재끼리 값이 뭉개지는 문제를 피하기 위함.

    round_up_threshold: 현재 단의 끝(다음 단 경계)까지 남은 여유가 이 값(mm)
        이하이면 한 단 위(더 높은 쪽)로 올려서 계산한다. 수직재가 계단참 끝
        바로 앞에 거의 걸쳐 있을 때, 애매하게 낮은 단에 남기지 않고 위 계단참
        레벨로 처리하기 위함.

    h_coords: 수직재 절대 X좌표 리스트 (0부터 시작, 오름차순)
    h_spacings: 수직재 사이 간격 리스트 (len = len(h_coords)-1)
    stair_dir: "LR" → x=0 쪽이 낮고 x=ls 쪽이 높음 (계단이 오른쪽으로 올라감)
               "RL" → x=0 쪽이 높고 x=ls 쪽이 낮음
    반환: {x_coord(float): floor_level(mm)} dict
    """
    stair_R = float(stair_R); stair_T = float(stair_T)
    h_coords = [float(x) for x in h_coords]
    offset = stair_T / 2.0  # 계단참 폭 중앙 기준점

    def floor_level_at(xf):
        """x좌표 한 점에서의 계단 바닥 레벨 (step function, 중앙 오프셋 + 임계값 적용)"""
        if stair_dir == "LR":
            pos_in_run = xf + offset
        else:
            ls_total = h_coords[-1] if h_coords else 0
            pos_in_run = (ls_total - xf) + offset

        # epsilon 보정: pos_in_run이 단 경계에 정확히(또는 floating point 오차 범위에서)
        # 닿는 경우, 그 경계는 "다음 단의 시작"이 아니라 "현재 단의 끝"으로 처리한다.
        # (예: 계단참 폭의 중앙=offset 지점이 정확히 stair_T와 일치하면 0단 끝으로 봄)
        EPS = 1e-6
        step_idx = int((pos_in_run - EPS) // stair_T)
        remainder = pos_in_run - step_idx * stair_T          # 현재 단 안에서 지난 거리
        remaining_in_step = stair_T - remainder               # 다음 경계까지 남은 거리
        if 0 < remaining_in_step <= round_up_threshold:
            step_idx += 1  # 다음 단 경계가 임계값 이내로 가까우면 한 단 올림

        step_idx = max(0, min(step_idx, stair_N))
        return step_idx * stair_R

    floor_levels = {}
    for xf in h_coords:
        floor_levels[xf] = floor_level_at(xf)

    # 재정규화: 최솟값(가장 높은 구간, 즉 사용자가 입력한 h가 대응되는 위치)을 0으로 맞춤.
    # 격자 좌표와 계단 단 경계가 우연히 어긋나면 모든 위치가 1단 이상 올라간 채로
    # 계산될 수 있으므로, 최솟값을 빼서 "가장 높은 구간 = 0" 기준을 항상 보장한다.
    if floor_levels:
        min_level = min(floor_levels.values())
        if min_level != 0:
            floor_levels = {x: v - min_level for x, v in floor_levels.items()}

    return floor_levels

def draw_stair_outline(ms, ox, oy, ls, stair_R, stair_N, stair_T, stair_dir, h):
    """
    계단 슬래브 윤곽 폴리라인 (단면도용).
    계단이 올라가는 방향으로 계단 형상을 그림.
    첫 칸(x=0~stair_T, 계단참)은 평평하게(바닥 oy) 유지되고, 그 다음 칸부터
    한 단씩(stair_R만큼) 올라간다 — "먼저 수평 이동, 그 다음 오름" 순서.
    (참고: 수직재 floor_levels 계산은 이 윤곽선과는 별도로 stair_T/2 오프셋
     기준점을 쓴다 — 의도된 차이이며 서로 맞출 필요 없음)
    h: 전체 층고 (외곽 직사각형 높이)
    """
    ox = float(ox); oy = float(oy)
    ls = float(ls); h = float(h)
    stair_R = float(stair_R); stair_T = float(stair_T)

    # 외곽 직사각형
    draw_rect(ms, ox, oy, ox + ls, oy + h)

    # 계단 형상 폴리라인
    # stair_dir="LR": 왼쪽 낮음, 오른쪽 높음 (계단이 왼→오로 올라감)
    pts = []
    if stair_dir == "LR":
        cx = ox; cy = oy  # 시작: 좌하단
        pts.append((cx, cy))
        for i in range(stair_N):
            cx += stair_T
            pts.append((cx, cy))         # 평평하게 이동 (계단참/디딤판)
            pts.append((cx, cy + stair_R))  # 그 다음 한 단 오름
            cy += stair_R
        pts.append((ox + ls, cy))
    else:
        cx = ox + ls; cy = oy
        pts.append((cx, cy))
        for i in range(stair_N):
            cx -= stair_T
            pts.append((cx, cy))
            pts.append((cx, cy + stair_R))
            cy += stair_R
        pts.append((ox, cy))

    for i in range(len(pts) - 1):
        draw_line(ms, pts[i][0], pts[i][1], pts[i+1][0], pts[i+1][1])

def solve_stair_jack_composition(remaining, jack_min=190, jack_max=400):
    """
    계단실 수직재 하단 구성 분해: remaining = jack + upper_local(0 또는 UPPER_PARTS) + n*1725
    - 상부 U헤드(sec["upper"])와 유헤드(sec["top"])는 전 구간 공통/고정이며 이 함수의
      입력 remaining에는 포함되지 않음(이미 빼고 들어옴).
    - n_p17 최대화 우선, jack이 [jack_min, jack_max]에 정확히 드는 해를 우선 채택
    - 정확한 해가 없으면 가장 가까운 해로 근사(오차 허용)
    반환: (jack_local, upper_local, n_local, error)  error=0이면 정확히 맞음
    """
    if remaining < 0:
        remaining = 0
    n_max = int(remaining // 1725) + 1
    exact = []
    fallback = []
    for n in range(0, n_max + 1):
        for up in [0] + UPPER_PARTS:
            jack_local = remaining - n * 1725 - up
            if jack_local < 0:
                continue
            if jack_min <= jack_local <= jack_max:
                exact.append((jack_local, up, n, 0.0))
            else:
                err = max(jack_min - jack_local, jack_local - jack_max, 0)
                fallback.append((jack_local, up, n, err))
    if exact:
        exact.sort(key=lambda c: (-c[2], abs(c[0] - (jack_min + jack_max) / 2.0)))
        return exact[0]
    if fallback:
        fallback.sort(key=lambda c: (c[3], -c[2]))
        return fallback[0]
    return (remaining, 0, 0, abs(remaining))  # 최후 보정(이론상 거의 발생 안 함)


def draw_section_stair(ms, ox, oy, sec, h_coords, h_spacings, floor_levels,
                       label="A-A", brace_start="l"):
    """
    계단실 단면 도면 생성.
    수평재: 전 구간 동일 레벨 (최상부 공통 단면 기준 — 상부 upper/top 레벨 고정).
    수직재: 끝부분(상부 U헤드 sec["upper"] + 유헤드 sec["top"])은 전 구간 공통/고정.
            그 아래(잭 + 하부 U헤드 + n×P17)를 위치별로 재탐색하여
            바닥 레벨(floor_levels) 차이를 흡수한다.
    floor_levels: {x좌표(float): 바닥_레벨(mm)} — 가장 낮은 위치를 0 기준으로 함
    """
    ox = float(ox); oy = float(oy)
    jack   = sec["jack"]    # 최상부 구간 기준 잭 길이(참고용, 위치별로 재계산됨)
    n_p17  = sec["n_p17"]   # 최상부 구간 기준 P17 개수(참고용, 위치별로 재계산됨)
    upper  = sec["upper"]   # 상부 U헤드 — 전 구간 공통(고정)
    top    = sec["top"]     # 유헤드 — 전 구간 공통(고정)
    upper_name = {1507:"p_15",1291:"p_12",1079:"p_10",863:"p_08",
                  648:"p_06",432:"p_04",216:"p_02"}

    # 최상부(floor_rise=0) 기준 전체 길이 및 절대 레벨 (oy 기준)
    base_total = jack + n_p17 * 1725  # 최상부의 잭~P17 합 (상부upper 시작점)
    jjo_y_abs  = base_total + upper    # 상부 U헤드 끝 = jjo 위치(공통, 전 구간 동일)
    uha_y_abs  = jjo_y_abs + top        # 유헤드 끝(공통)

    # ── 수직재 (상부 끝부분 공통 고정 + 하단 jack/하부upper/n_p17 위치별 재분해) ──
    # 가새/수평재 판단에 쓸 위치별 n_local을 미리 계산
    n_local_by_x = {}
    for x in h_coords:
        xf = float(x)
        fr = floor_levels.get(xf, 0.0)
        rem = base_total - fr
        _, _, nl, _ = solve_stair_jack_composition(rem)
        n_local_by_x[xf] = nl

    for x in h_coords:
        xf = float(x)
        floor_rise = floor_levels.get(xf, 0.0)
        col_x = ox + x
        base_y = oy + floor_rise  # 그 위치의 실제 바닥(잭 받침) Y좌표

        # 바닥에서 base_total(상부upper 시작점)까지 채워야 할 거리
        remaining = base_total - floor_rise
        jack_local, upper_local, n_local, err = solve_stair_jack_composition(remaining)

        insert_block(ms, "_jb", col_x, base_y)
        insert_block(ms, "p_02v", col_x, base_y + jack_local)
        cy = base_y + jack_local
        if upper_local > 0:
            insert_block(ms, upper_name.get(upper_local, "p_17"), col_x, cy)
        cy += upper_local
        for i in range(n_local):
            insert_block(ms, "p_17", col_x, cy + i * 1725)
        cy += n_local * 1725
        # cy == oy_base + base_total - floor_rise + floor_rise == base_total 위치(공통 지점)

        # 상부 끝부분(상부upper + jjo + 유헤드)은 전 구간 공통, 절대 레벨로 고정
        if upper > 0:
            insert_block(ms, upper_name.get(upper, "p_17"), col_x, oy + base_total)
        insert_block(ms, "jjo", col_x, oy + jjo_y_abs)
        insert_block(ms, "_uha", col_x, oy + uha_y_abs)

    # ── 수평재: 각 span마다, 그 레벨에 양쪽 수직재 모두 P17 부재가 실제로
    #            존재할 때만 연결한다. P17 레벨은 "위(jjo 쪽)에서부터 i번째"로
    #            카운트한다 — 모든 수직재의 P17은 항상 base_total에서 끝나고
    #            아래로 내려갈수록(n_local이 작을수록) 일찍 끊기기 때문에,
    #            절대좌표가 아니라 "위에서부터의 순서"로 비교해야 정확히 맞는다.
    #            상부 upper 레벨(jjo 바로 아래)과 jjo 레벨 자체는 전 구간
    #            공통이므로 항상 그린다. ──
    n_spans = len(h_coords) - 1
    max_n_local = max(n_local_by_x.values()) if n_local_by_x else 0

    for i in range(-1, max_n_local):
        # 위에서부터 i번째 P17 블록 경계의 절대 레벨(oy 기준)
        # i=-1: base_total 자체(jjo 바로 아래, 맨 위 P17의 윗면)
        # i=0..: base_total - (i+1)*1725 (그 아래 경계들)
        lvl_abs = base_total - (i + 1) * 1725
        for x_idx in range(n_spans):
            x_left  = float(h_coords[x_idx])
            x_right = float(h_coords[x_idx + 1])
            nl_left  = n_local_by_x.get(x_left, 0)
            nl_right = n_local_by_x.get(x_right, 0)
            left_ok  = (nl_left  - 1 - i) >= 0
            right_ok = (nl_right - 1 - i) >= 0
            if left_ok and right_ok:
                h_sp = h_spacings[x_idx] if x_idx < len(h_spacings) else h_spacings[-1]
                insert_block(ms, get_h_block_name_section(h_sp), ox + x_left, oy + lvl_abs)

    # 상부 upper 레벨(jjo 바로 아래, base_total+upper 지점)은 전 구간 공통이므로 항상 연결
    if upper > 0:
        for x_idx in range(n_spans):
            x_left = float(h_coords[x_idx])
            h_sp = h_spacings[x_idx] if x_idx < len(h_spacings) else h_spacings[-1]
            insert_block(ms, get_h_block_name_section(h_sp), ox + x_left, oy + base_total + upper)

    # ── 가새: 863mm 이상 수직재 구간(P17=1725mm)에만 존재 규칙 그대로 적용.
    #         (잭/하부upper/상부upper 구간은 항상 863 미만이라 가새 없음 — 의도된 동작)
    #         각 위치별 P17 보유 절대 레벨 범위를 구하고, 가새가 걸치는
    #         양쪽 수직재 모두에 해당 레벨의 P17이 존재할 때만 배치 ──
    # P17 절대 레벨 범위: [base_total - n_local*1725, base_total) (위치마다 다름)
    brace_offset = 130.25
    def get_first_side():
        if brace_start in ("l", "left"): return "l"
        return "r"
    def get_brace_side(side_idx, first_side):
        if first_side == "l":
            return "l" if side_idx % 4 == 0 else ("r" if side_idx % 4 == 2 else None)
        return "r" if side_idx % 4 == 0 else ("l" if side_idx % 4 == 2 else None)
    first_side = get_first_side()
    for i in range(max_n_local):
        # 이 P17 레벨의 절대 구간: [base_total - (i+1)*1725, base_total - i*1725]
        lvl_lo = base_total - (i + 1) * 1725
        v_base = oy + lvl_lo
        for x_idx in range(n_spans):
            x_left  = float(h_coords[x_idx])
            x_right = float(h_coords[x_idx + 1])
            # 양쪽 수직재 모두 이 레벨에 P17을 가지고 있는지 확인
            nl_left  = n_local_by_x.get(x_left, 0)
            nl_right = n_local_by_x.get(x_right, 0)
            level_idx_from_top_left  = nl_left - 1 - i   # 위에서부터 i번째가 존재하는지
            level_idx_from_top_right = nl_right - 1 - i
            if level_idx_from_top_left < 0 or level_idx_from_top_right < 0:
                continue
            h_sp = h_spacings[x_idx] if x_idx < len(h_spacings) else h_spacings[-1]
            if h_sp not in BRACE_H: continue
            side = get_brace_side(x_idx, first_side)
            if side:
                bname = get_brace_name(1725, h_sp, side)
                if bname:
                    insert_block(ms, bname, ox + x_left + brace_offset, v_base)


def draw_dims_section_stair(ms, ox, oy, gap, coords, spacings, length, h, st, sec,
                            stair_R, stair_N):
    """계단실 A-A/B-B 단면 치수 (수직 방향: 가장 높은 구간 기준)"""
    draw_dims_section(ms, ox, oy, gap, coords, spacings, length, h, st, sec)

def draw_stair_markers(ms, ox, oy, ls, ys, label_a="A", label_b="B", label_c="C"):
    """계단실 3단면 절단선 블록 (위치는 추후 변경 예정 — placeholder)"""
    ox = float(ox); oy = float(oy); ls = float(ls); ys = float(ys)
    # A-A선 (X방향, 높은 구간)
    y_aa = oy + ys * 0.75
    draw_line(ms, ox - 300, y_aa, ox + ls + 300, y_aa)
    insert_block(ms, "end-A", ox - 300, y_aa)
    insert_block(ms, "A-A",   ox + ls + 300, y_aa)
    # B-B선 (X방향, 낮은 구간)
    y_bb = oy + ys * 0.25
    draw_line(ms, ox - 300, y_bb, ox + ls + 300, y_bb)
    insert_block(ms, "end-B", ox - 300, y_bb)
    insert_block(ms, "B-B",   ox + ls + 300, y_bb)
    # C-C선 (Y방향)
    x_cc = ox + ls * 0.7
    draw_line(ms, x_cc, oy - 300, x_cc, oy + ys + 300)
    insert_block(ms, "end-B", x_cc, oy - 300)
    insert_block(ms, "B-B",   x_cc, oy + ys + 300)

def get_coords_stair(ls, max_hl, stair_T, stair_dir):
    """
    계단실 X방향(계단 진행방향) 수직재 좌표 계산.
    낮은 쪽(계단 시작점) gap은 계단참 폭의 절반(stair_T/2)으로 고정.
    높은 쪽(올라가는 방향, 끝점)만 calc_spacing_one_dir로 여유치를 계산.

    stair_dir="LR": x=0(좌측)이 낮은 쪽 → 좌측 gap=stair_T/2 고정, 우측 gap 계산
    stair_dir="RL": x=ls(우측)가 낮은 쪽 → 우측 gap=stair_T/2 고정, 좌측 gap 계산

    반환: (low_gap, high_gap, coords, spacings)
          coords: 0(좌측 끝)부터 ls(우측 끝)까지 절대 X좌표, 오름차순
          spacings: coords 사이 간격 리스트 (좌→우 순서, 화면표시용)
    """
    ls = float(ls); stair_T = float(stair_T)
    low_gap = stair_T / 2.0
    calc_length = ls - low_gap
    result = calc_spacing_one_dir(calc_length, max_hl)
    if result is None:
        return None, None, None, None
    high_gap, spacings_from_low = result  # spacings: 낮은쪽→높은쪽 순서

    if stair_dir == "LR":
        # 좌측(0)이 낮은 쪽: low_gap 고정, spacings_from_low 그대로(좌→우), high_gap이 우측 끝
        coords = [low_gap]
        pos = low_gap
        for sp in spacings_from_low:
            pos += sp
            coords.append(pos)
        spacings_display = list(spacings_from_low)
    else:
        # 우측(ls)이 낮은 쪽: low_gap이 우측 끝 고정, spacings_from_low는 우→좌 순서이므로
        # 화면표시(좌→우)를 위해 뒤집고, 좌측 끝이 high_gap이 됨
        coords = [high_gap]
        pos = high_gap
        for sp in reversed(spacings_from_low):
            pos += sp
            coords.append(pos)
        spacings_display = list(reversed(spacings_from_low))

    return low_gap, high_gap, coords, spacings_display


def get_coords_stair_y(ys, max_hy):
    """
    계단실 Y방향(계단 폭 방향) 수직재 좌표 계산 — 일반 슬래브와 다른 전용 배치.

    규칙: Y길이(ys)의 정중앙에 305 간격(중심 좌우로 152.5씩) 부재 한 칸이 오고,
    거기서부터 양쪽 바깥으로 914 또는 1219(max_hy로 후보 제한)를 채워나가며,
    양끝 여유(gap)는 calc_spacing_one_dir의 check_gap 규칙(>=200, <= 마지막 부재/2)을
    동일하게 적용한다. 중심 기준 좌우 대칭.

    반환: (gap, coords, spacings) — 실패 시 (None, None, None)
          coords: 0(하단)부터 ys(상단)까지 절대 Y좌표, 오름차순
          spacings: coords 사이 간격 리스트 (하단→상단 순서), 정중앙 값은 305
    """
    ys = float(ys)
    center = ys / 2.0
    half_length = center - 152.5  # 중앙 305 부재의 바깥쪽 끝에서 실제 끝까지 거리
    if half_length <= 0:
        return None, None, None
    result = calc_spacing_one_dir(half_length, max_hy)
    if result is None:
        return None, None, None
    gap, spacings_out = result  # 중심에서 바깥쪽으로 향하는 순서

    center_left  = center - 152.5
    center_right = center + 152.5

    left_coords = [center_left]
    pos = center_left
    for sp in spacings_out:
        pos -= sp
        left_coords.append(pos)
    left_coords.reverse()  # 오름차순(하단 gap 위치 → 중심 왼쪽)

    right_coords = [center_right]
    pos = center_right
    for sp in spacings_out:
        pos += sp
        right_coords.append(pos)

    coords = left_coords + right_coords
    spacings = list(reversed(spacings_out)) + [305] + list(spacings_out)
    return gap, coords, spacings


def draw_dongbari_stair(ms, ox, oy, db, mgt_path, dan_idx=None):
    """
    계단실 모드 도면 생성.
    단면 3개:
      A-A: X방향, 가장 높은 구간의 계단실 방향으로 올라가는 동바리 (수평재 수평 고정,
           수직재 하단이 계단 형상을 따라 단마다 짧아짐 — 한 장 안에 계단 전체 표현)
      B-B: X방향, A-A보다 더 높은 위치에서 시작해 반대방향으로 올라가는 단면
           (스위치백 계단실의 반대쪽 플라이트 — A-A와 Y위치가 다름)
      C-C: Y방향, A-A의 가장 높은 구간 위치 기준 (균일 높이)
    """
    ls   = float(db["ls"]);  hl  = float(db["hl"])
    ys   = float(db["ys"]);  hy  = float(db["hy"])
    h    = float(db["h"]);   st  = float(db["st"])
    stair_R   = float(db.get("stair_R", 175))
    stair_T   = float(db.get("stair_T", 260))
    stair_N   = int(db.get("stair_N", 10))
    stair_dir = db.get("stair_dir", "LR")
    jack_user_raw = db.get("jack_user")
    _jack_user = int(jack_user_raw) if jack_user_raw else None

    # 계단 전체 높이차 (최저점 기준 최고점까지)
    total_rise = stair_R * stair_N

    # ── 수평재 배치 계산 ──
    # X방향(계단 진행방향): 낮은쪽 gap=stair_T/2 고정, 높은쪽만 여유치 계산
    aa_low_gap, aa_high_gap, aa_coords, aa_spacings = get_coords_stair(
        ls, hl, stair_T, stair_dir)
    # Y방향(측면, 계단과 무관): 계단실 전용 배치 — 중앙 305, 양옆 914/1219 대칭
    bb_gap, bb_coords, bb_spacings = get_coords_stair_y(ys, hy)
    if None in [aa_coords, bb_coords]: return 0
    aa_gap = aa_low_gap  # 평면도 치수 표시용(낮은쪽 기준)

    # ── 공통 단면: 가장 높은 구간(=최고 층고 h) 기준으로 jack/P17/upper 확정 ──
    # 수평재는 이 레벨(절대 oy+jack ~ oy+jack+n_p17*1725+upper)로 전 구간 고정.
    sec_high = calc_stair_section(h, st, jack_user=_jack_user)
    if sec_high is None: return 0

    # ── A-A: 각 수직재 위치별 바닥 상승분(계단 형상, 방식B) ──
    floor_levels_aa = calc_stair_floor_levels(
        stair_R, stair_N, stair_T, stair_dir, aa_coords, aa_spacings)

    # ── B-B: A-A보다 더 높은 위치에서 시작해 반대방향으로 올라가는 단면
    #         (스위치백 구조의 반대쪽 플라이트). stair_dir을 반대로 뒤집어서
    #         floor_levels를 계산한다 — 반대방향으로 올라간다는 요구사항 반영.
    #         TODO: "더 높은 위치"의 정확한 시작 레벨(오프셋) 산정 기준은
    #         추후 확정 예정 — 현재는 방향만 반전 적용.
    bb_stair_dir = "RL" if stair_dir == "LR" else "LR"
    floor_levels_bb = calc_stair_floor_levels(
        stair_R, stair_N, stair_T, bb_stair_dir, aa_coords, aa_spacings)

    load_data = read_load_data(dan_idx) if dan_idx else None

    # ═════════════════════════════════════
    # 평면도
    # ═════════════════════════════════════
    draw_plan(ms, ox, oy, aa_gap, aa_coords, aa_spacings,
              bb_gap, bb_coords, bb_spacings, ls, ys)
    draw_dims_plan(ms, ox, oy, aa_gap, aa_coords, aa_spacings, "x", ls, ys)
    draw_dims_plan(ms, ox, oy, bb_gap, bb_coords, bb_spacings, "y", ys, ys)
    draw_stair_markers(ms, ox, oy, ls, ys)

    gap_between = 5000.0

    # ═════════════════════════════════════
    # A-A 단면 (계단 진행방향, 공통 jack/P17 기준 + 계단형 바닥)
    # ═════════════════════════════════════
    sec_ox_aa = ox + ls + gap_between
    draw_stair_outline(ms, sec_ox_aa, oy, ls, stair_R, stair_N, stair_T, stair_dir,
                       h - total_rise)  # 외곽 높이는 최저구간 기준(계단 형상이 그 안에 위치)
    draw_section_stair(ms, sec_ox_aa, oy, sec_high, aa_coords, aa_spacings,
                       floor_levels_aa, label="A-A")
    draw_dims_section_stair(ms, sec_ox_aa, oy, aa_gap, aa_coords, aa_spacings,
                            ls, h, st, sec_high, stair_R, stair_N)

    # ═════════════════════════════════════
    # B-B 단면 (반대방향으로 올라감, 더 높은 위치 — 스위치백 반대쪽 플라이트)
    # ═════════════════════════════════════
    sec_ox_bb = sec_ox_aa + ls + gap_between
    draw_stair_outline(ms, sec_ox_bb, oy, ls, stair_R, stair_N, stair_T, bb_stair_dir,
                       h - total_rise)
    draw_section_stair(ms, sec_ox_bb, oy, sec_high, aa_coords, aa_spacings,
                       floor_levels_bb, label="B-B")
    draw_dims_section_stair(ms, sec_ox_bb, oy, aa_gap, aa_coords, aa_spacings,
                            ls, h, st, sec_high, stair_R, stair_N)

    # ═════════════════════════════════════
    # C-C 단면 (Y방향, A-A의 가장 높은 구간 위치 기준 — 균일 높이)
    # ═════════════════════════════════════
    sec_ox_cc = sec_ox_bb + ls + gap_between
    draw_section(ms, sec_ox_cc, oy, sec_high, bb_coords, bb_spacings, "B-B", narrow_exception=True)
    draw_section_outline(ms, sec_ox_cc, oy, ys, h, st, "B-B")
    draw_dims_section(ms, sec_ox_cc, oy, bb_gap, bb_coords, bb_spacings,
                      ys, h, st, sec_high)

    # MGT (C-C 기준 — 가장 높은 구간)
    # NOTE: 계단실 전용 MGT 동일화는 아직 미적용 (도면 생성 메커니즘 확정 후 진행 예정).
    generate_mgt(mgt_path, aa_coords, bb_coords, sec_high, load_data=load_data)

    total_width = ls + gap_between + ls + gap_between + ls + gap_between + ys
    return total_width


def draw_plan_markers(ms, ox, oy, ls, ys):
    """평면도 단부 표시선 및 블록 (end-A/A-A, end-B/B-B)"""
    ox = float(ox); oy = float(oy); ls = float(ls); ys = float(ys)
    # X방향 수평선: 평면도 하부 X선(oy)에서 Y축으로 +800, 좌우 300씩 연장
    x_line_y  = oy + 800.0
    x_line_x1 = ox - 300.0
    x_line_x2 = ox + ls + 300.0
    draw_line(ms, x_line_x1, x_line_y, x_line_x2, x_line_y)
    insert_block(ms, "end-A", x_line_x1, x_line_y)
    insert_block(ms, "A-A",   x_line_x2, x_line_y)

    # Y방향 수직선: 평면도 우측 Y선(ox+ls)에서 X축으로 -800, 상하 300씩 연장
    y_line_x  = ox + ls - 800.0
    y_line_y1 = oy - 300.0
    y_line_y2 = oy + ys + 300.0
    draw_line(ms, y_line_x, y_line_y1, y_line_x, y_line_y2)
    insert_block(ms, "end-B", y_line_x, y_line_y1)
    insert_block(ms, "B-B",   y_line_x, y_line_y2)


def draw_plan_markers_beam(ms, plan_left_end, oy, plan_total, ys):
    """보 있는 경우 평면도 단부 표시선 및 블록"""
    draw_plan_markers(ms, plan_left_end, oy, plan_total, ys)


def draw_section_ss_blocks(ms, ox, oy, sec, h_coords, h_spacings,
                           has_beam=False, sec_beam=None,
                           beam_left_x=None, beam_right_x=None,
                           beam_h=0, beam_gap=0, beam_half=304.5,
                           outline_ox=None, height=0, ls=0, beam_w=0):
    """단면도 ssa/ssb/ssc (공통) + ssd/sse/ssf (보 있는 경우) 블록 삽입"""
    ox = float(ox); oy = float(oy)
    jack   = sec["jack"]
    n_p17  = sec["n_p17"]
    upper  = sec["upper"]

    left_x = ox + h_coords[0]   # 좌측 첫 번째 수직재 X

    # ssa: 좌측 첫 번째 수직재 유헤드 위치
    top_y = jack + n_p17 * 1725 + upper + sec["top"]
    insert_block(ms, "ssa", left_x, oy + top_y)

    # ssb: 최상단 가새가 있는 레벨 (위에서부터 탐색)
    BRACE_H_SET = {609, 914, 1219}
    BRACE_V_SET = {1725, 1507, 1291, 1079, 863}
    last_brace_y = None
    # 수직 구간 목록 생성 (아래→위): P17 × n_p17 + upper
    v_levels = [1725] * n_p17
    if upper > 0: v_levels.append(upper)
    for i in range(len(v_levels) - 1, -1, -1):  # 위에서부터 탐색
        v_h = v_levels[i]
        h_sp = h_spacings[0] if h_spacings else 0
        if v_h in BRACE_V_SET and h_sp in BRACE_H_SET:
            last_brace_y = oy + jack + sum(v_levels[:i])
            break
    if last_brace_y is not None:
        brace_offset = 130.25
        insert_block(ms, "ssb", left_x + brace_offset, last_brace_y)

    # ssc: 좌측 첫 번째 수직재 잭서포트(하부잭) 위치
    insert_block(ms, "ssc", left_x, oy)

    if has_beam and sec_beam is not None:
        # ssd: 보 하부 _uhb 블록과 동일 위치 (보 하부 첫 번째 수직재 유헤드)
        jb    = sec_beam["jack"]
        np17b = sec_beam["n_p17"]
        upb   = sec_beam["upper"]
        topb  = sec_beam["top"]
        beam_top_y = jb + np17b * 1725 + upb + topb
        # 보 하부 첫 번째 수직재: beam_coords 첫 번째 x (beam_left_x)
        if beam_left_x is not None:
            insert_block(ms, "ssd", ox + float(beam_left_x), oy + beam_top_y)

        # sse/ssf: A-A 단면 외곽선 기준 보 우측 하단
        # outline_ox 기준: bx2 = outline_ox + ls + beam_w, by_bot = oy + height - beam_h
        if outline_ox is not None and height > 0:
            bx2   = float(outline_ox) + float(ls) + float(beam_w)
            by_bot = oy + float(height) - float(beam_h)
            insert_block(ms, "sse", bx2, by_bot)
            insert_block(ms, "ssf", bx2, by_bot + 300.0)


def get_beam_gap_block(beam_gap,upper_beam,direction="section"):
    gap_int=int(beam_gap)
    STANDARD=[305,609,914,1219]
    if upper_beam>0 or gap_int not in STANDARD:
        if direction=="section": return "_H{0}".format(gap_int)
        elif direction=="h": return "_H{0}_h".format(gap_int)
        else: return "_H{0}_v".format(gap_int)
    else:
        # 실제 gap 크기에 맞는 표준 블록 사용(기존 하드코딩 _H03 버그 수정)
        base = get_h_block_name_section(gap_int)
        if direction=="section": return base
        elif direction=="h": return base+"_h"
        else: return base+"_v"

def draw_beam_connect(ms,sec_ox,oy,sec_beam,last_left_x,first_right_x,beam_gap,upper_beam,beam_half=304.5,is_deck=False):
    jack=sec_beam["jack"]; n_p17=sec_beam["n_p17"]; upper=sec_beam["upper"]
    common_heights=[jack+i*1725 for i in range(n_p17+1)]
    top_heights=[jack+n_p17*1725+upper] if upper>0 else []
    half=beam_half; STANDARD_GAPS=[305,609,914,1219]; gap_int=int(beam_gap)
    special_block="_H{0}".format(gap_int)
    SPECIAL_OFFSET = 34.5
    if gap_int not in STANDARD_GAPS:
        for cy_rel in common_heights+top_heights:
            cy=oy+cy_rel+SPECIAL_OFFSET
            insert_block(ms,special_block,sec_ox+last_left_x,cy)
            insert_block(ms,special_block,sec_ox+half,cy)
    else:
        std_block=get_h_block_name_section(gap_int)  # 실제 gap 크기에 맞는 블록명 사용(기존 하드코딩 _H03 버그 수정)
        for cy_rel in common_heights:
            cy=oy+cy_rel
            insert_block(ms,std_block,sec_ox+last_left_x,cy)
            insert_block(ms,std_block,sec_ox+half,cy)
        for cy_rel in top_heights:
            cy=oy+cy_rel+SPECIAL_OFFSET
            insert_block(ms,special_block,sec_ox+last_left_x,cy)
            insert_block(ms,special_block,sec_ox+half,cy)
    # 데크: beam_gap 구간(305 고정 대신 1219)이 커지므로 BRACE_H에 해당하면 양옆에 가새 추가
    if is_deck and gap_int in BRACE_H:
        brace_offset=130.25
        for i in range(n_p17):
            v_base=oy+jack+i*1725
            bname_l=get_brace_name(1725,gap_int,'l')
            bname_r=get_brace_name(1725,gap_int,'r')
            if bname_l: insert_block(ms,bname_l,sec_ox+last_left_x+brace_offset,v_base)
            if bname_r: insert_block(ms,bname_r,sec_ox+half+brace_offset,v_base)

def draw_section_outline(ms,ox,oy,length,height,slab_t,label="",has_beam=False,beam_x=0,beam_w=0,beam_h=0,is_deck=False):
    draw_rect(ms,ox,oy,ox+length,oy+height)
    if has_beam:
        bx1=ox+beam_x; bx2=ox+beam_x+beam_w
        by_top=oy+height-slab_t; by_bot=oy+height-beam_h
        draw_line(ms,bx1,by_top,bx1,by_bot); draw_line(ms,bx1,by_bot,bx2,by_bot); draw_line(ms,bx2,by_bot,bx2,by_top)
        draw_line(ms,ox,oy+height-slab_t,ox+beam_x,oy+height-slab_t)
        draw_line(ms,ox+beam_x+beam_w,oy+height-slab_t,ox+length,oy+height-slab_t)
        left_x2=ox+beam_x-63.5; right_x1=ox+beam_x+beam_w+63.5
        # 데크 모드: 보만 받침(슬래브 미지지)이므로 슬래브구간 옵셋 라인(형틀 겹층 표시)은 그리지 않음
        if not is_deck:
            for offset in [slab_t+12,slab_t+62,slab_t+187]:
                y=oy+height-offset; draw_line(ms,ox,y,left_x2,y); draw_line(ms,right_x1,y,ox+length,y)
        if label=="A-A" and not is_deck:
            js_y=oy+height-slab_t-62
            for x1,x2 in [(ox,left_x2),(right_x1,ox+length)]:
                cx=x1+(x2-x1)/2.0; positions=[cx]
                pos=cx+180
                while pos<=x2: positions.append(pos); pos+=180
                pos=cx-180
                while pos>=x1: positions.append(pos); pos-=180
                for px in positions: insert_block(ms,"js50",px,js_y)
    else:
        if is_deck:
            # 데크 B-B: 슬래브 두께가 아니라 층고에서 보높이(beam_h)만큼 옵셋한 선을 기준으로
            # 그 선에서 12,62,146,271 옵셋한 선을 그린다 (슬래브 옵셋 12,62,187과는 별개)
            base_y = oy+height-beam_h
            draw_line(ms,ox,base_y,ox+length,base_y)
            for off in [12,62,146,271]:
                y=base_y-off
                draw_line(ms,ox,y,ox+length,y)
            if label=="A-A":
                js_y=base_y-62; center_x=ox+length/2.0; positions=[center_x]
                pos=center_x+180
                while pos<=ox+length: positions.append(pos); pos+=180
                pos=center_x-180
                while pos>=ox: positions.append(pos); pos-=180
                for px in positions: insert_block(ms,"js50",px,js_y)
        else:
            draw_line(ms,ox,oy+height-slab_t,ox+length,oy+height-slab_t)
            draw_line(ms,ox,oy+height-slab_t-12,ox+length,oy+height-slab_t-12)
            draw_line(ms,ox,oy+height-slab_t-62,ox+length,oy+height-slab_t-62)
            draw_line(ms,ox,oy+height-slab_t-187,ox+length,oy+height-slab_t-187)
            if label=="A-A":
                js_y=oy+height-slab_t-62; center_x=ox+length/2.0; positions=[center_x]
                pos=center_x+180
                while pos<=ox+length: positions.append(pos); pos+=180
                pos=center_x-180
                while pos>=ox: positions.append(pos); pos-=180
                for px in positions: insert_block(ms,"js50",px,js_y)

# ============================================================
# ============================================================
# MGT 파일 생성 (보 없는 경우)
# ============================================================
# ============================================================
# 하중 txt 읽기
# ============================================================
def read_load_data(n):
    """삼n 시트에서 추출한 load_n.txt 읽기
    반환: {slab_DL, slab_LL, slab_WX, slab_WY, beam_DL, beam_LL, beam_WX, beam_WY}
    실패시 None
    """
    temp_dir = os.environ.get("TEMP", r"C:\Temp")
    load_path = os.path.join(temp_dir, "load_{0}.txt".format(n))
    try:
        with open(load_path, "r", encoding="mbcs") as f:
            vals = [line.strip() for line in f.readlines()]
        def to_float(v):
            try: return float(v) if v not in ("","None","") else 0.0
            except: return 0.0
        keys = ["slab_DL","slab_LL","slab_WX","slab_WY",
                "beam_DL","beam_LL","beam_WX","beam_WY"]
        return {k: to_float(vals[i]) if i < len(vals) else 0.0
                for i, k in enumerate(keys)}
    except Exception as e:
        print("하중 파일 읽기 실패 ({0}): {1}".format(load_path, e))
        return None

# ============================================================
# MGT 하중 블록 생성 헬퍼
# ============================================================
def make_load_block(load_data, top_slab_nodes, top_beam_nodes=None):
    if load_data is None:
        return []

    lines = []

    # 하중케이스 선언 (*STLD)
    cases = [
        ("DL", u"\uace0\uc815\ud558\uc911", "DEAD"),
        ("LL", u"\ud65c\ud558\uc911",        "LIVE"),
        ("WX", u"\uc218\ud3c9\ud558\uc911X", "WIND"),
        ("WY", u"\uc218\ud3c9\ud558\uc911Y", "WIND"),
    ]
    lines += [""]  # 하중 블록 시작

    slab_dl = load_data["slab_DL"]
    slab_ll = load_data["slab_LL"]
    slab_wx = load_data["slab_WX"]
    slab_wy = load_data["slab_WY"]
    beam_dl = load_data.get("beam_DL", 0.0) if top_beam_nodes else 0.0
    beam_ll = load_data.get("beam_LL", 0.0) if top_beam_nodes else 0.0
    beam_wx = load_data.get("beam_WX", 0.0) if top_beam_nodes else 0.0
    beam_wy = load_data.get("beam_WY", 0.0) if top_beam_nodes else 0.0
    all_slab = list(top_slab_nodes)
    all_beam = list(top_beam_nodes) if top_beam_nodes else []

    # 고정하중
    lines += ["",
              "*USE-STLD, 고정하중",
              "",
              "*CONLOAD    ; Nodal Loads",
              "; NODE_LIST, FX, FY, FZ, MX, MY, MZ, GROUP"]
    for nid in all_slab:
        lines.append("  {0}, 0, 0, {1}, 0, 0, 0, ".format(nid, round(-slab_dl, 6)))
    for nid in all_beam:
        lines.append("  {0}, 0, 0, {1}, 0, 0, 0, ".format(nid, round(-beam_dl, 6)))
    lines += ["", "; End of data for load case [고정하중] -------------------------"]

    # 작업활하중
    lines += ["",
              "*USE-STLD, 작업활하중",
              "",
              "*CONLOAD    ; Nodal Loads",
              "; NODE_LIST, FX, FY, FZ, MX, MY, MZ, GROUP"]
    for nid in all_slab:
        lines.append("  {0}, 0, 0, {1}, 0, 0, 0, ".format(nid, round(-slab_ll, 6)))
    for nid in all_beam:
        lines.append("  {0}, 0, 0, {1}, 0, 0, 0, ".format(nid, round(-beam_ll, 6)))
    lines += ["", "; End of data for load case [작업활하중] -------------------------"]

    # 수평하중X
    lines += ["",
              "*USE-STLD, 수평하중X",
              "",
              "*CONLOAD    ; Nodal Loads",
              "; NODE_LIST, FX, FY, FZ, MX, MY, MZ, GROUP"]
    for nid in all_slab:
        lines.append("  {0}, {1}, 0, 0, 0, 0, 0, ".format(nid, round(slab_wx, 6)))
    for nid in all_beam:
        lines.append("  {0}, {1}, 0, 0, 0, 0, 0, ".format(nid, round(beam_wx, 6)))
    lines += ["", "; End of data for load case [수평하중X] -------------------------"]

    # 수평하중Y
    lines += ["",
              "*USE-STLD, 수평하중Y",
              "",
              "*CONLOAD    ; Nodal Loads",
              "; NODE_LIST, FX, FY, FZ, MX, MY, MZ, GROUP"]
    for nid in all_slab:
        lines.append("  {0}, 0, {1}, 0, 0, 0, 0, ".format(nid, round(slab_wy, 6)))
    for nid in all_beam:
        lines.append("  {0}, 0, {1}, 0, 0, 0, 0, ".format(nid, round(beam_wy, 6)))
    lines += ["", "; End of data for load case [수평하중Y] -------------------------"]

    return lines


def generate_mgt(filepath, aa_coords, bb_coords, sec, load_data=None):
    jack=sec["jack"]; n_p17=sec["n_p17"]; upper=sec["upper"]; top=sec["top"]
    def mm2m(v): return round(v/1000.0, 6)
    xs=[mm2m(x) for x in aa_coords]; ys=[mm2m(y) for y in bb_coords]
    z_levels=[jack]
    for i in range(n_p17): z_levels.append(jack+(i+1)*1725)
    if upper>0: z_levels.append(jack+n_p17*1725+upper)
    z_levels.append(jack+n_p17*1725+upper+top)
    zs=[mm2m(z) for z in z_levels]
    nx,ny,nz=len(xs),len(ys),len(zs)
    lines=["*NODE    ; Nodes","; iNO, X, Y, Z"]
    node_id=1; node_map={}
    for yi,y in enumerate(ys):
        for xi,x in enumerate(xs):
            lines.append("{0}, {1}, {2}, 0.0".format(node_id,x,y))
            node_map[("floor",xi,yi)]=node_id; node_id+=1
    for zi,z in enumerate(zs):
        for yi,y in enumerate(ys):
            for xi,x in enumerate(xs):
                lines.append("{0}, {1}, {2}, {3}".format(node_id,x,y,z))
                node_map[(zi,xi,yi)]=node_id; node_id+=1
    lines+=["","*ELEMENT    ; Elements",
            "; iEL, TYPE, iMAT, iPRO, iN1, iN2, ANGLE, iSUB, EXVAL, iOPT(EXVAL2)"]
    el_id=1; release_els=[]
    for yi in range(ny):
        for xi in range(nx):
            n1=node_map[("floor",xi,yi)]; n2=node_map[(0,xi,yi)]
            lines.append("{0}, BEAM  ,    2,     6,    {1},    {2},    0".format(el_id,n1,n2)); el_id+=1
    for zi in range(nz-1):
        for yi in range(ny):
            for xi in range(nx):
                n1=node_map[(zi,xi,yi)]; n2=node_map[(zi+1,xi,yi)]
                ipro = 6 if zi == nz-2 else 1
                lines.append("{0}, BEAM  ,    1,     {1},    {2},    {3},    0".format(el_id,ipro,n1,n2)); el_id+=1
    for zi in range(nz-1):
        for yi in range(ny):
            for xi in range(nx-1):
                n1=node_map[(zi,xi,yi)]; n2=node_map[(zi,xi+1,yi)]
                lines.append("{0}, BEAM  ,    2,     2,    {1},    {2},    0".format(el_id,n1,n2))
                release_els.append(el_id); el_id+=1
    for zi in range(nz-1):
        for xi in range(nx):
            for yi in range(ny-1):
                n1=node_map[(zi,xi,yi)]; n2=node_map[(zi,xi,yi+1)]
                lines.append("{0}, BEAM  ,    2,     2,    {1},    {2},    0".format(el_id,n1,n2))
                release_els.append(el_id); el_id+=1
    brace_levels=[]
    for zi in range(nz-1):
        v_h=1725 if zi<n_p17 else upper
        if v_h>=863: brace_levels.append(zi)
    for zi in brace_levels:
        side_idx=0
        for xi in range(nx-1):
            if side_idx%4==0:
                for yi in range(ny):
                    n1=node_map[(zi,xi,yi)]; n2=node_map[(zi+1,xi+1,yi)]
                    lines.append("{0}, BEAM  ,    2,     3,    {1},    {2},    0".format(el_id,n1,n2))
                    release_els.append(el_id); el_id+=1
            elif side_idx%4==2:
                for yi in range(ny):
                    n1=node_map[(zi,xi+1,yi)]; n2=node_map[(zi+1,xi,yi)]
                    lines.append("{0}, BEAM  ,    2,     3,    {1},    {2},    0".format(el_id,n1,n2))
                    release_els.append(el_id); el_id+=1
            side_idx+=1
    for zi in brace_levels:
        side_idx=0
        for yi in range(ny-1):
            if side_idx%4==0:
                for xi in range(nx):
                    n1=node_map[(zi,xi,yi)]; n2=node_map[(zi+1,xi,yi+1)]
                    lines.append("{0}, BEAM  ,    2,     3,    {1},    {2},    0".format(el_id,n1,n2))
                    release_els.append(el_id); el_id+=1
            elif side_idx%4==2:
                for xi in range(nx):
                    n1=node_map[(zi,xi,yi+1)]; n2=node_map[(zi+1,xi,yi)]
                    lines.append("{0}, BEAM  ,    2,     3,    {1},    {2},    0".format(el_id,n1,n2))
                    release_els.append(el_id); el_id+=1
            side_idx+=1
    lines+=["","*CONSTRAINT","; NODE_LIST, CONST, GROUP"]
    for yi in range(ny):
        for xi in range(nx):
            lines.append("{0}, 111000".format(node_map[("floor",xi,yi)]))
    lines+=["","*FRAME-RLS",
            "; ELEM_LIST, bVALUE, FLAG-i, Fxi, Fyi, Fzi, Mxi, Myi, Mzi",
            ";                    FLAG-j, Fxj, Fyj, Fzj, Mxj, Myj, Mzj, GROUP"]
    for el in release_els:
        lines.append("   {0},  NO, 000011, 0, 0, 0, 0, 0.1, 0.1".format(el))
        lines.append("             000011, 0, 0, 0, 0, 0.1, 0.1, ")
    # 하중 블록 추가
    if load_data is not None:
        # 슬래브 최상단 절점: zi=nz-1 레벨
        top_slab = [node_map[(nz-1, xi, yi)] for yi in range(ny) for xi in range(nx)]
        lines += make_load_block(load_data, top_slab, None)
    with open(filepath,"w",encoding="utf-8") as f: f.write("\n".join(lines))
    print("MGT 생성: {0}, 노드:{1}, 부재:{2}".format(filepath,node_id-1,el_id-1))

# ============================================================
# MGT 파일 생성 (보 있는 경우)
# ============================================================
def generate_mgt_beam(filepath, left_coords, beam_coords, right_coords,
                      bb_coords, sec_slab, sec_beam, load_data=None, is_deck=False, brace_map=None):
    def mm2m(v): return round(v/1000.0, 6)
    jack=sec_slab["jack"]
    n_slab=sec_slab["n_p17"]; upper_slab=sec_slab["upper"]; top_slab=sec_slab["top"]
    n_beam=sec_beam["n_p17"]; upper_beam=sec_beam["upper"]; top_beam=sec_beam["top"]
    z_slab=[jack]
    for i in range(n_slab): z_slab.append(jack+(i+1)*1725)
    if upper_slab>0: z_slab.append(jack+n_slab*1725+upper_slab)
    z_slab.append(jack+n_slab*1725+upper_slab+top_slab)
    z_beam=[jack]
    for i in range(n_beam): z_beam.append(jack+(i+1)*1725)
    if upper_beam>0: z_beam.append(jack+n_beam*1725+upper_beam)
    z_beam.append(jack+n_beam*1725+upper_beam+top_beam)
    beam_x=[mm2m(x) for x in beam_coords]
    ys=[mm2m(y) for y in bb_coords]
    zs_slab=[mm2m(z) for z in z_slab]; zs_beam=[mm2m(z) for z in z_beam]
    left_xs=[mm2m(x) for x in left_coords]; right_xs=[mm2m(x) for x in right_coords]
    nxl=len(left_xs); nxr=len(right_xs); nxb=len(beam_x)
    ny=len(ys); nzs=len(zs_slab); nzb=len(zs_beam)
    lines=["*NODE    ; Nodes","; iNO, X, Y, Z"]
    node_id=1; node_map={}
    for yi,y in enumerate(ys):
        for xi,x in enumerate(left_xs):
            lines.append("{0}, {1}, {2}, 0.0".format(node_id,x,y))
            node_map[("fl_left",xi,yi)]=node_id; node_id+=1
    for yi,y in enumerate(ys):
        for xi,x in enumerate(beam_x):
            lines.append("{0}, {1}, {2}, 0.0".format(node_id,x,y))
            node_map[("fl_beam",xi,yi)]=node_id; node_id+=1
    for yi,y in enumerate(ys):
        for xi,x in enumerate(right_xs):
            lines.append("{0}, {1}, {2}, 0.0".format(node_id,x,y))
            node_map[("fl_right",xi,yi)]=node_id; node_id+=1
    for zi,z in enumerate(zs_slab):
        for yi,y in enumerate(ys):
            for xi,x in enumerate(left_xs):
                lines.append("{0}, {1}, {2}, {3}".format(node_id,x,y,z))
                node_map[("sl_left",zi,xi,yi)]=node_id; node_id+=1
        for yi,y in enumerate(ys):
            for xi,x in enumerate(right_xs):
                lines.append("{0}, {1}, {2}, {3}".format(node_id,x,y,z))
                node_map[("sl_right",zi,xi,yi)]=node_id; node_id+=1
    for zi,z in enumerate(zs_beam):
        for yi,y in enumerate(ys):
            for xi,x in enumerate(beam_x):
                lines.append("{0}, {1}, {2}, {3}".format(node_id,x,y,z))
                node_map[("bm",zi,xi,yi)]=node_id; node_id+=1
    lines+=["","*ELEMENT    ; Elements",
            "; iEL, TYPE, iMAT, iPRO, iN1, iN2, ANGLE, iSUB, EXVAL, iOPT(EXVAL2)"]
    el_id=1; release_els=[]
    for yi in range(ny):
        for xi in range(nxl):
            n1=node_map[("fl_left",xi,yi)]; n2=node_map[("sl_left",0,xi,yi)]
            lines.append("{0}, BEAM  ,    2,     6,    {1},    {2},    0".format(el_id,n1,n2)); el_id+=1
        for xi in range(nxr):
            n1=node_map[("fl_right",xi,yi)]; n2=node_map[("sl_right",0,xi,yi)]
            lines.append("{0}, BEAM  ,    2,     6,    {1},    {2},    0".format(el_id,n1,n2)); el_id+=1
    for yi in range(ny):
        for xi in range(nxb):
            n1=node_map[("fl_beam",xi,yi)]; n2=node_map[("bm",0,xi,yi)]
            lines.append("{0}, BEAM  ,    2,     6,    {1},    {2},    0".format(el_id,n1,n2)); el_id+=1
    for zi in range(nzs-1):
        for yi in range(ny):
            for xi in range(nxl):
                n1=node_map[("sl_left",zi,xi,yi)]; n2=node_map[("sl_left",zi+1,xi,yi)]
                ipro = 6 if zi == nzs-2 else 1
                lines.append("{0}, BEAM  ,    1,     {1},    {2},    {3},    0".format(el_id,ipro,n1,n2)); el_id+=1
            for xi in range(nxr):
                n1=node_map[("sl_right",zi,xi,yi)]; n2=node_map[("sl_right",zi+1,xi,yi)]
                ipro = 6 if zi == nzs-2 else 1
                lines.append("{0}, BEAM  ,    1,     {1},    {2},    {3},    0".format(el_id,ipro,n1,n2)); el_id+=1
    for zi in range(nzb-1):
        for yi in range(ny):
            for xi in range(nxb):
                n1=node_map[("bm",zi,xi,yi)]; n2=node_map[("bm",zi+1,xi,yi)]
                ipro = 6 if zi == nzb-2 else 1
                lines.append("{0}, BEAM  ,    1,     {1},    {2},    {3},    0".format(el_id,ipro,n1,n2)); el_id+=1
    for zi in range(nzs-1):
        for yi in range(ny):
            for xi in range(nxl-1):
                n1=node_map[("sl_left",zi,xi,yi)]; n2=node_map[("sl_left",zi,xi+1,yi)]
                lines.append("{0}, BEAM  ,    2,     2,    {1},    {2},    0".format(el_id,n1,n2))
                release_els.append(el_id); el_id+=1
    for zi in range(nzs-1):
        for yi in range(ny):
            for xi in range(nxr-1):
                n1=node_map[("sl_right",zi,xi,yi)]; n2=node_map[("sl_right",zi,xi+1,yi)]
                lines.append("{0}, BEAM  ,    2,     2,    {1},    {2},    0".format(el_id,n1,n2))
                release_els.append(el_id); el_id+=1
    for zi in range(nzs-1):
        for xi in range(nxl):
            for yi in range(ny-1):
                n1=node_map[("sl_left",zi,xi,yi)]; n2=node_map[("sl_left",zi,xi,yi+1)]
                lines.append("{0}, BEAM  ,    2,     2,    {1},    {2},    0".format(el_id,n1,n2))
                release_els.append(el_id); el_id+=1
    for zi in range(nzs-1):
        for xi in range(nxr):
            for yi in range(ny-1):
                n1=node_map[("sl_right",zi,xi,yi)]; n2=node_map[("sl_right",zi,xi,yi+1)]
                lines.append("{0}, BEAM  ,    2,     2,    {1},    {2},    0".format(el_id,n1,n2))
                release_els.append(el_id); el_id+=1
    for zi in range(nzb-1):
        for xi in range(nxb):
            for yi in range(ny-1):
                n1=node_map[("bm",zi,xi,yi)]; n2=node_map[("bm",zi,xi,yi+1)]
                lines.append("{0}, BEAM  ,    2,     2,    {1},    {2},    0".format(el_id,n1,n2))
                release_els.append(el_id); el_id+=1
    for zi in range(nzb-1):
        for yi in range(ny):
            for bxi in range(nxb-1):
                n1=node_map[("bm",zi,bxi,yi)]; n2=node_map[("bm",zi,bxi+1,yi)]
                lines.append("{0}, BEAM  ,    2,     2,    {1},    {2},    0".format(el_id,n1,n2))
                release_els.append(el_id); el_id+=1
    common_nz=min(nzs,nzb)-1
    for zi in range(common_nz):
        for yi in range(ny):
            n1=node_map[("sl_left",zi,nxl-1,yi)]; n2=node_map[("bm",zi,0,yi)]
            lines.append("{0}, BEAM  ,    2,     2,    {1},    {2},    0".format(el_id,n1,n2))
            release_els.append(el_id); el_id+=1
            n1=node_map[("bm",zi,nxb-1,yi)]; n2=node_map[("sl_right",zi,0,yi)]
            lines.append("{0}, BEAM  ,    2,     2,    {1},    {2},    0".format(el_id,n1,n2))
            release_els.append(el_id); el_id+=1
    brace_levels_slab=[]
    for zi in range(nzs-1):
        v_h=1725 if zi<n_slab else (upper_slab if zi==n_slab and upper_slab>0 else 0)
        if v_h>=863: brace_levels_slab.append(zi)
    for zi in brace_levels_slab:
        for xi in range(nxl-1):
            side_idx=nxl-2-xi
            for yi in range(ny):
                if side_idx%4==0:
                    n1=node_map[("sl_left",zi,xi,yi)]; n2=node_map[("sl_left",zi+1,xi+1,yi)]
                    lines.append("{0}, BEAM  ,    2,     3,    {1},    {2},    0".format(el_id,n1,n2))
                    release_els.append(el_id); el_id+=1
                elif side_idx%4==2:
                    n1=node_map[("sl_left",zi,xi+1,yi)]; n2=node_map[("sl_left",zi+1,xi,yi)]
                    lines.append("{0}, BEAM  ,    2,     3,    {1},    {2},    0".format(el_id,n1,n2))
                    release_els.append(el_id); el_id+=1
    for zi in brace_levels_slab:
        for xi in range(nxr-1):
            side_idx=xi
            for yi in range(ny):
                if side_idx%4==0:
                    n1=node_map[("sl_right",zi,xi+1,yi)]; n2=node_map[("sl_right",zi+1,xi,yi)]
                    lines.append("{0}, BEAM  ,    2,     3,    {1},    {2},    0".format(el_id,n1,n2))
                    release_els.append(el_id); el_id+=1
                elif side_idx%4==2:
                    n1=node_map[("sl_right",zi,xi,yi)]; n2=node_map[("sl_right",zi+1,xi+1,yi)]
                    lines.append("{0}, BEAM  ,    2,     3,    {1},    {2},    0".format(el_id,n1,n2))
                    release_els.append(el_id); el_id+=1
    brace_levels_beam=[]
    for zi in range(nzb-1):
        v_h=1725 if zi<n_beam else (upper_beam if zi==n_beam and upper_beam>0 else 0)
        if v_h>=863: brace_levels_beam.append(zi)
    # 보 하부 X방향 가새 (구간별, side_idx 기준)
    for zi in brace_levels_beam:
        for yi in range(ny):
            for xi in range(nxb-1):
                side_idx = xi  # 보쪽 첫칸=0
                if side_idx%4==0:
                    n1=node_map[("bm",zi,xi,yi)]; n2=node_map[("bm",zi+1,xi+1,yi)]
                elif side_idx%4==2:
                    n1=node_map[("bm",zi,xi+1,yi)]; n2=node_map[("bm",zi+1,xi,yi)]
                else:
                    continue
                lines.append("{0}, BEAM  ,    2,     3,    {1},    {2},    0".format(el_id,n1,n2))
                release_els.append(el_id); el_id+=1
    for zi in brace_levels_beam:
        side_idx=0
        for yi in range(ny-1):
            if side_idx%4==0:
                for xi in range(nxb):
                    n1=node_map[("bm",zi,xi,yi)]; n2=node_map[("bm",zi+1,xi,yi+1)]
                    lines.append("{0}, BEAM  ,    2,     3,    {1},    {2},    0".format(el_id,n1,n2))
                    release_els.append(el_id); el_id+=1
            elif side_idx%4==2:
                for xi in range(nxb):
                    n1=node_map[("bm",zi,xi,yi+1)]; n2=node_map[("bm",zi+1,xi,yi)]
                    lines.append("{0}, BEAM  ,    2,     3,    {1},    {2},    0".format(el_id,n1,n2))
                    release_els.append(el_id); el_id+=1
            side_idx+=1
    for zi in brace_levels_slab:
        for yi in range(ny-1):
            side_idx=yi
            for xi in range(nxl):
                if side_idx%4==0:
                    n1=node_map[("sl_left",zi,xi,yi)]; n2=node_map[("sl_left",zi+1,xi,yi+1)]
                    lines.append("{0}, BEAM  ,    2,     3,    {1},    {2},    0".format(el_id,n1,n2))
                    release_els.append(el_id); el_id+=1
                elif side_idx%4==2:
                    n1=node_map[("sl_left",zi,xi,yi+1)]; n2=node_map[("sl_left",zi+1,xi,yi)]
                    lines.append("{0}, BEAM  ,    2,     3,    {1},    {2},    0".format(el_id,n1,n2))
                    release_els.append(el_id); el_id+=1
    for zi in brace_levels_slab:
        for yi in range(ny-1):
            side_idx=yi
            for xi in range(nxr):
                if side_idx%4==0:
                    n1=node_map[("sl_right",zi,xi,yi)]; n2=node_map[("sl_right",zi+1,xi,yi+1)]
                    lines.append("{0}, BEAM  ,    2,     3,    {1},    {2},    0".format(el_id,n1,n2))
                    release_els.append(el_id); el_id+=1
                elif side_idx%4==2:
                    n1=node_map[("sl_right",zi,xi,yi+1)]; n2=node_map[("sl_right",zi+1,xi,yi)]
                    lines.append("{0}, BEAM  ,    2,     3,    {1},    {2},    0".format(el_id,n1,n2))
                    release_els.append(el_id); el_id+=1
            side_idx+=1

    # ── 데크 경계 가새 ──
    # 위 브레이스 로직은 "그룹 내부"(sl_left끼리, bm끼리, sl_right끼리) 인접 칸
    # 쌍(range(nxl-1) 등)에만 대각 가새를 만든다. 그런데 데크는 좌우 확장 수직재가
    # 각각 1개(nxl=nxr=1)라 그룹 내부 가새가 아예 생기지 않고, 실제 도면에서
    # 가새가 있는 자리(확장 수직재 ↔ 보 첫 칸, 보 마지막 칸 ↔ 확장 수직재, 즉
    # sl_left/bm 경계와 bm/sl_right 경계)는 어느 그룹 내부 루프에도 안 걸려서
    # 통째로 빠져 있었다. 도면의 brace_map(첫 칸='l', 마지막 칸='r' 고정)과
    # 동일한 규칙으로 경계를 넘는 가새를 여기서 별도로 추가한다.
    if is_deck and brace_map:
        left_side = brace_map[0] if len(brace_map) > 0 else None
        if left_side in ('l', 'r'):
            for zi in brace_levels_slab:
                for yi in range(ny):
                    if left_side == 'l':
                        n1 = node_map[("sl_left", zi, nxl-1, yi)]
                        n2 = node_map[("bm", zi+1, 0, yi)]
                    else:
                        n1 = node_map[("sl_left", zi+1, nxl-1, yi)]
                        n2 = node_map[("bm", zi, 0, yi)]
                    lines.append("{0}, BEAM  ,    2,     3,    {1},    {2},    0".format(el_id,n1,n2))
                    release_els.append(el_id); el_id+=1
        right_side = brace_map[-1] if len(brace_map) > 0 else None
        if right_side in ('l', 'r'):
            for zi in brace_levels_beam:
                for yi in range(ny):
                    if right_side == 'l':
                        n1 = node_map[("bm", zi, nxb-1, yi)]
                        n2 = node_map[("sl_right", zi+1, 0, yi)]
                    else:
                        n1 = node_map[("bm", zi+1, nxb-1, yi)]
                        n2 = node_map[("sl_right", zi, 0, yi)]
                    lines.append("{0}, BEAM  ,    2,     3,    {1},    {2},    0".format(el_id,n1,n2))
                    release_els.append(el_id); el_id+=1

    lines+=["","*CONSTRAINT","; NODE_LIST, CONST, GROUP"]
    for yi in range(ny):
        for xi in range(nxl): lines.append("{0}, 111000".format(node_map[("fl_left",xi,yi)]))
        for xi in range(nxb): lines.append("{0}, 111000".format(node_map[("fl_beam",xi,yi)]))
        for xi in range(nxr): lines.append("{0}, 111000".format(node_map[("fl_right",xi,yi)]))
    lines+=["","*FRAME-RLS",
            "; ELEM_LIST, bVALUE, FLAG-i, Fxi, Fyi, Fzi, Mxi, Myi, Mzi",
            ";                    FLAG-j, Fxj, Fyj, Fzj, Mxj, Myj, Mzj, GROUP"]
    for el in release_els:
        lines.append("   {0},  NO, 000011, 0, 0, 0, 0, 0.1, 0.1".format(el))
        lines.append("             000011, 0, 0, 0, 0, 0.1, 0.1, ")
    # 하중 블록 추가
    if load_data is not None:
        # 슬래브 최상단: sl_left/sl_right zi=nzs-1
        # 데크 모드: 슬래브를 안 받치고 보만 받치므로 슬래브 하중은 적재하지 않음
        top_slab_nodes = []
        if not is_deck:
            for yi in range(ny):
                for xi in range(nxl): top_slab_nodes.append(node_map[("sl_left", nzs-1, xi, yi)])
                for xi in range(nxr): top_slab_nodes.append(node_map[("sl_right", nzs-1, xi, yi)])
        # 보 최상단: bm zi=nzb-1
        top_beam_nodes = [node_map[("bm", nzb-1, xi, yi)]
                          for yi in range(ny) for xi in range(nxb)]
        lines += make_load_block(load_data, top_slab_nodes, top_beam_nodes)
    with open(filepath,"w",encoding="utf-8") as f: f.write("\n".join(lines))
    print("MGT(보) 생성: {0}, 노드:{1}, 부재:{2}".format(filepath,node_id-1,el_id-1))

# ============================================================
# ZWCAD 도면 생성 (단면별)
# ============================================================
def draw_dongbari(ms, ox, oy, db, mgt_path, dan_idx=None):
    """단면 하나의 동바리 도면 생성. 사용된 전체 폭 반환"""
    # 계단실 모드 분기
    if db.get("stair_mode"):
        return draw_dongbari_stair(ms, ox, oy, db, mgt_path, dan_idx=dan_idx)

    ls   = float(db["ls"]); hl  = float(db["hl"])
    ys   = float(db["ys"]); hy  = float(db["hy"])
    h    = float(db["h"]);  st  = float(db["st"])
    has_beam = db["has_beam"]
    is_deck  = db.get("is_deck", False)
    load_data = read_load_data(dan_idx) if dan_idx else None

    if has_beam:
        rs       = float(db["rs"]); beam_w  = float(db["beam_w"])
        beam_h   = float(db["beam_h"]); beam_gap = float(db["beam_gap"])
        total_ls = ls + beam_w + rs
        beam_result = calc_spacing_with_beam(ls,rs,beam_w,beam_gap,hl)
        if beam_result[0] is None:
            _n_txt = u"{0}\ubc88".format(dan_idx) if dan_idx else u"?"
            _reason = (u"\ub370\ud06c(beam_gap=1219 \uac15\uc81c)"
                       if is_deck else u"\uc77c\ubc18 \ubcf4")
            _half = get_beam_vert_count(beam_w)
            _half_len = (_half - 1) * 609.0 / 2.0
            print(u"[\ub3c4\uba74 \uc0dd\uc131 \uc2e4\ud328] {0} \ub2e8\uba74: X\ubc29\ud5a5 \ubc30\uce58 \uacc4\uc0b0 \uc2e4\ud328 ({1})\n"
                  u"  LS={2}, RS={3}, \ubcf4\ud3ed={4}, beam_gap={5}, \ubcf4 \ud558\ubd80 \ubc18\ud3ed={6:.1f}\n"
                  u"  → LS/RS \uac00 (beam_gap + \ubcf4\ud558\ubd80\ubc18\ud3ed - \ubcf4\ud3ed/2) \ubcf4\ub2e4 \ucef4\ub2c8\ub2e4. "
                  u"LS \ub610\ub294 RS\ub97c \ub298\ub9ac\uc138\uc694.".format(
                      _n_txt, _reason, ls, rs, beam_w, beam_gap, _half_len))
            try:
                messagebox.showwarning(
                    u"\ub3c4\uba74 \uc0dd\uc131 \uac74\ub108\ub700",
                    u"{0} \ub2e8\uba74: X\ubc29\ud5a5 \ubc30\uce58 \uacc4\uc0b0\uc774 \uc2e4\ud328\ud574 "
                    u"\ub3c4\uba74/MGT\uac00 \uc0dd\uc131\ub418\uc9c0 \uc54a\uc558\uc2b5\ub2c8\ub2e4.\n\n"
                    u"LS={1:.0f}, RS={2:.0f}, \ubcf4\ud3ed={3:.0f}, beam_gap={4:.0f}\n"
                    u"({5})\n\n"
                    u"LS \ub610\ub294 RS \uac12\uc744 \ub298\ub9ac\uba74 \ud574\uacb0\ub420 \uc218 \uc788\uc2b5\ub2c8\ub2e4.".format(
                        _n_txt, ls, rs, beam_w, beam_gap, _reason))
            except Exception:
                pass
            return 0
        left_gap,aa_coords,aa_spacings,left_sp,right_sp,right_gap,beam_half = beam_result
        bb_gap,bb_coords = get_coords(ys,hy)
        _,bb_spacings    = calc_spacing(ys,hy)
        _jack_user = int(db["jack_user"]) if db.get("jack_user") else None
        sec_slab,sec_beam = calc_section_pair(h,st,beam_h,jack_user=_jack_user)
        if sec_slab is None:
            _n_txt = u"{0}\ubc88".format(dan_idx) if dan_idx else u"?"
            print(u"[\ub3c4\uba74 \uc0dd\uc131 \uc2e4\ud328] {0} \ub2e8\uba74: \ub2e8\uba74(\uc7ad/P17/\uc720\ud5e4\ub4dc) \uacc4\uc0b0 \uc2e4\ud328\n"
                  u"  \uce35\uace0(h)={1}, \uc2ac\ub798\ube0c\ub450\uaed8(st)={2}, \ubcf4\ub192\uc774={3}, jack_user={4}\n"
                  u"  → \uc774 \uc870\ud569\uc73c\ub85c\ub294 \uc7ad(190~400)+P17(1725\ub2e8\uc704)+\uc720\ud5e4\ub4dc(280~400) "
                  u"\uc870\ud569\uc744 \ucc3e\uc744 \uc218 \uc5c6\uc2b5\ub2c8\ub2e4. \uce35\uace0/\uc2ac\ub798\ube0c\ub450\uaed8/\uc7ad\uac12\uc744 \ud655\uc778\ud558\uc138\uc694.".format(
                      _n_txt, h, st, beam_h, _jack_user))
            try:
                messagebox.showwarning(
                    u"\ub3c4\uba74 \uc0dd\uc131 \uac74\ub108\ub700",
                    u"{0} \ub2e8\uba74: \ub2e8\uba74(\uc7ad/P17/\uc720\ud5e4\ub4dc) \uacc4\uc0b0\uc774 \uc2e4\ud328\ud574 "
                    u"\ub3c4\uba74/MGT\uac00 \uc0dd\uc131\ub418\uc9c0 \uc54a\uc558\uc2b5\ub2c8\ub2e4.\n\n"
                    u"\uce35\uace0={1:.0f}, \uc2ac\ub798\ube0c\ub450\uaed8={2:.0f}, \ubcf4\ub192\uc774={3:.0f}, "
                    u"jack_user={4}\n\n"
                    u"\uce35\uace0/\uc2ac\ub798\ube0c\ub450\uaed8/\uc7ad\uac12 \uc870\ud569\uc744 \ud655\uc778\ud574\uc8fc\uc138\uc694.".format(
                        _n_txt, h, st, beam_h, _jack_user))
            except Exception:
                pass
            return 0

        plan_ox    = ox + ls + beam_w/2.0
        plan_total = total_ls
        plan_left_end = ox

        left_coords  = [c for c in aa_coords if c < -beam_half]
        _nvert = get_beam_vert_count(beam_w)
        beam_coords  = [-beam_half + k*609.0 for k in range(_nvert)]
        right_coords = [c for c in aa_coords if c > +beam_half]

        deck_coords = None; deck_spacings = None; brace_map = None
        if is_deck and sec_beam:
            # 데크: 보를 받치는 수직재와 동일한 배치(sec_beam, 가새 포함)로
            # 보 양옆에 beam_gap(1219 또는 914, 사용자 선택) 간격 수직재를 1개씩 추가한다.
            _deck_ext = beam_gap
            ext_left  = beam_coords[0]  - _deck_ext
            ext_right = beam_coords[-1] + _deck_ext
            deck_coords   = [ext_left] + beam_coords + [ext_right]
            deck_spacings = [int(_deck_ext)] + [609]*(_nvert-1) + [int(_deck_ext)]
            # 가새 규칙: 왼쪽=L 고정, 오른쪽=R 고정,
            # 가운데 609구간(개수는 보폭에 따라 다름)은 %4 패턴: 0=L,1=없음,2=R,3=없음 반복
            def _m4(idx):
                r = idx % 4
                if r == 0: return 'l'
                if r == 2: return 'r'
                return None
            n_609 = _nvert - 1
            middle_map = [_m4(k) for k in range(n_609)]
            brace_map = ['l'] + middle_map + ['r']

        if is_deck and deck_coords is not None:
            draw_plan_deck(ms,plan_ox,oy,deck_coords,deck_spacings,brace_map,
                           bb_gap,bb_coords,bb_spacings,ls,rs,beam_w,ys)
            _deck_gap = deck_coords[0] + (ls + beam_w/2.0)  # plan_ox 기준 좌측 끝까지 거리
            draw_dims_plan(ms,plan_left_end,oy,_deck_gap,[c+ls+beam_w/2.0 for c in deck_coords],deck_spacings,"x",plan_total,ys,gap_off=600)
        else:
            draw_plan_beam(ms,plan_ox,oy,aa_coords,aa_spacings,bb_gap,bb_coords,bb_spacings,
                           ls,rs,beam_w,ys,left_sp,right_sp,left_gap,right_gap,beam_gap,sec_beam,beam_half)
            draw_dims_plan(ms,plan_left_end,oy,left_gap,[c+ls+beam_w/2.0 for c in aa_coords],aa_spacings,"x",plan_total,ys)
        draw_dims_plan(ms,plan_left_end,oy,bb_gap,bb_coords,bb_spacings,"y",ys,ys)
        draw_plan_markers_beam(ms,plan_left_end,oy,plan_total,ys)

        plan_right_end = ox + plan_total
        outline_ox = plan_right_end + 5000
        sec_ox     = outline_ox + ls + beam_w/2.0

        if is_deck:
            # 데크: 슬래브는 안 받치되, 보를 받치는 수직재와 동일한 배치(sec_beam, 가새 포함)로
            # 보 양옆에 1219 간격 수직재를 1개씩 추가한다.
            if sec_beam and deck_coords is not None:
                draw_section(ms,sec_ox,oy,sec_beam,deck_coords,deck_spacings,"A-A",brace_start="l",is_beam=True,brace_map=brace_map,no_cap_coords=[deck_coords[0],deck_coords[-1]])
        else:
            draw_section(ms,sec_ox,oy,sec_slab,left_coords,left_sp,"A-A",brace_start="left")
            if sec_beam:
                beam_spacings=[609]*(_nvert-1)
                draw_section(ms,sec_ox,oy,sec_beam,beam_coords,beam_spacings,"A-A",brace_start="l",is_beam=True)
            draw_section(ms,sec_ox,oy,sec_slab,right_coords,right_sp,"A-A",brace_start="right")
        _upper_beam = sec_beam["upper"] if sec_beam else 0
        if not is_deck:
            draw_beam_connect(ms,sec_ox,oy,sec_beam if sec_beam else sec_slab,
                              left_coords[-1],right_coords[0],beam_gap,_upper_beam,beam_half,is_deck=is_deck)
        draw_section_outline(ms,outline_ox,oy,plan_total,h,st,"A-A",has_beam=True,beam_x=ls,beam_w=beam_w,beam_h=beam_h,is_deck=is_deck)
        _dim_st_aa = beam_h if is_deck else st
        _dim_sec_aa = sec_beam if (is_deck and sec_beam) else sec_slab
        if is_deck and deck_coords is not None:
            _deck_gap = deck_coords[0] + (ls + beam_w/2.0)
            draw_dims_section(ms,outline_ox,oy,_deck_gap,[c+ls+beam_w/2.0 for c in deck_coords],deck_spacings,plan_total,h,_dim_st_aa,_dim_sec_aa,gap_off=600,beam_gap=0)
        else:
            draw_dims_section(ms,outline_ox,oy,left_gap,[c+ls+beam_w/2.0 for c in aa_coords],aa_spacings,plan_total,h,_dim_st_aa,_dim_sec_aa,gap_off=300,beam_gap=beam_gap)
        # A-A 단면도 ss블록 (보 있는 경우, 데크는 슬래브측 ss블록 생략)
        if not is_deck:
            draw_section_ss_blocks(ms,sec_ox,oy,sec_slab,left_coords,left_sp,
                                   has_beam=True, sec_beam=sec_beam,
                                   beam_left_x=beam_coords[0],
                                   beam_h=beam_h, beam_gap=beam_gap, beam_half=beam_half,
                                   outline_ox=outline_ox, height=h, ls=ls, beam_w=beam_w)

        sec_ox2 = outline_ox + plan_total + 5000
        if is_deck:
            # 데크: B-B가 슬래브 구간이 아니라 "보 하부를 받치는 Y방향"이 됨
            # -> 보 단면(sec_beam) 사용, 유헤드는 _uha로 강제
            _sec_bb = sec_beam if sec_beam else sec_slab
            draw_section(ms,sec_ox2,oy,_sec_bb,bb_coords,bb_spacings,"B-B",force_uha=True)
            draw_section_outline(ms,sec_ox2,oy,ys,h,st,"B-B",is_deck=True,beam_h=beam_h)
            draw_dims_section(ms,sec_ox2,oy,bb_gap,bb_coords,bb_spacings,ys,h,beam_h,_sec_bb)
            draw_section_ss_blocks(ms,sec_ox2,oy,_sec_bb,bb_coords,bb_spacings)
        else:
            draw_section(ms,sec_ox2,oy,sec_slab,bb_coords,bb_spacings,"B-B")
            draw_section_outline(ms,sec_ox2,oy,ys,h,st,"B-B")
            draw_dims_section(ms,sec_ox2,oy,bb_gap,bb_coords,bb_spacings,ys,h,st,sec_slab)
            # B-B 단면도 ss블록 (B-B는 Y방향 단면 → 보 없음으로 처리)
            draw_section_ss_blocks(ms,sec_ox2,oy,sec_slab,bb_coords,bb_spacings)

        # 데크: MGT도 도면(draw_plan_deck/draw_section)과 동일한 구조로 모델링.
        # 도면은 실제로 존재하지 않는 중간 슬래브 지지 수직재(left_coords/right_coords)를
        # 안 그리고, 양옆 확장 수직재(ext_left/ext_right) 1개씩 + 보 하부(beam_coords)만
        # 그리며, 확장 수직재도 sec_slab이 아니라 sec_beam(잭/P17/유헤드) 구성을 쓴다.
        # 기존에는 MGT가 이걸 안 맞추고 left_coords/right_coords(다수 개) + sec_slab
        # 구성으로 모델링해서 도면과 구조모델이 어긋나 있었음 — 여기서 통일.
        if is_deck and deck_coords is not None:
            _mgt_left_coords  = [ext_left]
            _mgt_right_coords = [ext_right]
            _mgt_sec_slab = sec_beam if sec_beam else sec_slab
        else:
            _mgt_left_coords  = left_coords
            _mgt_right_coords = right_coords
            _mgt_sec_slab = sec_slab

        generate_mgt_beam(mgt_path,
                          _mgt_left_coords, beam_coords, _mgt_right_coords,
                          bb_coords, _mgt_sec_slab,
                          sec_beam if sec_beam else sec_slab,
                          load_data=read_load_data(dan_idx) if dan_idx else None,
                          is_deck=is_deck,
                          brace_map=brace_map if is_deck else None)
        total_width = plan_total + 5000 + plan_total + 5000 + ys
        return total_width

    else:
        aa_gap,aa_coords = get_coords(ls,hl)
        bb_gap,bb_coords = get_coords(ys,hy)
        _,aa_spacings    = calc_spacing(ls,hl)
        _,bb_spacings    = calc_spacing(ys,hy)
        _jack_user2 = int(db["jack_user"]) if db.get("jack_user") else None
        sec = calc_section(h,st,jack_user=_jack_user2)
        if None in [aa_coords,bb_coords,sec]:
            _n_txt = u"{0}\ubc88".format(dan_idx) if dan_idx else u"?"
            _reasons = []
            if aa_coords is None: _reasons.append(u"X\ubc29\ud5a5(LS/HL)")
            if bb_coords is None: _reasons.append(u"Y\ubc29\ud5a5(YS/HY)")
            if sec is None: _reasons.append(u"\ub2e8\uba74(\uce35\uace0/\uc2ac\ub798\ube0c\ub450\uaed8/\uc7ad)")
            _reason_txt = u", ".join(_reasons)
            print(u"[\ub3c4\uba74 \uc0dd\uc131 \uc2e4\ud328] {0} \ub2e8\uba74: {1} \uacc4\uc0b0 \uc2e4\ud328\n"
                  u"  LS={2}, HL={3}, YS={4}, HY={5}, h={6}, st={7}, jack_user={8}".format(
                      _n_txt, _reason_txt, ls, hl, ys, hy, h, st, _jack_user2))
            try:
                messagebox.showwarning(
                    u"\ub3c4\uba74 \uc0dd\uc131 \uac74\ub108\ub700",
                    u"{0} \ub2e8\uba74: {1} \uacc4\uc0b0\uc774 \uc2e4\ud328\ud574 "
                    u"\ub3c4\uba74/MGT\uac00 \uc0dd\uc131\ub418\uc9c0 \uc54a\uc558\uc2b5\ub2c8\ub2e4.\n\n"
                    u"LS={2}, HL={3}, YS={4}, HY={5}, \uce35\uace0={6}, \uc2ac\ub798\ube0c\ub450\uaed8={7}".format(
                        _n_txt, _reason_txt, ls, hl, ys, hy, h, st))
            except Exception:
                pass
            return 0

        draw_plan(ms,ox,oy,aa_gap,aa_coords,aa_spacings,bb_gap,bb_coords,bb_spacings,ls,ys)
        draw_dims_plan(ms,ox,oy,aa_gap,aa_coords,aa_spacings,"x",ls,ys)
        draw_dims_plan(ms,ox,oy,bb_gap,bb_coords,bb_spacings,"y",ys,ys)
        draw_plan_markers(ms,ox,oy,ls,ys)

        sec_ox = ox+ls+5000
        draw_section(ms,sec_ox,oy,sec,aa_coords,aa_spacings,"A-A",narrow_exception=True)
        draw_section_outline(ms,sec_ox,oy,ls,h,st,"A-A")
        draw_dims_section(ms,sec_ox,oy,aa_gap,aa_coords,aa_spacings,ls,h,st,sec)
        draw_section_ss_blocks(ms,sec_ox,oy,sec,aa_coords,aa_spacings)

        sec_ox2 = sec_ox+ls+5000
        draw_section(ms,sec_ox2,oy,sec,bb_coords,bb_spacings,"B-B",narrow_exception=True)
        draw_section_outline(ms,sec_ox2,oy,ys,h,st,"B-B")
        draw_dims_section(ms,sec_ox2,oy,bb_gap,bb_coords,bb_spacings,ys,h,st,sec)
        draw_section_ss_blocks(ms,sec_ox2,oy,sec,bb_coords,bb_spacings)

        generate_mgt(mgt_path, aa_coords, bb_coords, sec,
                     load_data=read_load_data(dan_idx) if dan_idx else None)
        total_width = ls + 5000 + ls + 5000 + ys
        return total_width

# ============================================================
# VBA 실행
# ============================================================
def get_max_spacing(db):
    """단면 하나의 X최대, Y최대 수평재 간격(mm) 반환. 계산 실패 시 None."""
    try:
        ls  = float(db["ls"]); hl = float(db["hl"])
        ys  = float(db["ys"]); hy = float(db["hy"])
        has_beam = db["has_beam"]

        if has_beam:
            rs      = float(db["rs"]); beam_w  = float(db["beam_w"])
            beam_gap= float(db["beam_gap"])
            br = calc_spacing_with_beam(ls, rs, beam_w, beam_gap, hl)
            # br = (left_gap, aa_coords, aa_spacings, left_sp, right_sp, right_gap, beam_half)
            if br[0] is None:
                x_max = None
            else:
                aa_spacings = br[2]
                x_max = int(max(aa_spacings)) if aa_spacings else None
        else:
            xr = calc_spacing(ls, hl)
            x_max = int(max(xr[1])) if xr and xr[1] else None

        yr = calc_spacing(ys, hy)
        y_max = int(max(yr[1])) if yr and yr[1] else None

        return x_max, y_max
    except Exception as e:
        print(u"[최대간격 계산 오류]: {0}".format(e))
        return None, None


def run_vba(excel_path, site1, site2, total_qty, display_qty, danmyun_data, region, dongbari_data=None):
    ao139 = site1; ao141 = site2
    macro_name = u"\ub2e8\uba74{0}\uac1c".format(display_qty)
    lines = []
    lines.append(u'Set objExcel = CreateObject("Excel.Application")')
    lines.append(u'objExcel.Visible = False')  # 데크 여부와 무관하게 항상 백그라운드 실행
    lines.append(u'objExcel.DisplayAlerts = False')  # 저장/덮어쓰기 등 확인 팝업 무인 처리
    lines.append(u'Set wb = objExcel.Workbooks.Open("{0}")'.format(excel_path))
    lines.append(u'Set ws = wb.Sheets("{0}")'.format(u"\uc774"))
    lines.append(u'ws.Range("AO139").Value = "{0}"'.format(ao139))
    lines.append(u'ws.Range("AO141").Value = "{0}"'.format(ao141))
    lines.append(u'ws.Range("AU148").Value = "{0}"'.format(region))

    # ── [수정] 단면 활성화 매크로(단면N개) 실행 전, 114셀은 데크 여부와 무관하게
    #    반드시 전부 False로 초기화해야 한다.
    #    단면N_ON은 Cells(bo_row,114)=False일 때만 행을 실제로 "활성화"(보이게)하고,
    #    True면 활성화 자체를 하지 않고 "데크 여부를 확인하세요" 메시지만 띄운 채 끝난다.
    #    즉 데크 단면이라고 해서 여기서 미리 114=True로 세팅해버리면, 그 단면은
    #    단면N개 매크로 안에서 활성화(행 보이기)조차 안 되고, 이어서 데크N을 호출해도
    #    "단면을 먼저 활성화해주세요"에 걸려 데크 적용이 실패하고 114가 다시 False로
    #    리셋된다. 데크가 2개 이상이거나 첫 단면이 아닌 경우 이 문제가 확실히 드러난다.
    #    → 활성화는 항상 114=False 상태에서 진행하고, 데크 적용(114=True)은 활성화가
    #      끝난 뒤 아래 데크N 호출 직전에만 세팅한다.
    MAX_SECTIONS = 8
    for n in range(1, MAX_SECTIONS + 1):
        bo_row = 172 + (n - 1) * 2
        lines.append(u'ws.Cells({0},114).Value = False'.format(bo_row))

    lines.append(u'objExcel.Run "{0}"'.format(macro_name))
    for i,d in enumerate(danmyun_data):
        n=i+1; slab_row=171+(n-1)*2; bo_row=172+(n-1)*2; sam_sheet=u"\uc0bc{0}".format(n)
        # 비고: 유저 입력값(또는 AI 스캔값) → AI{slab_row}/AI{bo_row}
        bigo_text = d.get("bigo", "")
        if bigo_text:
            lines.append(u'ws.Range("AI{0}").Value = "{1}"'.format(slab_row, bigo_text))
            lines.append(u'ws.Range("AI{0}").Value = "{1}"'.format(bo_row, bigo_text))
        if d["deck"]:
            lines.append(u'ws.Cells({0},114).Value = True'.format(bo_row))
            lines.append(u'ws.Cells({0},115).Value = "{1}"'.format(bo_row,d["slab"]))
            lines.append(u'objExcel.Run "\ub370\ud06c{0}"'.format(n))
            if d["bo1"] and d["bo2"]:
                lines.append(u'ws.Range("BE{0}").Value = "{1}"'.format(bo_row,d["bo1"]))
                lines.append(u'ws.Range("BH{0}").Value = "{1}"'.format(bo_row,d["bo2"]))
            deck_span = d.get("deck_span", "")
            if deck_span:
                bo_sheet = u"\ubcf4{0}".format(n)
                lines.append(u'wb.Sheets("{0}").Range("R50").Value = "{1}"'.format(bo_sheet, deck_span))
        else:
            lines.append(u'ws.Cells({0},114).Value = False'.format(bo_row))   # 이전 실행 잔여 데크체크 해제
            lines.append(u'ws.Range("BE{0}").Value = "{1}"'.format(slab_row,d["slab"]))
            if d["bo1"] and d["bo2"]:
                lines.append(u'ws.Range("BE{0}").Value = "{1}"'.format(bo_row,d["bo1"]))
                lines.append(u'ws.Range("BH{0}").Value = "{1}"'.format(bo_row,d["bo2"]))
            else:
                lines.append(u'objExcel.Run "\ub2e8\uba74{0}_\ubcf4\ud558\ubd80OFF"'.format(n))
        if d["cheungo"]:
            lines.append(u'ws.Range("BJ{0}").Value = "{1}"'.format(slab_row,d["cheungo"]))
            lines.append(u'ws.Range("BJ{0}").Value = "{1}"'.format(bo_row,d["cheungo"]))
        if not d["deck"] and not (d["bo1"] and d["bo2"]):
            if d["slx"]: lines.append(u'wb.Sheets("{0}").Range("BE22").Value = "{1}"'.format(sam_sheet,d["slx"]))
            if d["sly"]: lines.append(u'wb.Sheets("{0}").Range("BE23").Value = "{1}"'.format(sam_sheet,d["sly"]))
        elif d["deck"]:
            if d["box"]: lines.append(u'wb.Sheets("{0}").Range("BE27").Value = "{1}"'.format(sam_sheet,d["box"]))
            if d["boy"]: lines.append(u'wb.Sheets("{0}").Range("BE28").Value = "{1}"'.format(sam_sheet,d["boy"]))
        else:
            if d["slx"]: lines.append(u'wb.Sheets("{0}").Range("BE22").Value = "{1}"'.format(sam_sheet,d["slx"]))
            if d["sly"]: lines.append(u'wb.Sheets("{0}").Range("BE23").Value = "{1}"'.format(sam_sheet,d["sly"]))
            if d["box"]: lines.append(u'wb.Sheets("{0}").Range("BE27").Value = "{1}"'.format(sam_sheet,d["box"]))
            if d["boy"]: lines.append(u'wb.Sheets("{0}").Range("BE28").Value = "{1}"'.format(sam_sheet,d["boy"]))
    # ── 최대 수평재 길이 기입 ──
    # 단면 N번: slab_row=171+(N-1)*2, bo_row=172+(N-1)*2
    # 슬래브 X최대 → BT{slab_row}, Y최대 → BW{slab_row}  (보 유무 관계없이 동일)
    # 보 하부 X최대 → BT{bo_row},   Y최대 → BW{bo_row}   (보 있는 경우만)
    if dongbari_data:
        for i, db in enumerate(dongbari_data):
            n = i + 1
            slab_row = 171 + (n - 1) * 2
            bo_row   = 172 + (n - 1) * 2
            x_max, y_max = get_max_spacing(db)
            # 슬래브: X최대→BW, Y최대→BT
            if x_max is not None:
                lines.append(u'ws.Range("BW{0}").Value = {1}'.format(slab_row, x_max))
            if y_max is not None:
                lines.append(u'ws.Range("BT{0}").Value = {1}'.format(slab_row, y_max))
            # 보 있는 경우: 보 하부 간격도 별도 계산
            if db["has_beam"]:
                try:
                    ys  = float(db["ys"]); hy = float(db["hy"])
                    # 보 하부 X: beam_inner_sp 최대값은 보 폭 무관하게 항상 609
                    bx_max = 609
                    yr2 = calc_spacing(ys, hy)
                    by_max = int(max(yr2[1])) if yr2 and yr2[1] else y_max
                    # 보 하부: X최대→BT, Y최대→BW
                    lines.append(u'ws.Range("BT{0}").Value = {1}'.format(bo_row, bx_max))
                    lines.append(u'ws.Range("BW{0}").Value = {1}'.format(bo_row, by_max))
                except Exception as e:
                    print(u"[보 하부 최대간격 오류 {0}번]: {1}".format(n, e))

    # 하중 셀값 읽기 (wb.Save 전)
    temp_dir = os.environ.get('TEMP', r'C:\Temp')
    lines.append(u'Dim fsoLoad, fLoad')
    lines.append(u'Set fsoLoad = CreateObject("Scripting.FileSystemObject")')
    for _ni in range(display_qty):
        _n = _ni + 1
        _sam = u'\uc0bc{0}'.format(_n)
        _load_path = os.path.join(temp_dir, 'load_{0}.txt'.format(_n)).replace('/', '\\').replace('\\', '\\\\')
        lines.append(u'Set fLoad = fsoLoad.CreateTextFile("{0}", True)'.format(_load_path))
        for _cell in ['BK21','BK22','BN21','BN22','BK25','BK26','BN25','BN26']:
            lines.append(u'fLoad.WriteLine wb.Sheets("{0}").Range("{1}").Value'.format(_sam, _cell))
        lines.append(u'fLoad.Close')
    lines.append(u'wb.Save'); lines.append(u'wb.Close'); lines.append(u'objExcel.Quit')
    vbs_path=os.path.join(os.environ.get("TEMP",r"C:\Temp"),"run_macro.vbs")
    with open(vbs_path,"w",encoding="mbcs") as f: f.write(u"\r\n".join(lines))
    result=subprocess.run(["cscript","//NoLogo",vbs_path],capture_output=True,text=True)
    if result.returncode!=0:
        err_msg = result.stderr or result.stdout or u"(오류 메시지 없음)"
        print(u"[VBA 오류]: {0}".format(err_msg))
        messagebox.showerror(u"VBA 실행 오류", err_msg)
        return False
    return True

# ============================================================
# 통합 입력창
# ============================================================
# ============================================================
# 동바리 배치 미리보기 창
# ============================================================
def find_upgrade_max_h(length, current_max_h, min_gap=100):
    """305 포함 배치에서 305 없이 해결되는 최소 상위 max_h 탐색. 없으면 None."""
    def _calc(l, mh):
        l = float(l); mh = int(mh)
        cands = [s for s in SPACING if s <= mh]; cands.sort(reverse=True)
        for main_h in cands:
            mc = int(l // main_h)
            for n in range(mc, 0, -1):
                rem = l - n * main_h; gap = rem / 2.0
                if gap >= min_gap and gap <= main_h / 2.0 + 0.01:
                    return gap, [main_h] * n
            for sub_h in [s for s in cands if s < main_h]:
                for n in range(mc, 0, -1):
                    for ns in range(1, 4):
                        total = n * main_h + ns * sub_h; gap = (l - total) / 2.0
                        if gap < 0: break
                        if gap >= min_gap and gap <= main_h / 2.0 + 0.01:
                            return gap, [sub_h]*ns + [main_h]*n
        return None
    for next_max in [s for s in SPACING if s > current_max_h]:
        r = _calc(length, next_max)
        if r and 305 not in r[1]:
            return next_max, r
    return None, None


def show_preview_window(entries_tab3, entries_tab1, total_qty, parent=None):
    from collections import Counter

    def format_sp(spacings):
        if not spacings: return u"-"
        cnt = Counter(spacings)
        parts = []
        for sp in sorted(cnt.keys(), reverse=True):
            c = cnt[sp]
            parts.append(u"{0}@{1:,}".format(c,sp) if c>1 else u"{0:,}".format(sp))
        result = u" + ".join(parts)
        if len(cnt) >= 3:
            result += u"  ※3종혼용"
        if 305 in cnt:
            result += u"  ※305포함"
        return result

    # ── 데이터 수집 ──
    rows = []        # (단면, 방향, 총길이, 수평재구성, 수직재수, 여유gap, 단면정보)
    upgrade_msgs = []  # 305 포함 시 권유 메시지
    for i in range(total_qty):
        ls_v,hl_v,ys_v,hy_v,has_v,rs_v,bw_v,bh_v,bg_v,jack_v,\
        stair_v,stair_R_v,stair_T_v,stair_N_v,stair_dir_v = entries_tab3[i]
        slab_v,bo1_v,bo2_v,cheungo_v,deck_v,deck_span_v,bigo_v = entries_tab1[i]
        n = i+1
        try:
            ls=float(ls_v.get() or "0"); hl=float(hl_v.get() or "1219")
            ys=float(ys_v.get() or "0"); hy=float(hy_v.get() or "1219")
            h=float(cheungo_v.get() or "6000"); st=float(slab_v.get() or "150")
            # 데크 체크(탭1 deck_v) 시 실제 처리(on_confirm/draw_dongbari)와 동일하게
            # 보유무를 강제 True로 반영, beam_gap은 사용자가 1219/914 중 선택 가능
            # (이전에는 탭3 입력값만 봐서 데크 체크를 해도 미리보기에 전혀 반영 안 되던 문제 수정)
            is_deck = deck_v.get()
            has_beam = True if is_deck else has_v.get()
            jack_user = int(jack_v.get().strip()) if jack_v.get().strip() else None
        except:
            rows.append((u"{0}번".format(n), u"오류", u"-", u"입력값 오류", u"-", u"-", u"-"))
            continue

        if ls<=0 or ys<=0:
            rows.append((u"{0}번".format(n), u"-", u"-", u"LS/YS 미입력", u"-", u"-", u"-"))
            continue

        sec_info = u""
        lbl_n = u"{0}번".format(n)

        if has_beam:
            try:
                rs=float(rs_v.get() or "0"); beam_w=float(bw_v.get() or "500")
                beam_h=float(bh_v.get() or "800")
                # 데크: beam_gap은 사용자가 1219/914 중 선택(on_confirm/draw_dongbari와 동일 규칙)
                if is_deck:
                    _bg_raw = bg_v.get().strip()
                    beam_gap = float(_bg_raw) if _bg_raw in ("914","1219") else 1219.0
                else:
                    beam_gap = float(bg_v.get() or "305")
            except:
                rs=beam_w=beam_h=beam_gap=0.0

            br = calc_spacing_with_beam(ls, rs, beam_w, beam_gap, hl)
            if br[0] is None:
                rows.append((lbl_n, u"X", u"{0:,.0f}".format(ls), u"X방향 계산실패", u"-", u"-", u"-"))
                continue
            lg, aa_coords, _, left_sp, right_sp, rg, half = br
            left_c  = [c for c in aa_coords if c < -half]
            right_c = [c for c in aa_coords if c > +half]
            bx_cnt  = get_beam_vert_count(beam_w)

            bb = calc_spacing(ys, hy)
            yg = bb[0] if bb else 0
            y_sp = bb[1] if bb else []
            y_cnt = len(y_sp)+1 if bb else 0

            if is_deck:
                # ── 데크 전용: 슬래브 미지지, 보 양옆 beam_gap(1219/914) 확장 수직재만 ──
                # (draw_dongbari의 is_deck 분기와 동일한 좌표 구성)
                _nvert = bx_cnt
                beam_coords = [-half + k*609.0 for k in range(_nvert)]
                deck_coords = [beam_coords[0]-beam_gap] + beam_coords + [beam_coords[-1]+beam_gap]
                deck_spacings = [int(beam_gap)] + [609]*(_nvert-1) + [int(beam_gap)]

                sec_slab_dummy, sec_beam = calc_section_pair(h, st, beam_h, jack_user=jack_user)
                sec_info = u""
                if sec_beam:
                    _warnb = u"  ⚠범위외" if (sec_beam["top"] < 280 or sec_beam["top"] > 400) else u""
                    sec_info = u"보(데크): 잭{0}/P17×{1}/상부재{2}/유헤드{3}{4}".format(
                        sec_beam["jack"],sec_beam["n_p17"],sec_beam["upper"],sec_beam["top"],_warnb)
                else:
                    sec_info = u"⚠단면계산불가 (h={0:.0f}/보높={1:.0f})".format(h, beam_h)

                rows.append((lbl_n,
                    u"X(데크)",
                    u"{0:,.0f}".format(ls+beam_w+rs),
                    u"{0}  ※데크(보+양옆{1:,.0f}확장)".format(format_sp(deck_spacings), beam_gap),
                    u"{0}".format(len(deck_coords)),
                    u"{0:,.0f} / {0:,.0f}".format(beam_gap),
                    sec_info))
                rows.append((u"",
                    u"Y",
                    u"{0:,.0f}".format(ys),
                    u"{0}".format(format_sp(y_sp)),
                    u"{0}".format(y_cnt),
                    u"{0:,.1f} / {0:,.1f}".format(yg),
                    u""))
                continue

            # 305 포함 시 업그레이드 권유 수집 (보 있는 경우, 데크 제외)
            for dir_lbl, sp_list, length_val, cur_max in [
                (u"X(좌)", left_sp,  ls, hl),
                (u"X(우)", right_sp, rs if 'rs' in dir() else 0, hl),  # noqa
                (u"Y",     y_sp,     ys, hy),
            ]:
                if sp_list and 305 in sp_list:
                    nxt, nr = find_upgrade_max_h(length_val, cur_max)
                    if nxt:
                        upgrade_msgs.append(
                            u"[{0}번 {1}] 최대수평재 {2:,}→{3:,} 으로 올리면 305 제거 가능 "
                            u"(gap={4:.1f}, 배치: {5})".format(
                                n, dir_lbl, int(cur_max), nxt, nr[0],
                                u" + ".join(str(s) for s in sorted(nr[1], reverse=True))))
                    else:
                        upgrade_msgs.append(
                            u"[{0}번 {1}] 305 포함 — 상위 수평재로도 305 제거 불가".format(n, dir_lbl))

            sec_slab, sec_beam = calc_section_pair(h, st, beam_h, jack_user=jack_user)
            sec_info = u""
            if sec_slab:
                _warn = u"  ⚠범위외" if (sec_slab["top"] < 280 or sec_slab["top"] > 400) else u""
                sec_info = u"슬: 잭{0}/P17×{1}/상부재{2}/유헤드{3}{4}".format(
                    sec_slab["jack"],sec_slab["n_p17"],sec_slab["upper"],sec_slab["top"],_warn)
            else:
                sec_info = u"⚠단면계산불가 (h={0:.0f}/st={1:.0f}/보높={2:.0f})".format(h, st, beam_h)
            if sec_beam:
                _warn2 = u"  ⚠범위외" if (sec_beam["top"] < 280 or sec_beam["top"] > 400) else u""
                sec_info += u"  /  보: 잭{0}/P17×{1}/상부재{2}/유헤드{3}{4}".format(
                    sec_beam["jack"],sec_beam["n_p17"],sec_beam["upper"],sec_beam["top"],_warn2)

            rows.append((lbl_n,
                u"X(좌)",
                u"{0:,.0f}".format(ls),
                u"{0}".format(format_sp(left_sp)),
                u"{0}".format(len(left_c)),
                u"{0:,.1f} / {0:,.1f}".format(lg),
                sec_info))
            rows.append((u"",
                u"X(보)",
                u"{0:,.0f}".format(beam_w),
                u"보하부 gap={0:,.0f}".format(beam_gap),
                u"{0}".format(bx_cnt),
                u"-",
                u""))
            rows.append((u"",
                u"X(우)",
                u"{0:,.0f}".format(rs),
                u"{0}".format(format_sp(right_sp)),
                u"{0}".format(len(right_c)),
                u"{0:,.1f} / {0:,.1f}".format(rg),
                u""))
            rows.append((u"",
                u"Y",
                u"{0:,.0f}".format(ys),
                u"{0}".format(format_sp(y_sp)),
                u"{0}".format(y_cnt),
                u"{0:,.1f} / {0:,.1f}".format(yg),
                u""))

        else:
            xr = calc_spacing(ls, hl)
            yr = calc_spacing(ys, hy)
            sec = calc_section(h, st, jack_user=jack_user)
            sec_info = u""
            if sec:
                _warn3 = u"  ⚠범위외" if (sec["top"] < 280 or sec["top"] > 400) else u""
                sec_info = u"잭{0}/P17×{1}/상부재{2}/유헤드{3}{4}".format(
                    sec["jack"],sec["n_p17"],sec["upper"],sec["top"],_warn3)
            else:
                sec_info = u"⚠단면계산불가 (h={0:.0f}/st={1:.0f})".format(h, st)

            # 305 포함 시 업그레이드 권유 수집
            if xr and 305 in xr[1]:
                nxt, nr = find_upgrade_max_h(ls, hl)
                if nxt:
                    upgrade_msgs.append(
                        u"[{0}번 X축] 최대수평재 {1:,}→{2:,} 으로 올리면 305 제거 가능 "
                        u"(gap={3:.1f}, 배치: {4})".format(
                            n, int(hl), nxt, nr[0],
                            u" + ".join(str(s) for s in sorted(nr[1], reverse=True))))
                else:
                    upgrade_msgs.append(
                        u"[{0}번 X축] 305 포함 — 상위 수평재로도 305 제거 불가".format(n))
            if yr and 305 in yr[1]:
                nxt, nr = find_upgrade_max_h(ys, hy)
                if nxt:
                    upgrade_msgs.append(
                        u"[{0}번 Y축] 최대수평재 {1:,}→{2:,} 으로 올리면 305 제거 가능 "
                        u"(gap={3:.1f}, 배치: {4})".format(
                            n, int(hy), nxt, nr[0],
                            u" + ".join(str(s) for s in sorted(nr[1], reverse=True))))
                else:
                    upgrade_msgs.append(
                        u"[{0}번 Y축] 305 포함 — 상위 수평재로도 305 제거 불가".format(n))

            rows.append((lbl_n,
                u"X",
                u"{0:,.0f}".format(ls),
                format_sp(xr[1]) if xr else u"계산실패",
                u"{0}".format(len(xr[1])+1 if xr else 0),
                u"{0:,.1f} / {0:,.1f}".format(xr[0] if xr else 0),
                sec_info))
            rows.append((u"",
                u"Y",
                u"{0:,.0f}".format(ys),
                format_sp(yr[1]) if yr else u"계산실패",
                u"{0}".format(len(yr[1])+1 if yr else 0),
                u"{0:,.1f} / {0:,.1f}".format(yr[0] if yr else 0),
                u""))

    # ── Treeview 창 ──
    win = tk.Toplevel(parent)
    win.title(u"\ub3d9\ubc14\ub9ac \ubc30\uce58 \ubbf8\ub9ac\ubcf4\uae30")
    win.resizable(True, True)
    win.config(bg=DK_BG)
    if parent:
        parent.grab_release()  # dialog grab 잠시 해제
    def on_close():
        win.destroy()
        if parent:
            try: parent.grab_set()  # dialog grab 복원
            except: pass
    win.protocol("WM_DELETE_WINDOW", on_close)

    cols = (u"단면", u"방향", u"총길이(mm)", u"수평재 구성", u"수직재수", u"양끝여유(mm)", u"단면정보")
    col_w = (60, 60, 90, 280, 65, 130, 560)

    frame = tk.Frame(win, bg=DK_BG)
    frame.pack(fill="both", expand=True, padx=8, pady=8)

    sb_y = tk.Scrollbar(frame, orient="vertical", bg=DK_BG3)
    sb_x = tk.Scrollbar(frame, orient="horizontal", bg=DK_BG3)
    sb_y.pack(side="right", fill="y")
    sb_x.pack(side="bottom", fill="x")

    tv = ttk.Treeview(frame, columns=cols, show="headings", style="Dark.Treeview",
                      yscrollcommand=sb_y.set, xscrollcommand=sb_x.set)
    sb_y.config(command=tv.yview)
    sb_x.config(command=tv.xview)
    tv.pack(fill="both", expand=True)

    for c, w in zip(cols, col_w):
        tv.heading(c, text=c)
        tv.column(c, width=w, minwidth=40, stretch=True)

    # 색상 태그
    tv.tag_configure("even",  background="#252526")
    tv.tag_configure("odd",   background=DK_BG2)
    tv.tag_configure("beam",  background="#3a3020")
    tv.tag_configure("err",   foreground="red")
    tv.tag_configure("warn3", background="#4a3800", foreground=DK_ORANGE)
    tv.tag_configure("warn305", background="#1a3a1a", foreground="#7ec87e")

    dan_idx = 0
    for r in rows:
        dan, dir_, len_, sp_str, cnt, gap, sec = r
        if dan:          # 단면 번호 있는 행
            dan_idx += 1
        tag = "even" if dan_idx % 2 == 0 else "odd"
        if dir_ in (u"X(보)",): tag = "beam"
        if dir_ in (u"X(데크)",): tag = "beam"
        if u"3종혼용" in sp_str: tag = "warn3"
        if u"305포함" in sp_str and u"3종혼용" not in sp_str: tag = "warn305"
        if u"오류" in sp_str or u"실패" in sp_str: tag = "err"
        tv.insert("", "end", values=r, tags=(tag,))

    # 행 높이 스타일
    tv_style = ttk.Style(win)
    tv_style.theme_use("clam")
    tv_style.configure("Dark.Treeview",
        background=DK_BG2, foreground=DK_FG,
        fieldbackground=DK_BG2, rowheight=22,
        font=("Arial",9), borderwidth=0)
    tv_style.configure("Dark.Treeview.Heading",
        background=DK_HEAD, foreground=DK_ACCENT,
        font=("Arial",9,"bold"), relief="flat")
    tv_style.map("Dark.Treeview",
        background=[("selected", DK_SEL)],
        foreground=[("selected", "#ffffff")])

    dark_button(win, text=u"\ub2eb\uae30", command=on_close, width=12, color=DK_BG3).pack(pady=8)

    # ── 305 포함 권유 메시지 ──
    if upgrade_msgs:
        msg_frame = tk.Frame(win, bg="#1a2a1a", bd=1, relief="solid")
        msg_frame.pack(fill="x", padx=8, pady=(0, 6))
        tk.Label(msg_frame, text=u"  ⚠ 수평재 업그레이드 권유",
                 bg="#1a2a1a", fg="#7ec87e",
                 font=("Arial", 9, "bold"), anchor="w").pack(fill="x", padx=6, pady=(4,2))
        for msg in upgrade_msgs:
            tk.Label(msg_frame, text=u"  • " + msg,
                     bg="#1a2a1a", fg="#b0e0b0",
                     font=("Arial", 9), anchor="w", justify="left").pack(fill="x", padx=6, pady=1)
        tk.Label(msg_frame, text=u"", bg="#1a2a1a").pack(pady=2)  # 하단 여백

    # 창 크기: 컬럼 합계 + 여유
    total_w = sum(col_w) + 40
    win.geometry("{0}x{1}".format(min(total_w, 1400), 520))


# ============================================================
# 다크모드 색상 상수
# ============================================================
DK_BG      = "#1e1e1e"   # 메인 배경
DK_BG2     = "#2d2d2d"   # 프레임/탭 배경
DK_BG3     = "#3a3a3a"   # 입력칸 배경
DK_FG      = "#e0e0e0"   # 기본 텍스트
DK_ACCENT  = "#4a9eff"   # 강조 (파란계열)
DK_GREEN   = "#5cb85c"   # 확인/완료 버튼
DK_RED     = "#d9534f"   # 취소 버튼
DK_ORANGE  = "#e6a817"   # 경고
DK_BORDER  = "#555555"   # 테두리
DK_HEAD    = "#252526"   # 헤더 배경
DK_SEL     = "#094771"   # 선택 배경

def apply_dark(widget, bg=DK_BG2, fg=DK_FG, **kw):
    try: widget.config(bg=bg, fg=fg, **kw)
    except: pass

def dark_entry(parent, textvariable=None, width=10, state=tk.NORMAL):
    e = tk.Entry(parent, textvariable=textvariable, width=width,
                 bg=DK_BG3, fg=DK_FG, insertbackground=DK_FG,
                 relief=tk.FLAT, bd=1, highlightthickness=1,
                 highlightbackground=DK_BORDER, highlightcolor=DK_ACCENT,
                 disabledbackground="#252526", disabledforeground="#666666",
                 state=state)
    return e

def dark_label(parent, text="", width=None, font=None, fg=DK_FG, anchor="center"):
    kw = dict(bg=DK_BG2, fg=fg, text=text, anchor=anchor)
    if width: kw["width"] = width
    if font:  kw["font"]  = font
    return tk.Label(parent, **kw)

def dark_button(parent, text, command, width=12, color=DK_ACCENT, fg="#ffffff"):
    return tk.Button(parent, text=text, command=command, width=width,
                     bg=color, fg=fg, activebackground=DK_BG3,
                     activeforeground=DK_FG, relief=tk.FLAT, bd=0,
                     cursor="hand2", font=("Arial",9,"bold"),
                     padx=8, pady=4)

def dark_check(parent, variable, command=None):
    kw = dict(bg=DK_BG2, fg=DK_FG, activebackground=DK_BG2,
              selectcolor=DK_BG3, variable=variable, relief=tk.FLAT, bd=0)
    if command: kw["command"] = command
    return tk.Checkbutton(parent, **kw)

def show_integrated_dialog(total_qty, bigo_list, title=""):
    result = {"ok": False, "danmyun": [], "dongbari": [], "region": "", "site1": "", "site2": ""}

    # AI가 스캔한 title을 단어 단위로 분리해 현장명1/2 기본값으로 사용.
    # AI 스캔을 안 했거나 실패하면 title=""이므로 빈 칸으로 시작, 유저가 직접 입력.
    words = title.split() if title else []
    if len(words) <= 2:
        default_site1 = ""
        default_site2 = title
    else:
        default_site1 = " ".join(words[:-2])
        default_site2 = " ".join(words[-2:])

    dialog = tk.Toplevel()
    dialog.grab_set()
    dialog.title(u"\ud1b5\ud569 \uc785\ub825 \ucc3d")
    dialog.resizable(True, True)
    dialog.config(bg=DK_BG)

    # ttk 다크 스타일
    style = ttk.Style(dialog)
    style.theme_use('clam')
    style.configure('TNotebook', background=DK_BG, borderwidth=0)
    style.configure('TNotebook.Tab', background=DK_BG2, foreground=DK_FG,
                    padding=[12,4], font=('Arial',9,'bold'))
    style.map('TNotebook.Tab',
              background=[('selected', DK_HEAD), ('active', DK_BG3)],
              foreground=[('selected', DK_ACCENT)])
    style.configure('TFrame', background=DK_BG2)

    # 현장명 프레임 (지역 위) — AI 스캔 성공 시 자동 채움, 아니면 유저가 직접 입력
    site_frame = tk.Frame(dialog, bg=DK_BG2, bd=0)
    site_frame.pack(fill='x', padx=10, pady=(10,2))
    dark_label(site_frame, text=u"\ud604\uc7a5\uba851", width=8,
               font=('Arial',9,'bold')).pack(side=tk.LEFT, padx=8)
    site1_var = tk.StringVar(value=default_site1)
    dark_entry(site_frame, textvariable=site1_var, width=22).pack(side=tk.LEFT, padx=5, pady=5)
    dark_label(site_frame, text=u"\ud604\uc7a5\uba852", width=8,
               font=('Arial',9,'bold')).pack(side=tk.LEFT, padx=8)
    site2_var = tk.StringVar(value=default_site2)
    dark_entry(site_frame, textvariable=site2_var, width=22).pack(side=tk.LEFT, padx=5, pady=5)

    # 지역 프레임
    region_frame = tk.Frame(dialog, bg=DK_BG2, bd=0)
    region_frame.pack(fill='x', padx=10, pady=(4,4))
    dark_label(region_frame, text=u"\uc9c0\uc5ed", width=8,
               font=('Arial',9,'bold')).pack(side=tk.LEFT, padx=8)
    region_var = tk.StringVar()
    dark_entry(region_frame, textvariable=region_var, width=30).pack(side=tk.LEFT, padx=5, pady=5)

    notebook = ttk.Notebook(dialog)
    notebook.pack(fill='both', expand=True, padx=10, pady=5)

    # 탭1: 단면정보
    tab1 = tk.Frame(notebook, bg=DK_BG2)
    notebook.add(tab1, text=u'  \ub2e8\uba74\uc815\ubcf4  ')
    for col,(txt,w) in enumerate([(u'\ub2e8\uba74',6),(u'\uc2ac\ub798\ube0c(mm)',12),(u'\ubcf4\ud3ed1(mm)',13),(u'\ubcf4\ud3ed2(mm)',13),(u'\uce35\uace0(mm)',12),(u'\ub370\ud06c',6),(u'\ub370\ud06c\uc9c0\uac04(mm)',12),(u'\ube44\uace0',22)]):
        dark_label(tab1,text=txt,width=w,font=('Arial',9,'bold'),fg=DK_ACCENT).grid(row=0,column=col,padx=4,pady=6)

    # 탭2: 삼단면정보
    tab2 = tk.Frame(notebook, bg=DK_BG2)
    notebook.add(tab2, text=u'  \uc0bc\ub2e8\uba74\uc815\ubcf4  ')
    sam_header_frame = tk.Frame(tab2, bg=DK_BG2)
    sam_header_frame.grid(row=0, column=0, columnspan=6, sticky='ew', padx=4, pady=2)
    for col,(txt,w,fg) in enumerate([(u'\ub2e8\uba74',6,DK_FG),(u'\uc2acX(ea)',10,DK_ACCENT),(u'\uc2acY(ea)',10,DK_ACCENT),(u'\ubcf4X(ea)',10,DK_ORANGE),(u'\ubcf4Y(ea)',10,DK_ORANGE)]):
        dark_label(tab2,text=txt,width=w,font=('Arial',9,'bold'),fg=fg).grid(row=1,column=col,padx=4,pady=4)

    # 탭3: 동바리정보
    tab3 = tk.Frame(notebook, bg=DK_BG2)
    notebook.add(tab3, text=u'  \ub3d9\ubc14\ub9ac\uc815\ubcf4  ')
    for col,(txt,w) in enumerate([(u'\ub2e8\uba74',5),(u'LS(mm)',9),(u'HL(mm)',8),(u'YS(mm)',9),(u'HY(mm)',8),(u'\ubcf4\uc720\ubb34',6),(u'RS(mm)',9),(u'\ubcf4\ud3ed(mm)',9),(u'\ubcf4\ub192\uc774(mm)',10),(u'beam_gap',9),(u'\uc7ad(mm)',8),(u'\uc720\ud5e4\ub4dc(\uc2ac)',9),(u'\uc720\ud5e4\ub4dc(\ubcf4)',9),(u'\uacc4\ub2e8\uc2e4',6),(u'R(mm)',7),(u'T(mm)',7),(u'\ub2e8\uc218N',7),(u'LR/RL',7)]):
        dark_label(tab3,text=txt,width=w,font=('Arial',9,'bold'),fg=DK_ACCENT).grid(row=0,column=col,padx=3,pady=6)
    def _make_toggle(_hv, _dv, _rws, _bwv, _bhv, _bgv, _t1_bo1, _t1_bo2):
        def toggle():
            _active = _hv.get() or _dv.get()
            _state = tk.NORMAL if _active else tk.DISABLED
            for w in _rws: w.config(state=_state)
            if _active:
                if _t1_bo1.get().strip(): _bwv.set(_t1_bo1.get().strip())
                if _t1_bo2.get().strip(): _bhv.set(_t1_bo2.get().strip())
            # 데크 체크 시 beam_gap 기본값 1219 (아직 비어있을 때만; 사용자가
            # 이미 914 등으로 바꿔놨으면 덮어쓰지 않음). 데크는 1219/914 중 선택 가능.
            if _dv.get() and not _bgv.get().strip():
                _bgv.set("1219")
        return toggle

    def _make_sync(_bwv, _bhv, _hv, _t1_bo1, _t1_bo2):
        def sync_bw(*args):
            if _hv.get() and _t1_bo1.get().strip(): _bwv.set(_t1_bo1.get().strip())
        def sync_bh(*args):
            if _hv.get() and _t1_bo2.get().strip(): _bhv.set(_t1_bo2.get().strip())
        return sync_bw, sync_bh

    entries_tab1=[]; entries_tab2=[]; entries_tab3=[]

    for i in range(total_qty):
        row=i+2; n=i+1  # tab2\ub294 row=1\uc774 \ud5e4\ub354, row=2\ubd80\ud130 \ub370\uc774\ud130

        # \ud0ed1
        dark_label(tab1,text=u"{0}\ubc88".format(n),width=6).grid(row=i+1,column=0,padx=4,pady=2)
        sv=[tk.StringVar() for _ in range(4)]; bv=tk.BooleanVar()
        t1_entries=[]
        for col,var in enumerate(sv):
            e=dark_entry(tab1,textvariable=var,width=[12,13,13,12][col])
            e.grid(row=i+1,column=col+1,padx=4,pady=2)
            t1_entries.append(e)
        deck_span_v = tk.StringVar()
        deck_span_e = dark_entry(tab1,textvariable=deck_span_v,width=12,state=tk.DISABLED)
        deck_span_e.grid(row=i+1,column=6,padx=4,pady=2)
        def _make_deck_toggle(_bv,_e):
            def toggle():
                _e.config(state=tk.NORMAL if _bv.get() else tk.DISABLED)
            return toggle
        dark_check(tab1,variable=bv,command=_make_deck_toggle(bv,deck_span_e)).grid(row=i+1,column=5,padx=4,pady=2)
        bigo_v = tk.StringVar(value=bigo_list[i] if i < len(bigo_list) else u"")
        dark_entry(tab1,textvariable=bigo_v,width=22).grid(row=i+1,column=7,padx=4,pady=2)
        entries_tab1.append((*sv,bv,deck_span_v,bigo_v))

        # \ud0ed2
        dark_label(tab2,text=u"{0}\ubc88".format(n),width=6).grid(row=row,column=0,padx=4,pady=2)
        sv2=[tk.StringVar() for _ in range(4)]
        for col,var in enumerate(sv2):
            dark_entry(tab2,textvariable=var,width=10).grid(row=row,column=col+1,padx=4,pady=2)
        entries_tab2.append(tuple(sv2))

        # \ud0ed3
        dark_label(tab3,text=u"{0}\ubc88".format(n),width=5).grid(row=i+1,column=0,padx=3,pady=2)
        ls_v=tk.StringVar(); hl_v=tk.StringVar(value="1219")
        ys_v=tk.StringVar(); hy_v=tk.StringVar(value="914")
        has_v=tk.BooleanVar(value=False)
        rs_v=tk.StringVar(); bw_v=tk.StringVar(value="500")
        bh_v=tk.StringVar(value="800"); bg_v=tk.StringVar(value="305"); jack_v=tk.StringVar(value="350")

        dark_entry(tab3,textvariable=ls_v,width=9).grid(row=i+1,column=1,padx=3,pady=2)
        dark_entry(tab3,textvariable=hl_v,width=8).grid(row=i+1,column=2,padx=3,pady=2)
        dark_entry(tab3,textvariable=ys_v,width=9).grid(row=i+1,column=3,padx=3,pady=2)
        dark_entry(tab3,textvariable=hy_v,width=8).grid(row=i+1,column=4,padx=3,pady=2)

        rs_e=dark_entry(tab3,textvariable=rs_v,width=9,state=tk.DISABLED)
        bw_e=dark_entry(tab3,textvariable=bw_v,width=9,state=tk.DISABLED)
        bh_e=dark_entry(tab3,textvariable=bh_v,width=10,state=tk.DISABLED)
        bg_e=dark_entry(tab3,textvariable=bg_v,width=9,state=tk.DISABLED)
        beam_entries=[rs_e,bw_e,bh_e,bg_e]

        tab1_bo1_v = sv[1]   # 탭1 보폭1
        tab1_bo2_v = sv[2]   # 탭1 보높이

        _beam_toggle = _make_toggle(has_v, bv, beam_entries, bw_v, bh_v, bg_v,
                                    tab1_bo1_v, tab1_bo2_v)
        cb=dark_check(tab3, variable=has_v, command=_beam_toggle)
        cb.grid(row=i+1,column=5,padx=3,pady=2)
        rs_e.grid(row=i+1,column=6,padx=3,pady=2)
        bw_e.grid(row=i+1,column=7,padx=3,pady=2)
        bh_e.grid(row=i+1,column=8,padx=3,pady=2)
        bg_e.grid(row=i+1,column=9,padx=3,pady=2)
        jack_e=dark_entry(tab3,textvariable=jack_v,width=8)
        jack_e.grid(row=i+1,column=10,padx=3,pady=2)
        # 탭1 데크 체크박스(bv)가 바뀔 때도 beam 입력칸 활성화/beam_gap 기본값 반영
        bv.trace_add("write", lambda *a, _t=_beam_toggle: _t())

        # 계단실 모드 입력
        stair_v  = tk.BooleanVar(value=False)
        stair_R_v = tk.StringVar(value="175")
        stair_T_v = tk.StringVar(value="260")
        stair_N_v = tk.StringVar(value="10")
        stair_dir_v = tk.StringVar(value="LR")
        stair_R_e = dark_entry(tab3, textvariable=stair_R_v, width=7, state=tk.DISABLED)
        stair_T_e = dark_entry(tab3, textvariable=stair_T_v, width=7, state=tk.DISABLED)
        stair_N_e = dark_entry(tab3, textvariable=stair_N_v, width=7, state=tk.DISABLED)
        stair_dir_e = dark_entry(tab3, textvariable=stair_dir_v, width=7, state=tk.DISABLED)
        stair_entries = [stair_R_e, stair_T_e, stair_N_e, stair_dir_e]
        def _make_stair_toggle(_sv, _entries):
            def toggle():
                s = tk.NORMAL if _sv.get() else tk.DISABLED
                for e in _entries: e.config(state=s)
            return toggle
        stair_cb = dark_check(tab3, variable=stair_v,
                              command=_make_stair_toggle(stair_v, stair_entries))
        stair_cb.grid(row=i+1, column=13, padx=3, pady=2)
        stair_R_e.grid(row=i+1, column=14, padx=3, pady=2)
        stair_T_e.grid(row=i+1, column=15, padx=3, pady=2)
        stair_N_e.grid(row=i+1, column=16, padx=3, pady=2)
        stair_dir_e.grid(row=i+1, column=17, padx=3, pady=2)

        # 유헤드 표시 레이블 (슬래브/보하부)
        top_slab_v = tk.StringVar(value=u"-")
        top_beam_v = tk.StringVar(value=u"-")
        top_slab_lbl = tk.Label(tab3, textvariable=top_slab_v, width=36,
                                bg=DK_BG3, fg=DK_GREEN, font=("Arial",9,"bold"),
                                relief=tk.FLAT, bd=1, anchor="w")
        top_beam_lbl = tk.Label(tab3, textvariable=top_beam_v, width=9,
                                bg=DK_BG3, fg=DK_ORANGE, font=("Arial",9,"bold"),
                                relief=tk.FLAT, bd=1)
        top_slab_lbl.grid(row=i+1, column=18, padx=3, pady=2)
        top_beam_lbl.grid(row=i+1, column=19, padx=3, pady=2)

        def _make_top_updater(_jack_v, _has_v, _bh_v, _slab_v_t1, _top_slab_v, _top_beam_v, _cheungo_v, _deck_v, _top_slab_lbl, _top_beam_lbl):
            def update_top(*args):
                try:
                    jack_str = _jack_v.get().strip()
                    h    = float(_cheungo_v.get() or "0")
                    st   = float(_slab_v_t1.get() or "0")
                    is_deck = _deck_v.get()
                    # 데크는 has_v(탭3 보유무) 체크와 무관하게 항상 보 계산(draw_dongbari와 동일)
                    has_beam_eff = True if is_deck else _has_v.get()
                    beam_h = float(_bh_v.get() or "0") if has_beam_eff else 0

                    if is_deck:
                        # 데크는 슬래브를 직접 받치지 않으므로 슬래브 유헤드 계산/표시 자체를 생략
                        # (혼란 방지 — "계산불가"로 잘못 보이던 문제 수정)
                        _top_slab_v.set(u"데크(해당없음)")
                        _top_slab_lbl.config(fg="#888888")

                        if beam_h <= 0:
                            _top_beam_v.set(u"보높이?")
                            _top_beam_lbl.config(fg=DK_RED)
                            return
                        if h <= 0:
                            _top_beam_v.set(u"층고?")
                            _top_beam_lbl.config(fg=DK_RED)
                            return

                        if jack_str:
                            jack_user = int(jack_str)
                            sec_b = calc_section(h - beam_h, 84, jack_user=jack_user)
                            if sec_b:
                                _top_beam_v.set(u"{0}mm".format(sec_b["top"]))
                                _top_beam_lbl.config(fg=DK_ORANGE)
                            else:
                                _top_beam_v.set(u"계산불가")
                                _top_beam_lbl.config(fg=DK_RED)
                        else:
                            valid = []
                            for j in range(200, 401, 10):
                                b = calc_section(h - beam_h, 84, jack_user=j)
                                if b: valid.append(j)
                            rec_txt = u"추천: " + u" / ".join(str(j) for j in valid) if valid else u"추천없음"
                            _top_beam_v.set(rec_txt)
                            _top_beam_lbl.config(fg=DK_ORANGE)
                        return

                    if h <= 0 or st <= 0:
                        _top_slab_v.set(u"층고/슬래브?"); _top_beam_v.set(u"-"); return

                    # 200~400 10단위 중 유효한 잭값 목록 (슬래브+보 둘다 성공)
                    def find_recommend():
                        valid = []
                        for j in range(200, 401, 10):
                            s = calc_section(h, st, jack_user=j)
                            if s is None: continue
                            if has_beam_eff and beam_h > 0:
                                b = calc_section(h - beam_h, 84, jack_user=j)
                                if b is None: continue
                            valid.append(j)
                        return valid

                    valid_jacks = find_recommend()
                    rec_txt = u"추천: " + u" / ".join(str(j) for j in valid_jacks) if valid_jacks else u"추천없음"

                    if not jack_str:
                        _top_slab_v.set(rec_txt)
                        _top_slab_lbl.config(fg=DK_GREEN)
                        _top_beam_v.set(u"-")
                        _top_beam_lbl.config(fg=DK_ORANGE)
                        return

                    jack_user = int(jack_str)
                    sec = calc_section(h, st, jack_user=jack_user)
                    if sec:
                        _top_slab_v.set(u"{0}mm  ({1})".format(sec["top"], rec_txt))
                        _top_slab_lbl.config(fg=DK_GREEN)
                    else:
                        _top_slab_v.set(u"계산불가  ({0})".format(rec_txt))
                        _top_slab_lbl.config(fg=DK_RED)

                    if has_beam_eff:
                        if beam_h > 0:
                            sec_b = calc_section(h - beam_h, 84, jack_user=jack_user)
                            if sec_b:
                                _top_beam_v.set(u"{0}mm".format(sec_b["top"]))
                                _top_beam_lbl.config(fg=DK_ORANGE)
                            else:
                                _top_beam_v.set(u"계산불가")
                                _top_beam_lbl.config(fg=DK_RED)
                        else:
                            _top_beam_v.set(u"보높이?")
                            _top_beam_lbl.config(fg=DK_RED)
                    else:
                        _top_beam_v.set(u"-")
                        _top_beam_lbl.config(fg=DK_ORANGE)
                except Exception as e:
                    _top_slab_v.set(u"오류"); _top_beam_v.set(u"오류")
            return update_top

        _cheungo_v = sv[3]   # 탭1 층고
        _slab_v_t1 = sv[0]   # 탭1 슬래브두께
        _updater = _make_top_updater(jack_v, has_v, bh_v, _slab_v_t1, top_slab_v, top_beam_v, _cheungo_v, bv, top_slab_lbl, top_beam_lbl)
        jack_v.trace_add("write", _updater)
        has_v.trace_add("write", _updater)
        bh_v.trace_add("write", _updater)
        _slab_v_t1.trace_add("write", _updater)
        _cheungo_v.trace_add("write", _updater)
        bv.trace_add("write", _updater)   # 데크 체크박스 토글 시에도 표시 갱신

        sync_bw, sync_bh = _make_sync(bw_v, bh_v, has_v, tab1_bo1_v, tab1_bo2_v)
        tab1_bo1_v.trace_add("write", sync_bw)
        tab1_bo2_v.trace_add("write", sync_bh)

        # 보유무 체크박스 자동 판정: 탭1 보폭1·보폭2가 둘 다 채워지면 보 있음으로
        # 자동 체크, 하나라도 비면 자동 해제. (Excel run_vba도 동일하게
        # bo1&bo2 유무로 보 있음을 판단하므로, 두 판단 기준을 일치시켜
        # "체크박스만 안 눌러서 Excel과 도면 결과가 어긋나는" 문제를 원천 차단)
        def _make_beam_auto(_hv, _bo1, _bo2):
            def sync_beam(*args):
                want = bool(_bo1.get().strip()) and bool(_bo2.get().strip())
                if _hv.get() != want:
                    _hv.set(want)
            return sync_beam
        _beam_auto = _make_beam_auto(has_v, tab1_bo1_v, tab1_bo2_v)
        tab1_bo1_v.trace_add("write", _beam_auto)
        tab1_bo2_v.trace_add("write", _beam_auto)
        # has_v가 (수동이든 자동이든) 바뀔 때 입력칸 활성화/비활성화 및 유헤드 표시 갱신
        has_v.trace_add("write", lambda *a, _t=_beam_toggle: _t())

        entries_tab3.append((ls_v,hl_v,ys_v,hy_v,has_v,rs_v,bw_v,bh_v,bg_v,jack_v,
                             stair_v,stair_R_v,stair_T_v,stair_N_v,stair_dir_v))

    # \uc0bc\ub2e8\uba74 \uc790\ub3d9\uacc4\uc0b0 \ubc84\ud2bc
    def auto_calc_sam():
        for i in range(total_qty):
            ls_v,hl_v,ys_v,hy_v,has_v,rs_v,bw_v,bh_v,bg_v,jack_v,\
            stair_v,stair_R_v,stair_T_v,stair_N_v,stair_dir_v = entries_tab3[i]
            slx_v,sly_v,box_v,boy_v = entries_tab2[i]
            # 탭1 데크 체크박스(bv) — entries_tab1[i] = (sv0,sv1,sv2,sv3,bv,deck_span_v,bigo_v)
            deck_v = entries_tab1[i][4]
            is_deck = deck_v.get()
            try:
                ls=float(ls_v.get()); hl=float(hl_v.get() or "1219")
                ys=float(ys_v.get()); hy=float(hy_v.get() or "1219")
            except: continue
            if not ls or not ys: continue

            # Y방향 (공통)
            bb_gap,bb_coords=get_coords(ys,hy)
            if bb_coords:
                y_val=str(len(bb_coords))
                boy_v.set(y_val)          # 보Y는 데크/일반 모두 사용됨
                sly_v.set("" if is_deck else y_val)  # 데크는 슬래브 미지지 → 슬Y도 슬X처럼 공란

            has_beam = True if is_deck else has_v.get()
            if has_beam:
                try:
                    rs=float(rs_v.get()); beam_w=float(bw_v.get() or "500")
                    # 데크: beam_gap은 사용자가 1219/914 중 선택 (on_confirm/draw_dongbari와 동일 규칙)
                    if is_deck:
                        _bg_raw = bg_v.get().strip()
                        beam_gap = float(_bg_raw) if _bg_raw in ("914","1219") else 1219.0
                    else:
                        beam_gap = float(bg_v.get() or "305")
                except: continue
                beam_result=calc_spacing_with_beam(ls,rs,beam_w,beam_gap,hl)
                if beam_result[0] is None: continue
                _,aa_coords,_,left_sp,right_sp,_,beam_half=beam_result

                if is_deck:
                    # 데크: 슬래브를 직접 받치지 않으므로 슬X는 사용 안 함(공란).
                    # 보X = 보 하부 수직재(get_beam_vert_count) + 양옆 1219 확장 수직재 2개
                    # (Excel 쪽에서도 deck=True면 슬X/슬Y는 안 쓰고 보X/보Y만 사용됨)
                    nvert = get_beam_vert_count(beam_w)
                    slx_v.set("")
                    box_v.set(str(nvert + 2))
                else:
                    left_coords  = [c for c in aa_coords if c < -beam_half]
                    right_coords = [c for c in aa_coords if c > +beam_half]
                    # 슬X = min(len(left_coords), len(right_coords))
                    slx_v.set(str(min(len(left_coords), len(right_coords))))
                    # 보X = get_beam_vert_count(beam_w) (보 하부 수직재 개수)
                    box_v.set(str(get_beam_vert_count(beam_w)))
            else:
                # 보 없는 경우: 슬X만
                _,aa_coords=get_coords(ls,hl)
                if aa_coords:
                    slx_v.set(str(len(aa_coords)))
                box_v.set("")
                boy_v.set("")

    sam_btn_frame = tk.Frame(tab2, bg=DK_BG2)
    sam_btn_frame.grid(row=0, column=0, columnspan=6, sticky="w", padx=4, pady=2)
    dark_button(sam_btn_frame, text=u"\uc0bc\ub2e8\uba74 \uc790\ub3d9\uacc4\uc0b0",
              command=auto_calc_sam, color=DK_ACCENT).pack(side=tk.LEFT, padx=5, pady=3)
    dark_label(sam_btn_frame, text=u"(\ud0ed3 \uc785\ub825 \ud6c4 \ud074\ub9ad)", fg="#888888").pack(side=tk.LEFT)

    def on_confirm():
        danmyun=[]; dongbari=[]
        for i,(slab_v,bo1_v,bo2_v,cheungo_v,deck_v,deck_span_v,bigo_v) in enumerate(entries_tab1):
            slab=slab_v.get().strip()
            if not slab:
                notebook.select(tab1)
                messagebox.showwarning(u"\uacbd\uace0",u"{0}\ubc88 \uc2ac\ub798\ube0c \uac12 \uc785\ub825!".format(i+1)); return
            slx,sly,box,boy=[v.get().strip() for v in entries_tab2[i]]
            danmyun.append({"slab":slab,"bo1":bo1_v.get().strip(),"bo2":bo2_v.get().strip(),
                            "cheungo":cheungo_v.get().strip(),"deck":deck_v.get(),
                            "slx":slx,"sly":sly,"box":box,"boy":boy,
                            "bigo":bigo_v.get().strip(),"deck_span":deck_span_v.get().strip()})

        for i,(ls_v,hl_v,ys_v,hy_v,has_v,rs_v,bw_v,bh_v,bg_v,jack_v,
               stair_v,stair_R_v,stair_T_v,stair_N_v,stair_dir_v) in enumerate(entries_tab3):
            ls=ls_v.get().strip(); ys=ys_v.get().strip()
            if not ls or not ys:
                notebook.select(tab3)
                messagebox.showwarning(u"\uacbd\uace0",u"{0}\ubc88 \ub3d9\ubc14\ub9ac LS/YS \uc785\ub825!".format(i+1)); return
            # \uce35\uace0/\uc2ac\ub798\ube0c: \ud0ed1 \uc6b0\uc120
            cheungo_val = danmyun[i]["cheungo"] or "6000"
            slab_val    = danmyun[i]["slab"]    or "150"
            is_deck     = danmyun[i]["deck"]
            # 데크(보만 받침, 데크+RC보 전용): has_beam 강제 True.
            # beam_gap은 데크의 경우 사용자가 1219 또는 914 중 선택 가능
            # (좁은 LS/RS에서 1219 고정 시 계산 실패하는 문제 완화). 그 외 값이면
            # 안전하게 1219로 폴백.
            if is_deck:
                _bg_raw = bg_v.get().strip()
                beam_gap_val = _bg_raw if _bg_raw in ("914", "1219") else "1219"
            else:
                beam_gap_val = bg_v.get().strip() or "305"
            db={"ls":ls,"hl":hl_v.get().strip() or "1219",
                "ys":ys,"hy":hy_v.get().strip() or "1219",
                "h":cheungo_val, "st":slab_val,
                "has_beam":True if is_deck else has_v.get(),
                "rs":rs_v.get().strip() or "0",
                "beam_w":bw_v.get().strip() or "500",
                "beam_h":bh_v.get().strip() or "800",
                "beam_gap":beam_gap_val,
                "jack_user":jack_v.get().strip() or None,
                "is_deck":is_deck,
                "stair_mode":stair_v.get(),
                "stair_R":stair_R_v.get().strip() or "175",
                "stair_T":stair_T_v.get().strip() or "260",
                "stair_N":stair_N_v.get().strip() or "10",
                "stair_dir":stair_dir_v.get().strip() or "LR"}
            dongbari.append(db)

        result["ok"]=True; result["danmyun"]=danmyun
        result["dongbari"]=dongbari; result["region"]=region_var.get().strip()
        result["site1"]=site1_var.get().strip(); result["site2"]=site2_var.get().strip()
        dialog.destroy()

    def on_cancel(): dialog.destroy()

    btn_frame=tk.Frame(dialog, bg=DK_BG); btn_frame.pack(pady=10)
    dark_button(btn_frame,text=u"\ud655\uc778",command=on_confirm,width=12,color=DK_GREEN).pack(side=tk.LEFT,padx=10)
    dark_button(btn_frame,text=u"\ucde8\uc18c",command=on_cancel,width=12,color=DK_RED).pack(side=tk.LEFT,padx=10)
    dark_button(btn_frame,text=u"\ubc30\uce58 \ubbf8\ub9ac\ubcf4\uae30",width=14,
              color="#2ea86e",
              command=lambda: show_preview_window(entries_tab3,entries_tab1,total_qty,parent=dialog)
              ).pack(side=tk.LEFT,padx=10)
    dialog.wait_window(dialog)
    return result


# ============================================================
# 메인
# ============================================================
def main():
    import traceback

    # 루트 윈도우 초기화 (simpledialog/messagebox 사용 전 필수)
    root = tk.Tk()
    root.withdraw()  # 메인 창 숨김

    try:
        print("="*50)
        print(u"견적서 + 동바리 통합 프로그램")
        print("="*50)

        jpg_path = None
        title = u""; items = []; bigo_list = []

        # AI 스캔 여부 선택
        use_ai = messagebox.askyesno(
            u"견적서 AI 스캔",
            u"견적서 이미지를 AI로 스캔하시겠습니까?\n\n"
            u"예 → 견적서 JPG 선택 후 AI 분석\n"
            u"아니오 → 스킵 (단면 수 직접 입력)",
            parent=root
        )

        if use_ai:
            jpg_path = select_jpg()
            if not jpg_path: print(u"취소"); return

        excel_path = select_excel()
        if not excel_path: print(u"취소"); return

        if use_ai:
            print(u"\n[분석 중] Claude AI 견적서 분석...")
            ai_failed = False
            data = {}
            try:
                data = analyze_image(jpg_path)
            except Exception as e:
                ai_failed = True
                print(u"AI 분석 실패: {0}".format(str(e)))

            title = data.get("title", "") if not ai_failed else u""
            items = data.get("items", []) if not ai_failed else []
            if title: print(u"제목: {0}".format(title))

            target_names = [u"\uc2dc\uc2a4\ud15c \ub3d9\ubc14\ub9ac", u"\uc2dc\uc2a4\ud15c \ub3d9\ubc14\ub9ac \ucd94\uac00"]
            total_qty = 0
            for item in items:
                if item.get("name", "").strip() in target_names:
                    try: total_qty += int(item.get("quantity", 0))
                    except: pass

            if ai_failed or total_qty == 0:
                reason = u"AI 분석에 실패했습니다." if ai_failed else u"AI가 단면 수를 인식하지 못했습니다."
                qty_str = tkinter.simpledialog.askstring(
                    u"\ub2e8\uba74 \uc218 \uc785\ub825",
                    u"{0}\n단면 수를 직접 입력하세요:".format(reason),
                    parent=root
                )
                if not qty_str: print(u"취소"); return
                try: total_qty = int(qty_str.strip())
                except:
                    messagebox.showerror(u"오류", u"숫자를 입력하세요.", parent=root); return
            else:
                confirmed = tkinter.simpledialog.askstring(
                    u"\ub2e8\uba74 \uc218 \ud655\uc778",
                    u"AI 인식 단면 수: {0}개\n맞으면 엔터, 다르면 수정 후 엔터:".format(total_qty),
                    initialvalue=str(total_qty),
                    parent=root
                )
                if confirmed is None: print(u"취소"); return
                try: total_qty = int(confirmed.strip())
                except:
                    messagebox.showerror(u"오류", u"숫자를 입력하세요.", parent=root); return

            for item in items:
                if item.get("name", "").strip() in target_names:
                    note = item.get("note", "").strip()
                    if not note: continue
                    for part in note.split(","):
                        part = re.sub(r"\(.*?\)", "", part).strip()
                        if part: bigo_list.append(part)

        else:
            # AI 스킵: 단면 수 직접 입력
            qty_str = tkinter.simpledialog.askstring(
                u"\ub2e8\uba74 \uc218 \uc785\ub825",
                u"단면 수를 직접 입력하세요:",
                parent=root
            )
            if not qty_str: print(u"취소"); return
            try: total_qty = int(qty_str.strip())
            except:
                messagebox.showerror(u"오류", u"숫자를 입력하세요.", parent=root); return

        display_qty = min(total_qty, 8)
        if total_qty > 8:
            messagebox.showwarning(u"알림", u"수량 {0}개 → 8개로 제한".format(total_qty), parent=root)
        if display_qty < 1:
            messagebox.showwarning(u"경고", u"단면 수가 0입니다.", parent=root); return
        print(u"단면 수: {0}".format(display_qty))

        # 통합 입력창
        inp=show_integrated_dialog(display_qty, bigo_list, title=title)
        if not inp["ok"]: print("취소"); return

        # ── Excel VBA 실행 ──
        print(u"\n[Excel] VBA 실행 중...")
        ok=run_vba(excel_path,inp["site1"],inp["site2"],total_qty,display_qty,inp["danmyun"],inp["region"],dongbari_data=inp["dongbari"])
        if not ok:
            messagebox.showerror(u"\uc624\ub958",u"VBA \uc2e4\ud589 \uc2e4\ud328", parent=root); return

        # ── ZWCAD 도면 생성 ──
        print(u"\n[ZWCAD] 도면 생성 중...")
        try:
            zwcad=win32com.client.Dispatch("ZWCAD.Application")
            zwcad.Visible=True
            ms=zwcad.ActiveDocument.ModelSpace

            mgt_dir=os.path.join(os.getcwd(),"MGT")
            if not os.path.exists(mgt_dir): os.makedirs(mgt_dir)
            ox=0.0; oy=0.0; gap_between=5000.0

            for i,db in enumerate(inp["dongbari"]):
                print(u"  단면 {0}번 도면 생성...".format(i+1))
                db["h"]  = inp["danmyun"][i]["cheungo"] if inp["danmyun"][i]["cheungo"] else db["h"]
                db["st"] = inp["danmyun"][i]["slab"]    if inp["danmyun"][i]["slab"]    else db["st"]
                mgt_path=os.path.join(mgt_dir,u"danmyun_{0}.txt".format(i+1))
                used_w = draw_dongbari(ms, ox, oy, db, mgt_path, dan_idx=i+1)
                ox += used_w + gap_between

            zwcad.ActiveDocument.Regen(1)
            messagebox.showinfo(u"\uc644\ub8cc",u"Excel \uae30\uc785 + \ub3c4\uba74 \uc0dd\uc131 \uc644\ub8cc!\n\ub2e8\uba74 {0}\uac1c".format(display_qty), parent=root)

        except Exception as e:
            err = traceback.format_exc()
            print(u"[ZWCAD 오류]\n{0}".format(err))
            messagebox.showerror(u"\uc624\ub958",u"ZWCAD \uc624\ub958:\n{0}".format(str(e)), parent=root)

    except Exception as e:
        err = traceback.format_exc()
        print(u"[예상치 못한 오류]\n{0}".format(err))
        messagebox.showerror(u"\uc608\uc0c1\uce58 \ubabb\ud55c \uc624\ub958",
                             u"{0}\n\n{1}".format(str(e), err), parent=root)

    finally:
        root.destroy()


if __name__=="__main__":
    main()
