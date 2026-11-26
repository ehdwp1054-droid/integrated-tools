# -*- coding: utf-8 -*-
"""
apply_deck_ss_and_thick_dims.py
[데크 상세표시 + 두꺼운 쪽 치수] (패치 62)

대상 : integrated.py (같은 폴더)
선행 : apply_slab_lr_thickness.py (패치 61)

[바뀌는 것]
  1. 데크 A-A 상세표시 (사용자 지정). 데크는 양옆 확장 수직재에 유헤드가 없으므로
       ssa : 일반 보의 ssd 자리 = 보 하부 첫 수직재 유헤드
       ssd : 일반 보의 sse 자리 = 보 우측 하단 (보 거푸집)
       sse : 일반 보의 ssf 자리 = 보 우측 하단 + 300
       ssb : 좌측 확장 칸의 맨 위 가새,  ssc : 좌측 확장 수직재 잭
     데크+RC보 / 하부경사+데크 둘 다 (하부경사는 ssc 를 그 바닥 높이에, ssb 는 실제 그린 가새).
     B-B 는 그대로.
  2. 좌우 슬래브 두께가 다를 때 (패치 61) A-A 수직 치수 / 층고선을 두꺼운 쪽에
     (오른쪽이 두꺼우면 단면 오른쪽, 두꺼운 쪽 수직재 구성 / 슬래브 두께로).
     draw_dims_section 에 side 인자 ("L" 기본 = 지금과 같음).
  데크가 아니고 좌우 두께가 같은 단면은 도면이 지금과 같다. MGT / 엑셀 변화 없음.

안전 : 자체테스트 -> 앵커 전수 확인(각 1곳) -> 자동 백업 -> 치환 ->
       py_compile -> 실패 시 원복
사용 : python apply_deck_ss_and_thick_dims.py   (또는 더블클릭)
"""
import os
import sys
import shutil
import datetime
import py_compile

TARGET = "integrated.py"
GUARD = "def draw_section_ss_blocks_deck("
NEED = "def slab_lr_parse("
ENCODINGS = ("utf-8", "cp949")

# ── A: 데크 A-A 상세표시 함수 (draw_beam_connect 앞) ──
A_OLD = u'''def draw_beam_connect(ms,sec_ox,oy,sec_beam,last_left_x,first_right_x,beam_gap,upper_beam,beam_half=304.5,is_deck=False,beam_gap_r=None):
'''
A_NEW = u'''def draw_section_ss_blocks_deck(ms, ox, oy, sec, coords, spacings, outline_ox, height,
                                ls, beam_w, beam_h, floor_rise=0.0, ssb_at=None):
    """
    데크 A-A 상세표시 (사용자 지정). 양옆 확장 수직재는 유헤드가 없으므로
      ssa = 보 하부 첫 수직재 유헤드 (일반 보 ssd 자리)
      ssd = 보 우측 하단 (일반 보 sse 자리),  sse = 그 위 300 (일반 보 ssf 자리)
      ssb = 좌측 확장 칸 맨 위 가새,  ssc = 좌측 확장 수직재 잭
    coords = 데크 수직재 [확장좌] + 보 하부 + [확장우], spacings = 그 간격.
    ssb_at: 계단식(하부경사) 단면에서 실제 그린 가새 위치 (None 이면 평탄 규칙).
    """
    ox = float(ox); oy = float(oy)
    jack = sec["jack"]; n_p17 = sec["n_p17"]; upper = sec["upper"]
    left_x = ox + float(coords[0])
    if len(coords) > 1:
        insert_block(ms, "ssa", ox + float(coords[1]),
                     oy + jack + n_p17 * 1725 + upper + sec["top"])
    if ssb_at is not None:
        if ssb_at:
            insert_block(ms, "ssb", float(ssb_at[0]), float(ssb_at[1]))
    else:
        v_levels = [1725] * n_p17 + ([upper] if upper > 0 else [])
        h_sp = spacings[0] if spacings else 0
        for _i in range(len(v_levels) - 1, -1, -1):
            if v_levels[_i] in BRACE_V and h_sp in BRACE_H:
                insert_block(ms, "ssb", left_x + 130.25, oy + jack + sum(v_levels[:_i]))
                break
    insert_block(ms, "ssc", left_x, oy + float(floor_rise))
    bx2 = float(outline_ox) + float(ls) + float(beam_w)
    by_bot = oy + float(height) - float(beam_h)
    insert_block(ms, "ssd", bx2, by_bot)
    insert_block(ms, "sse", bx2, by_bot + 300.0)


def draw_beam_connect(ms,sec_ox,oy,sec_beam,last_left_x,first_right_x,beam_gap,upper_beam,beam_half=304.5,is_deck=False,beam_gap_r=None):
'''

# ── B: 데크+RC보 A-A ──
B_OLD = u'''        # A-A 단면도 ss블록 (보 있는 경우, 데크는 슬래브측 ss블록 생략)
'''
B_NEW = u'''        # 데크 A-A 상세표시 (ssd 자리 ssa / sse 자리 ssd / ssf 자리 sse)
        if is_deck and sec_beam and deck_coords is not None:
            draw_section_ss_blocks_deck(ms,sec_ox,oy,sec_beam,deck_coords,deck_spacings,
                                        outline_ox,h,ls,beam_w,beam_h)
        # A-A 단면도 ss블록 (보 있는 경우, 데크는 슬래브측 ss블록 생략)
'''

# ── C: 하부경사+데크 A-A ──
C_OLD = u'''                      total_ls, h_eff, beam_h, sec_beam,
                      gap_off=600, beam_gap=0)

    # ═════ B-B (평탄, 보 하부를 받치는 Y방향) ═════
'''
C_NEW = u'''                      total_ls, h_eff, beam_h, sec_beam,
                      gap_off=600, beam_gap=0)
    draw_section_ss_blocks_deck(ms, sec_ox, oy, sec_beam, deck_coords, deck_spacings,
                                outline_ox, h_eff, ls, beam_w, beam_h,
                                floor_rise=_ss_floor_rise(floor_levels, deck_coords),
                                ssb_at=_ss_pick_brace(sec_ox, deck_coords))

    # ═════ B-B (평탄, 보 하부를 받치는 Y방향) ═════
'''

# ── D: 치수 side 인자 ──
D_OLD = u'''def draw_dims_section(ms,ox,oy,gap,coords,spacings,length,height,slab_t,sec,gap_off=None,beam_gap=0,col=None):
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
    if col is not None:
        # 이 단면에서 가장 높은 수직재 구성 (계단: 기준 동바리가 없는 단면)
        # 바닥 -> 잭 -> 하부재 -> n @ 1725 끝이 기준높이와 같은 자리라
        # 아래 상부재 / 유헤드 / 슬래브 치수는 그대로 이어진다.
        _y=oy
        _fr=float(col.get("fr",0.0))
        if _fr>0.5:
            add_dim(ms,dim_x,_y,dim_x,_y+_fr,dim_x-DIM_OFF,_y+_fr/2.0,"<>")
            _y+=_fr
        _jl=float(col["jack"])
        add_dim(ms,dim_x,_y,dim_x,_y+_jl,dim_x-DIM_OFF,_y+_jl/2.0,"<>")
        _y+=_jl
        _ul=float(col.get("lower",0.0))
        if _ul>0.5:
            # 잭 / 하부재가 짧으면 글자가 겹치므로 하부재는 안쪽 치수선(유헤드 자리)에
            _ul_off = DIM_GAP if (_jl < 600 or _ul < 600) else DIM_OFF
            add_dim(ms,dim_x,_y,dim_x,_y+_ul,dim_x-_ul_off,_y+_ul/2.0,"<>")
            _y+=_ul
        _nl=int(col.get("n",0))
        if _nl>0:
            text="<>" if _nl==1 else "{0} @ 1,725 = <>".format(_nl)
            add_dim(ms,dim_x,_y,dim_x,_y+_nl*1725,dim_x-DIM_OFF,_y+_nl*1725/2.0,text)
    else:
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

'''
D_NEW = u'''def draw_dims_section(ms,ox,oy,gap,coords,spacings,length,height,slab_t,sec,gap_off=None,beam_gap=0,col=None,side="L"):
    # side="R": 수직 치수 / 층고선을 단면 오른쪽에 (좌우 슬래브 두께가 다르고 오른쪽이 두꺼울 때)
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
    _sg = 1.0 if side == "R" else -1.0
    _bx = (ox+length) if side == "R" else ox
    dim_x=_bx+_sg*DIM_OFF
    if col is not None:
        # 이 단면에서 가장 높은 수직재 구성 (계단: 기준 동바리가 없는 단면)
        # 바닥 -> 잭 -> 하부재 -> n @ 1725 끝이 기준높이와 같은 자리라
        # 아래 상부재 / 유헤드 / 슬래브 치수는 그대로 이어진다.
        _y=oy
        _fr=float(col.get("fr",0.0))
        if _fr>0.5:
            add_dim(ms,dim_x,_y,dim_x,_y+_fr,dim_x+_sg*DIM_OFF,_y+_fr/2.0,"<>")
            _y+=_fr
        _jl=float(col["jack"])
        add_dim(ms,dim_x,_y,dim_x,_y+_jl,dim_x+_sg*DIM_OFF,_y+_jl/2.0,"<>")
        _y+=_jl
        _ul=float(col.get("lower",0.0))
        if _ul>0.5:
            # 잭 / 하부재가 짧으면 글자가 겹치므로 하부재는 안쪽 치수선(유헤드 자리)에
            _ul_off = DIM_GAP if (_jl < 600 or _ul < 600) else DIM_OFF
            add_dim(ms,dim_x,_y,dim_x,_y+_ul,dim_x+_sg*_ul_off,_y+_ul/2.0,"<>")
            _y+=_ul
        _nl=int(col.get("n",0))
        if _nl>0:
            text="<>" if _nl==1 else "{0} @ 1,725 = <>".format(_nl)
            add_dim(ms,dim_x,_y,dim_x,_y+_nl*1725,dim_x+_sg*DIM_OFF,_y+_nl*1725/2.0,text)
    else:
        add_dim(ms,dim_x,oy,dim_x,oy+jack,dim_x+_sg*DIM_OFF,(oy+oy+jack)/2.0,"<>")
        y1=oy+jack; y2=oy+jack+n_p17*1725
        text="<>" if n_p17==1 else "{0} @ 1,725 = <>".format(n_p17)
        add_dim(ms,dim_x,y1,dim_x,y2,dim_x+_sg*DIM_OFF,(y1+y2)/2.0,text)
    if upper>0:
        y1=oy+jack+n_p17*1725; y2=y1+upper
        add_dim(ms,dim_x,y1,dim_x,y2,dim_x+_sg*DIM_OFF,(y1+y2)/2.0,"<>")
    top_y=oy+jack+n_p17*1725+upper
    add_dim(ms,dim_x,top_y,dim_x,top_y+top,dim_x+_sg*DIM_GAP,top_y+top/2.0,"<>")
    add_dim(ms,dim_x,oy+height-slab_t,dim_x,oy+height,dim_x+_sg*DIM_OFF,oy+height-slab_t/2.0,"<>")
    _hx=_bx+_sg*1200
    add_dim(ms,_hx,oy,_hx,oy+height,_hx+_sg*DIM_OFF,oy+height/2.0,"<>")  # 층고선: 바깥 1200

'''

# ── E: 좌우 슬래브 다르면 치수는 두꺼운 쪽 ──
E_OLD = u'''        _dim_st_aa = beam_h if is_deck else _st_l
        _dim_sec_aa = sec_beam if (is_deck and sec_beam) else sec_slab_l
'''
E_NEW = u'''        # 좌우 슬래브 두께가 다르면 수직 치수는 두꺼운 쪽 (오른쪽이 두꺼우면 오른쪽에)
        _dim_side = "R" if (not is_deck and _st_r > _st_l + 0.5) else "L"
        _dim_st_aa = beam_h if is_deck else (_st_r if _dim_side == "R" else _st_l)
        _dim_sec_aa = sec_beam if (is_deck and sec_beam) else (sec_slab_r if _dim_side == "R" else sec_slab_l)
'''
F_OLD = u'''            draw_dims_section(ms,outline_ox,oy,left_gap,[c+ls+beam_w/2.0 for c in aa_coords],aa_spacings,plan_total,h,_dim_st_aa,_dim_sec_aa,gap_off=300,beam_gap=beam_gap)
'''
F_NEW = u'''            draw_dims_section(ms,outline_ox,oy,left_gap,[c+ls+beam_w/2.0 for c in aa_coords],aa_spacings,plan_total,h,_dim_st_aa,_dim_sec_aa,gap_off=300,beam_gap=beam_gap,side=_dim_side)
'''

PATCHES = [
    (u"A 데크 상세표시 함수", A_OLD, A_NEW),
    (u"B 데크+RC보 A-A", B_OLD, B_NEW),
    (u"C 하부경사+데크 A-A", C_OLD, C_NEW),
    (u"D 치수 side 인자", D_OLD, D_NEW),
    (u"E 두꺼운 쪽 치수 값", E_OLD, E_NEW),
    (u"F 두꺼운 쪽 치수 호출", F_OLD, F_NEW),
]


def selftest():
    print(u"[자체테스트]")
    ok = True
    wrap = {
        u"A": lambda n: n + u"    pass\n",
        u"B": lambda n: u"def f():\n    if 1:\n" + n + u"        pass\n",
        u"C": lambda n: u"def f():\n    g(a,\n" + n,
        u"D": lambda n: n,
        u"E": lambda n: u"def f():\n    if 1:\n" + n,
        u"F": lambda n: u"def f():\n    if 1:\n        if 1:\n" + n,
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
    # 동작 1: 데크 상세표시 위치
    rec = []
    ns = {"BRACE_V": [863, 1079, 1291, 1507, 1725], "BRACE_H": [609, 914, 1219],
          "insert_block": lambda ms, n, x, y, *a, **k: rec.append((n, round(x, 2), round(y, 2)))}
    exec(A_NEW.split(u"def draw_beam_connect(")[0], ns)
    sec = {"jack": 300, "n_p17": 2, "upper": 1291, "top": 300.0}
    ns["draw_section_ss_blocks_deck"](None, 1000.0, 0.0, sec, [-1523.5, -304.5, 304.5, 1523.5],
                                      [1219, 609, 1219], 0.0, 4000.0, 3000.0, 500.0, 800.0)
    want = [("ssa", 695.5, 5341.0), ("ssb", -393.25, 3750.0), ("ssc", -523.5, 0.0),
            ("ssd", 3500.0, 3200.0), ("sse", 3500.0, 3500.0)]
    if rec != want:
        print(u"   X  데크 상세표시 {0}".format(rec)); ok = False
    else:
        print(u"   O  데크 상세표시: ssa 보 하부 유헤드 / ssb 확장칸 가새 / ssc 잭 / ssd 보 우측 하단 / sse +300")
    # 동작 2: 치수 L 은 예전과 같은 좌표, R 은 거울
    dims = {}
    for key, txt in ((u"old", D_OLD), (u"L", D_NEW), (u"R", D_NEW)):
        got = []
        ns2 = {"add_dim": lambda ms, *a: got.append(a), "format_dim_group": lambda c, s: u"g"}
        exec(txt, ns2)
        sec2 = {"jack": 300, "n_p17": 2, "upper": 1291, "top": 300.0}
        if key == u"R":
            ns2["draw_dims_section"](None, 0.0, 0.0, 300.0, [], [1219], 6500.0, 4000.0, 250.0, sec2, side="R")
        else:
            ns2["draw_dims_section"](None, 0.0, 0.0, 300.0, [], [1219], 6500.0, 4000.0, 250.0, sec2)
        dims[key] = got
    if dims[u"old"] != dims[u"L"]:
        print(u"   X  치수 L 이 예전과 다름"); ok = False
    elif dims[u"R"][-1][0] != 6500.0 + 1200 or dims[u"R"][-2][0] != 6500.0 + 600:
        print(u"   X  치수 R 위치 {0}".format(dims[u"R"][-2:])); ok = False
    else:
        print(u"   O  치수 L = 예전 그대로 / R = 오른쪽 600 (층고선 1200)")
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
        print(u"[중단] apply_slab_lr_thickness.py (패치 61) 까지 먼저 적용하세요.")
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
    print(u"[완료] 데크 A-A 상세표시(ssa~sse) / 좌우 슬래브 다를 때 치수는 두꺼운 쪽")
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
