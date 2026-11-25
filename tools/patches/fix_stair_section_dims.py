# -*- coding: utf-8 -*-
"""
fix_stair_section_dims.py
[수정] 계단실 / 계단실+보 단면의 수직 치수가 실제 수직재와 맞지 않던 문제

대상 : integrated.py (같은 폴더)
선행 : apply_stair_beam_ls_rs.py 까지 적용본

[증상]
  단면 왼쪽 수직 치수(잭 / n @ 1,725 / 상부재 / 유헤드 / 슬래브)를 항상
  '기준바닥에서 시작하는 기준 동바리' 로 그린다.
  그런데 계단은 기준 동바리가 A-A·B-B 중 한 단면(계단실+보는 보 하부)에만 있다.
  나머지 단면에는 그 구성의 수직재가 없어서 치수가 어느 수직재와도 안 맞는다.
    예) 오늘 단면 B-B : 치수는 '잭 380 + 4 @ 1,725' 인데
        B-B 슬래브 수직재 중 가장 높은 것은 바닥 178 에서 '잭 + 하부재 + 3 @ 1,725'

[고치는 것]
  그 단면에서 '가장 높은 수직재'(바닥이 가장 낮은 것)를 골라 그 구성대로 그린다.
    기준바닥 -> 그 수직재 바닥 (단차, 0 이면 생략)
    -> 잭 -> 하부재(있으면) -> n @ 1,725 -> 상부재 -> 유헤드 -> 슬래브
  상부재 / 유헤드 / 슬래브 / 층고 치수와 X 치수는 그대로.
  계단실+보는 슬래브 수직재 기준 (보 하부는 B-B/A-A 의 보 그룹에 나옴),
  C-C 는 그 단면의 가장 높은 수직재.
  기준 동바리가 있는 단면은 지금과 완전히 같다.
  탭3 '오프셋' 을 쓴 수동 계단실 단면은 건드리지 않는다.

안전 : 자체테스트 -> 앵커 전수 확인(각 1곳) -> 자동 백업 -> 치환 ->
       py_compile -> 실패 시 원복
사용 : python fix_stair_section_dims.py   (또는 더블클릭)
"""
import os
import sys
import shutil
import datetime
import py_compile

TARGET = "integrated.py"
GUARD = "def section_dims_col("
NEED = '"ls_user"'
ENCODINGS = ("utf-8", "cp949")

A_OLD = u'''def draw_dims_section(ms,ox,oy,gap,coords,spacings,length,height,slab_t,sec,gap_off=None,beam_gap=0):
'''
A_NEW = u'''def section_dims_col(levels, coords, sec, offset=0.0):
    # 단면 수직 치수에 쓸 '그 단면에서 가장 높은 수직재' 구성.
    # 기준바닥(0)에 서 있으면 None -> 예전 치수 그대로.
    # 반환: {"fr": 바닥, "jack", "lower": 하부재, "n": P17 개수, "x"}
    if not levels or not coords or abs(float(offset or 0.0)) > 1e-6:
        return None
    xs = [float(c) for c in coords if float(c) in levels]
    if not xs:
        return None
    xm = min(xs, key=lambda x: (float(levels[x]), x))
    fr = float(levels[xm])
    if fr < 0.5:
        return None
    bt = float(sec["jack"]) + int(sec["n_p17"]) * 1725.0
    jl, ul, nl, err = solve_stair_jack_composition(bt - fr)
    return {"fr": fr, "jack": float(jl), "lower": float(ul), "n": int(nl), "x": xm}


def draw_dims_section(ms,ox,oy,gap,coords,spacings,length,height,slab_t,sec,gap_off=None,beam_gap=0,col=None):
'''

B_OLD = u'''    # Y방향 수직재 구간
    dim_x=ox-DIM_OFF
    add_dim(ms,dim_x,oy,dim_x,oy+jack,dim_x-DIM_OFF,(oy+oy+jack)/2.0,"<>")
    y1=oy+jack; y2=oy+jack+n_p17*1725
    text="<>" if n_p17==1 else "{0} @ 1,725 = <>".format(n_p17)
    add_dim(ms,dim_x,y1,dim_x,y2,dim_x-DIM_OFF,(y1+y2)/2.0,text)
'''
B_NEW = u'''    # Y방향 수직재 구간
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
            add_dim(ms,dim_x,_y,dim_x,_y+_ul,dim_x-DIM_OFF,_y+_ul/2.0,"<>")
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
'''

C_OLD = u'''def draw_dims_section_stair(ms, ox, oy, gap, coords, spacings, length, h, st, sec,
                            stair_R, stair_N, offset=0.0):
'''
C_NEW = u'''def draw_dims_section_stair(ms, ox, oy, gap, coords, spacings, length, h, st, sec,
                            stair_R, stair_N, offset=0.0, floor_levels=None):
'''
D_OLD = u'''    draw_dims_section(ms, ox, oy + offset, gap, coords, spacings, length, h - offset, st, sec)
'''
D_NEW = u'''    # 수직 치수는 이 단면에서 가장 높은 수직재 기준 (기준 동바리가 없는 단면 대비)
    _col = section_dims_col(floor_levels, coords, sec, offset=offset)
    draw_dims_section(ms, ox, oy + offset, gap, coords, spacings, length, h - offset, st, sec,
                      col=_col)
'''

E_OLD = u'''    draw_dims_section_stair(ms, sec_ox_aa, oy, aa_gap, aa_coords, aa_spacings,
                            ls, h, st, sec_high, stair_R, stair_N, offset=stair_aa_offset)
'''
E_NEW = u'''    draw_dims_section_stair(ms, sec_ox_aa, oy, aa_gap, aa_coords, aa_spacings,
                            ls, h, st, sec_high, stair_R, stair_N, offset=stair_aa_offset,
                            floor_levels=floor_levels_aa)
'''
F_OLD = u'''    draw_dims_section_stair(ms, sec_ox_bb, oy, aa_gap, aa_coords, aa_spacings,
                            ls, h, st, sec_high, stair_R, stair_N, offset=stair_bb_offset)
'''
F_NEW = u'''    draw_dims_section_stair(ms, sec_ox_bb, oy, aa_gap, aa_coords, aa_spacings,
                            ls, h, st, sec_high, stair_R, stair_N, offset=stair_bb_offset,
                            floor_levels=floor_levels_bb)
'''
G_OLD = u'''    draw_dims_section(ms, sec_ox_cc, oy, bb_gap, bb_coords, bb_spacings,
                      ys, h, st, sec_high)
'''
G_NEW = u'''    draw_dims_section(ms, sec_ox_cc, oy, bb_gap, bb_coords, bb_spacings,
                      ys, h, st, sec_high,
                      col=section_dims_col(_cc_levels, bb_coords, sec_high))
'''
H_OLD = u'''        draw_dims_section(ms, _ox, oy, L["left_gap"],
                          [c + x_off for c in aa_coords], aa_spacings,
                          total_ls, h_eff, st, sec_slab,
                          gap_off=300, beam_gap=bg)
'''
H_NEW = u'''        draw_dims_section(ms, _ox, oy, L["left_gap"],
                          [c + x_off for c in aa_coords], aa_spacings,
                          total_ls, h_eff, st, sec_slab,
                          gap_off=300, beam_gap=bg,
                          col=section_dims_col(_fl, list(left_coords) + list(right_coords),
                                               sec_slab))
'''
I_OLD = u'''    draw_dims_section(ms, sec_ox_cc, oy, L["bb_gap"], bb_coords, bb_spacings,
                      ys, h_eff, _st_cc, _sec_cc)
'''
I_NEW = u'''    draw_dims_section(ms, sec_ox_cc, oy, L["bb_gap"], bb_coords, bb_spacings,
                      ys, h_eff, _st_cc, _sec_cc,
                      col=section_dims_col(_cc_levels, bb_coords, _sec_cc))
'''

PATCHES = [
    (u"A 수직재 선택 함수 + 치수 함수 인자", A_OLD, A_NEW),
    (u"B 수직 치수를 그 수직재 구성으로", B_OLD, B_NEW),
    (u"C 계단 치수 함수 인자", C_OLD, C_NEW),
    (u"D 계단 치수 함수 본문", D_OLD, D_NEW),
    (u"E 계단실 A-A", E_OLD, E_NEW),
    (u"F 계단실 B-B", F_OLD, F_NEW),
    (u"G 계단실 C-C", G_OLD, G_NEW),
    (u"H 계단실+보 A-A / B-B", H_OLD, H_NEW),
    (u"I 계단실+보 C-C", I_OLD, I_NEW),
]


def selftest():
    print(u"[자체테스트]")
    ok = True
    P17 = 1725

    def solve_stair_jack_composition(remaining):
        best = None
        for ul in (0, 216, 432, 648, 863, 1079, 1291, 1507):
            for n in range(0, 12):
                j = remaining - ul - n * P17
                if 190 - 1e-6 <= j <= 400 + 1e-6 and (best is None or n > best[2]):
                    best = (j, ul, n, 0.0)
        return best

    dims = []
    ns = {"solve_stair_jack_composition": solve_stair_jack_composition,
          "add_dim": lambda ms, x1, y1, x2, y2, dx, dy, t: dims.append((round(y1, 1), round(y2, 1), t)),
          "format_dim_group": lambda c, s: "<>"}
    src = A_NEW + u"    DIM_OFF = 600; DIM_GAP = 300\n    jack=sec['jack']; n_p17=sec['n_p17']\n" + B_NEW
    exec(compile(src, "<A>", "exec"), ns)
    f = ns["section_dims_col"]
    sec = {"jack": 380, "n_p17": 4, "upper": 0, "top": 388}
    # B-B: 가장 높은 수직재 바닥 178 (구성은 기존 계단 잭 계산이 정함)
    col = f({1.0: 1596.0, 2.0: 178.0, 3.0: 3536.0}, [1.0, 2.0, 3.0], sec)
    if not col or col["fr"] != 178.0:
        print(u"   X  수직재 선택 {0}".format(col)); ok = False
    else:
        end = col["fr"] + col["jack"] + col["lower"] + col["n"] * 1725
        print(u"   O  B-B 대표 수직재: 바닥 178 -> 잭 {0:.0f} + 하부 {1:.0f} + {4} @ 1725 "
              u"(끝 {2:.0f} = 기준높이 {3})".format(col["jack"], col["lower"], end, 380 + 4 * 1725, col["n"]))
        if abs(end - (380 + 4 * 1725)) > 1e-6:
            ok = False
    if f({1.0: 0.0, 2.0: 500.0}, [1.0, 2.0], sec) is not None:
        print(u"   X  기준 동바리가 있는 단면은 None 이어야 함"); ok = False
    else:
        print(u"   O  기준 동바리가 있는 단면은 예전 치수 그대로")
    if f({1.0: 178.0}, [1.0], sec, offset=300.0) is not None:
        print(u"   X  오프셋 단면은 건드리지 않아야 함"); ok = False
    else:
        print(u"   O  수동 오프셋 단면은 예전 그대로")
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
        print(u"[중단] apply_stair_beam_ls_rs.py 까지 먼저 적용하세요.")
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
    print(u"[완료] 계단 단면 수직 치수가 그 단면의 가장 높은 수직재 구성으로 그려집니다.")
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
