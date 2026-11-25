# -*- coding: utf-8 -*-
"""
fix_stair_outline_dims.py
계단실 단면 외곽선 / 세로 치수 정리 (패치 47)

대상 : integrated.py (같은 폴더)
선행 : fix_stair_bb_rise.py 까지 적용본 (패치 1~46)

[증상]
  1) B-B(및 R/T/N 입력 A-A) 외곽 박스가 슬래브까지 안 닿고 중간에서 끝남
  2) B-B 세로 치수가 슬래브를 넘어가고 150 / 1,079 글자가 겹침 (전체 4,126 과 합 불일치)
  3) C-C 등 '바닥 -> 잭 -> 하부재' 치수에서 짧은 치수(264 / 432) 글자가 겹침
[원인]
  1) 박스 높이를 '층고 - 오프셋 - 계단높이' 로 넘김 (프로파일 박스는 층고 전체)
  2) 오프셋이 있으면 '가장 높은 수직재' 치수 대신, 기준 구성(잭 + 1,725 x n ...)을
     오프셋 위에 그대로 쌓음
  3) 짧은 치수 둘이 같은 치수선에 붙어 있음
[고치는 것]
  1) 박스: 계단 시작 높이 ~ 슬래브 상단
  2) 오프셋 단면도 C-C 처럼 '바닥 높이 -> 잭 -> 하부재 -> 1,725 x n -> 상부재 -> 유헤드
     -> 슬래브' (그 단면에서 가장 높은 수직재 기준). 층고선은 기준 바닥부터 전체.
     (바닥 높이 floor_levels 에는 오프셋이 이미 들어 있다)
  3) 잭 또는 하부재가 600 미만이면 하부재 치수를 안쪽 치수선(유헤드 치수 자리)으로

안전 : 자체테스트 -> 앵커 전수 확인(각 1곳) -> 자동 백업 -> 치환 ->
       py_compile -> 실패 시 원복
사용 : python fix_stair_outline_dims.py   (또는 더블클릭)
"""
import os
import sys
import shutil
import datetime
import py_compile

TARGET = "integrated.py"
GUARD = u"# 오프셋은 floor_levels 에 이미 들어 있다"
NEED = "STAIR_BB_AUTO_RISE"
ENCODINGS = ("utf-8", "cp949")

A_OLD = u'''    _col = section_dims_col(floor_levels, coords, sec, offset=offset)
    draw_dims_section(ms, ox, oy + offset, gap, coords, spacings, length, h - offset, st, sec,
                      col=_col)
'''
A_NEW = u'''    # 오프셋은 floor_levels 에 이미 들어 있다 -> 기준 바닥(oy) 에서 '가장 높은 수직재'
    # 구성으로 그린다 (C-C 와 같은 방식). 예전: oy 를 오프셋만큼 올리고 기준 구성을
    # 그대로 쌓아 슬래브를 넘어가고 글자가 겹쳤다.
    if floor_levels:
        _col = section_dims_col(floor_levels, coords, sec)
        draw_dims_section(ms, ox, oy, gap, coords, spacings, length, h, st, sec, col=_col)
        return
    _col = section_dims_col(floor_levels, coords, sec, offset=offset)
    draw_dims_section(ms, ox, oy + offset, gap, coords, spacings, length, h - offset, st, sec,
                      col=_col)
'''

B_OLD = u'''        _ul=float(col.get("lower",0.0))
        if _ul>0.5:
            add_dim(ms,dim_x,_y,dim_x,_y+_ul,dim_x-DIM_OFF,_y+_ul/2.0,"<>")
            _y+=_ul
'''
B_NEW = u'''        _ul=float(col.get("lower",0.0))
        if _ul>0.5:
            # 잭 / 하부재가 짧으면 글자가 겹치므로 하부재는 안쪽 치수선(유헤드 자리)에
            _ul_off = DIM_GAP if (_jl < 600 or _ul < 600) else DIM_OFF
            add_dim(ms,dim_x,_y,dim_x,_y+_ul,dim_x-_ul_off,_y+_ul/2.0,"<>")
            _y+=_ul
'''

C_OLD = u'''        draw_stair_outline(ms, sec_ox_aa, oy + stair_aa_offset, ls, stair_R, stair_N, stair_T, stair_dir,
                           h - stair_aa_offset - total_rise)
'''
C_NEW = u'''        draw_stair_outline(ms, sec_ox_aa, oy + stair_aa_offset, ls, stair_R, stair_N, stair_T, stair_dir,
                           h - stair_aa_offset)      # 박스: 계단 시작 ~ 슬래브 상단
'''

D_OLD = u'''        draw_stair_outline(ms, sec_ox_bb, oy + stair_bb_offset, ls, stair_R, stair_N, stair_T, stair_dir_bb,
                           h - stair_bb_offset - total_rise)
'''
D_NEW = u'''        draw_stair_outline(ms, sec_ox_bb, oy + stair_bb_offset, ls, stair_R, stair_N, stair_T, stair_dir_bb,
                           h - stair_bb_offset)      # 박스: 계단 시작 ~ 슬래브 상단
'''

PATCHES = [
    (u"A 계단 단면 세로 치수 (오프셋 단면)", A_OLD, A_NEW),
    (u"B 짧은 잭 / 하부재 치수 겹침", B_OLD, B_NEW),
    (u"C A-A 외곽 박스 (R/T/N 입력)", C_OLD, C_NEW),
    (u"D B-B 외곽 박스", D_OLD, D_NEW),
]


def selftest():
    print(u"[자체테스트]")
    ok = True
    for name, _o, new in PATCHES:
        if name.startswith(u"A"):
            frag = u"def f():\n" + new
        elif name.startswith(u"B"):
            frag = u"def f():\n    if 1:\n" + new
        else:
            frag = u"def f():\n    if 1:\n        pass\n    else:\n" + new
        try:
            compile(frag, name, "exec")
            print(u"   O  {0} 문법".format(name))
        except SyntaxError as e:
            print(u"   X  {0} 문법: {1}".format(name, e)); ok = False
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
        print(u"[중단] fix_stair_bb_rise.py 까지 먼저 적용하세요.")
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
    print(u"[완료] 계단실 외곽 박스 / 세로 치수 정리")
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
