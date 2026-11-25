# -*- coding: utf-8 -*-
"""
fix_stair_bb_rise.py
계단실 B-B 를 안 읽었을 때 A-A 와 같은 높이로 그려지던 문제 (패치 46)

대상 : integrated.py (같은 폴더)
선행 : fix_stair_y_fallback.py 까지 적용본 (패치 1~45)

[증상]  B-B 단면은 계단을 오르며 동바리가 낮아져야 하는데,
        A-A 와 높이가 같고 방향만 반대로 나온다.
[원인]  B-B 프로파일을 안 읽고 B-B 오프셋도 0(기본값)이면
        'A-A 반대 방향 + 높이차 0' 으로 가정해서 그렸다.
        (B-B 를 읽으면 CAD 절대 Y 로 높이를 잡으므로 정상 - 시험으로 확인)
[고치는 것]
  B-B 를 안 읽었고 B-B 오프셋이 0 이면:
    'A-A 계단이 끝나는 계단참 높이에서 시작해 반대 방향으로 오르는 계단(리턴 플라이트)'
    으로 본다. 오프셋 = A-A 프로파일 최고 바닥 높이 (프로파일 없으면 R x N).
  B-B 를 읽었거나 B-B 오프셋을 직접 넣었으면 지금 그대로.
  A-A 프로파일의 바닥 기준 보정(_stair_shift)도 같은 기준으로 맞춘다.
  STAIR_BB_AUTO_RISE = False 로 하면 예전처럼 (같은 높이, 방향만 반대).

안전 : 자체테스트 -> 앵커 전수 확인(각 1곳) -> 자동 백업 -> 치환 ->
       py_compile -> 실패 시 원복
사용 : python fix_stair_bb_rise.py   (또는 더블클릭)
"""
import os
import sys
import shutil
import datetime
import py_compile

TARGET = "integrated.py"
GUARD = "STAIR_BB_AUTO_RISE"
NEED = u"# 마지막 수단: 조건을 맞추는 조합이 없는 YS"
ENCODINGS = ("utf-8", "cp949")

A_OLD = u'''def stair_floor_levels_from_profile(prof, h_coords, base_y, label=""):
'''
A_NEW = u'''STAIR_BB_AUTO_RISE = True   # B-B 미읽음 + 오프셋 0 -> A-A 계단 끝 높이에서 시작하는 리턴 계단으로


''' + A_OLD

B_OLD = u'''    stair_dir_bb = "RL" if stair_dir == "LR" else "LR"
    if _prof_bb is not None:
        floor_levels_bb = stair_floor_levels_from_profile(_prof_bb, aa_coords, _base_y, label="BB")
'''
B_NEW = u'''    stair_dir_bb = "RL" if stair_dir == "LR" else "LR"
    # B-B 를 안 읽었고 오프셋도 0 이면: A-A 계단이 끝나는 계단참에서 시작해
    # 반대 방향으로 오르는 계단으로 본다 (예전: 같은 높이에서 방향만 반대).
    _bb_auto = False
    if _prof_bb is None and not stair_bb_offset and STAIR_BB_AUTO_RISE:
        if _prof_aa is not None:
            stair_bb_offset = float(_prof_aa["y_max"]) - float(_base_y)
        else:
            stair_bb_offset = float(stair_R) * float(stair_N)
        _bb_auto = stair_bb_offset > 0
        if _bb_auto:
            print(u"[계단실] B-B 미읽음 - A-A 계단 끝(+{0:.0f}) 에서 반대 방향으로 오르는 "
                  u"계단으로 그립니다. 실제와 다르면 B-B 를 읽거나 B-B 오프셋을 넣으세요."
                  .format(stair_bb_offset))
    if _prof_bb is not None:
        floor_levels_bb = stair_floor_levels_from_profile(_prof_bb, aa_coords, _base_y, label="BB")
'''

C_OLD = u'''        if _prof_bb is not None:
            floor_levels_bb = dict((x, v - _stair_shift) for x, v in floor_levels_bb.items())
'''
C_NEW = u'''        if _prof_bb is not None or (_bb_auto and _prof_aa is not None):
            floor_levels_bb = dict((x, v - _stair_shift) for x, v in floor_levels_bb.items())
'''

PATCHES = [
    (u"A 설정값", A_OLD, A_NEW),
    (u"B B-B 미읽음이면 리턴 계단으로", B_OLD, B_NEW),
    (u"C 바닥 기준 보정 같이", C_OLD, C_NEW),
]


def selftest():
    print(u"[자체테스트]")
    ok = True
    for name, _o, new in PATCHES:
        if name.startswith(u"A"):
            frag = new + u"    pass\n"
        elif name.startswith(u"B"):
            frag = u"def f():\n" + new + u"\n"
        else:
            frag = u"def f():\n    if 1:\n" + new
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
        print(u"[중단] fix_stair_y_fallback.py 까지 먼저 적용하세요.")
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
    print(u"[완료] B-B 미읽음이면 A-A 계단 끝에서 반대 방향으로 오르는 계단으로 그립니다.")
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
