# -*- coding: utf-8 -*-
"""
apply_beam_form_ply_ext.py
[보 거푸집 상세 5] 보 하부 12 합판을 양쪽 35 씩 더 내민다 (패치 55)

대상 : integrated.py (같은 폴더)
선행 : fix_cancel_no_rerun.py (패치 54)

[바뀌는 것]
  합판 내민 길이: 유로폼 바깥면 + 버팀목 폭 50  ->  + 50 + 35 (= 보 옆면에서 148.5)
  BEAM_FORM_PLY_EXT = 35.0 (설정값). 다른 부재(각관 250 / 가새 / 장선)는 그대로.
  BEAM_FORM_DETAIL = False 면 예전 도면 그대로. MGT / 엑셀은 바뀌지 않는다.

안전 : 자체테스트 -> 앵커 전수 확인(각 1곳) -> 자동 백업 -> 치환 ->
       py_compile -> 실패 시 원복
사용 : python apply_beam_form_ply_ext.py   (또는 더블클릭)
"""
import os
import sys
import shutil
import datetime
import py_compile

TARGET = "integrated.py"
GUARD = "BEAM_FORM_PLY_EXT"
NEED = "# 취소 / 창 X: [적용] 이 남긴 ok 를 지운다"
ENCODINGS = ("utf-8", "cp949")

A_OLD = u'''BEAM_FORM_PLY_T     = 12.0    # 보 하부 합판
'''
A_NEW = u'''BEAM_FORM_PLY_T     = 12.0    # 보 하부 합판
BEAM_FORM_PLY_EXT   = 35.0    # 합판을 버팀목 바깥으로 더 내미는 길이 (양쪽)
'''

B_OLD = u'''    draw_rect(ms, xl - e - s, y_ply, xr + e + s, yb)
'''
B_NEW = u'''    draw_rect(ms, xl - e - s - BEAM_FORM_PLY_EXT, y_ply,
              xr + e + s + BEAM_FORM_PLY_EXT, yb)
'''

PATCHES = [
    (u"A 설정값", A_OLD, A_NEW),
    (u"B 합판 내민 길이", B_OLD, B_NEW),
]


def selftest():
    print(u"[자체테스트]")
    ok = True
    for name, _o, new in PATCHES:
        frag = new if name.startswith(u"A") else u"def f():\n" + new
        try:
            compile(frag, name, "exec")
            print(u"   O  {0} 문법".format(name))
        except SyntaxError as e:
            print(u"   X  {0} 문법: {1}".format(name, e)); ok = False
    if ok:
        rec = []
        ns = {"BEAM_FORM_PLY_EXT": 35.0, "xl": 0.0, "xr": 500.0, "e": 63.5, "s": 50.0,
              "y_ply": -12.0, "yb": 0.0, "ms": None,
              "draw_rect": lambda ms, a, b, c, d: rec.append((a, b, c, d))}
        exec(u"if 1:\n" + B_NEW, ns)
        if rec != [(-148.5, -12.0, 648.5, 0.0)]:
            print(u"   X  합판 {0}".format(rec)); ok = False
        else:
            print(u"   O  보 500: 합판 -148.5 ~ 648.5 (보 옆면에서 148.5)")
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
        print(u"[중단] fix_cancel_no_rerun.py (패치 54) 까지 먼저 적용하세요.")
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
    print(u"[완료] 보 하부 합판 양쪽 35 더 내밈 (BEAM_FORM_PLY_EXT)")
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
