# -*- coding: utf-8 -*-
"""
apply_wall_tie_color6.py
[벽연결재] 도면 색을 240 -> 6 (사용자 지정, 패치 69)

대상 : integrated.py (같은 폴더)
선행 : apply_beam_side_spacing_input.py (패치 68)

[바뀌는 것]
  평면 / A-A / B-B 에 그리는 벽연결재 폴리선(선 + 단면의 사각 표시) 색 = ACI 6.
  WALL_TIE_COLOR 상수 한 곳만 바꾼다. 폭(20) / 위치 / MGT / 엑셀 은 그대로.
  같은 그리기 함수를 쓰는 보 거푸집 XCLIP 경계선(색 4) / 플랫타이(색 2) 는 색을 따로
  넘기므로 바뀌지 않는다.

안전 : 자체테스트 -> 앵커 전수 확인(각 1곳) -> 자동 백업 -> 치환 ->
       py_compile -> 실패 시 원복
사용 : python apply_wall_tie_color6.py   (또는 더블클릭)
"""
import os
import sys
import shutil
import datetime
import py_compile

TARGET = "integrated.py"
GUARD = "WALL_TIE_COLOR  = 6          # 도면 색(ACI) (패치 69)"
NEED = "def beam_sp_parse("
ENCODINGS = ("utf-8", "cp949")

A_OLD = u'''WALL_TIE_COLOR  = 240        # 도면 색(ACI). 선홍색이 아니면 이 값만 바꾼다
'''
A_NEW = u'''WALL_TIE_COLOR  = 6          # 도면 색(ACI) (패치 69). 바꾸려면 이 값만 바꾼다
'''

PATCHES = [
    (u"A 벽연결재 색 6", A_OLD, A_NEW),
]


def selftest():
    print(u"[자체테스트]")
    ns = {}
    try:
        exec(A_NEW, ns)
    except SyntaxError as e:
        print(u"   X  문법: {0}".format(e))
        print(u"\n   => 실패")
        return False
    if ns.get("WALL_TIE_COLOR") != 6 or GUARD not in A_NEW:
        print(u"   X  값 {0}".format(ns.get("WALL_TIE_COLOR")))
        print(u"\n   => 실패")
        return False
    print(u"   O  WALL_TIE_COLOR = 6")
    print(u"\n   => 통과")
    return True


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
        print(u"[중단] apply_beam_side_spacing_input.py (패치 68) 까지 먼저 적용하세요.")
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
    print(u"[완료] 벽연결재 도면 색 = 6.")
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
