# -*- coding: utf-8 -*-
"""
fix_stair_beam_bb_joist.py
[계단실+보] B-B 단면에 슬래브 장선(js50) 이 빠지던 것 (패치 58)

대상 : integrated.py (같은 폴더)
선행 : fix_xclip_deferred.py (패치 57)

[문제]
  draw_section_outline 은 장선 블록(js50, 180 간격) 을 label == "A-A" 일 때만 넣는다.
  일반 단면의 B-B 는 Y 방향(장선과 나란한) 단면이라 맞지만, 계단실+보는 A-A / B-B 가
  둘 다 X 방향(두 플라이트) 단면이라 B-B 에도 장선이 있어야 한다.

[바뀌는 것]
  draw_section_outline 에 joist 인자 추가 (None = 예전처럼 A-A 만).
  계단실+보 A-A / B-B 는 joist=True -> B-B 에도 장선. 위치 규칙은 A-A 와 같음.
  다른 케이스(일반 / 데크 / 경사 / 계단실) 는 그대로. MGT / 엑셀 변화 없음.

안전 : 자체테스트 -> 앵커 전수 확인(각 1곳) -> 자동 백업 -> 치환 ->
       py_compile -> 실패 시 원복
사용 : python fix_stair_beam_bb_joist.py   (또는 더블클릭)
"""
import os
import sys
import shutil
import datetime
import py_compile

TARGET = "integrated.py"
GUARD = "joist=True)       # A-A / B-B 둘 다 X 방향 단면"   # (선언 줄은 패치 61 이 바꾸므로 호출 줄로 확인)
NEED = "def xclip_flush("
ENCODINGS = ("utf-8", "cp949")

A_OLD = u'''def draw_section_outline(ms,ox,oy,length,height,slab_t,label="",has_beam=False,beam_x=0,beam_w=0,beam_h=0,is_deck=False,no_rect=False):
'''
A_NEW = u'''def draw_section_outline(ms,ox,oy,length,height,slab_t,label="",has_beam=False,beam_x=0,beam_w=0,beam_h=0,is_deck=False,no_rect=False,joist=None):
    # joist: 슬래브 장선(js50) 블록을 넣을지. None 이면 A-A 만 (B-B 는 보통 Y 방향 단면).
    #        계단실+보처럼 A-A / B-B 가 둘 다 X 방향이면 True.
'''

B_OLD = u'''        if label=="A-A" and not is_deck:
'''
B_NEW = u'''        if (label=="A-A" if joist is None else joist) and not is_deck:
'''

C_OLD = u'''                             beam_h=bh, no_rect=(_op is not None))
'''
C_NEW = u'''                             beam_h=bh, no_rect=(_op is not None),
                             joist=True)       # A-A / B-B 둘 다 X 방향 단면
'''

PATCHES = [
    (u"A joist 인자", A_OLD, A_NEW),
    (u"B 장선 조건", B_OLD, B_NEW),
    (u"C 계단실+보 joist", C_OLD, C_NEW),
]


def selftest():
    print(u"[자체테스트]")
    ok = True
    wrap = {
        u"A": lambda n: n + u"    pass\n",
        u"B": lambda n: u"def f(label, joist, is_deck):\n    if 1:\n" + n + u"            pass\n",
        u"C": lambda n: u"f(a,\n                             " + n.lstrip(),
    }
    for name, _o, new in PATCHES:
        try:
            compile(wrap[name.split()[0]](new), name, "exec")
            print(u"   O  {0} 문법".format(name))
        except SyntaxError as e:
            print(u"   X  {0} 문법: {1}".format(name, e)); ok = False
    if ok:
        ns = {}
        exec(u"def f(label, joist, is_deck):\n    if 1:\n" + B_NEW + u"            return 1\n    return 0\n", ns)
        f = ns["f"]
        cases = [((u"A-A", None, False), 1), ((u"B-B", None, False), 0), ((u"B-B", True, False), 1),
                 ((u"A-A", True, True), 0)]
        for args, want in cases:
            if f(*args) != want:
                print(u"   X  장선 조건 {0} -> {1}".format(args, f(*args))); ok = False
        if ok:
            print(u"   O  A-A 기본 O / B-B 기본 X / B-B joist=True O / 데크 X")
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
        print(u"[중단] fix_xclip_deferred.py (패치 57) 까지 먼저 적용하세요.")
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
    print(u"[완료] 계단실+보 B-B 에도 슬래브 장선(js50) 을 그립니다.")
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
