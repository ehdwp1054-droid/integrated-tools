# -*- coding: utf-8 -*-
"""
apply_beam_form_deck.py
[보 거푸집 상세 7] 데크인 경우에도 보 거푸집 상세를 그린다 (패치 59)

대상 : integrated.py (같은 폴더)
선행 : fix_stair_beam_bb_joist.py (패치 58)

[바뀌는 것]
  지금까지 데크(데크+RC보, 하부경사+데크) 는 보 거푸집 상세를 빼서 보 외곽선만 있었다.
  일반 보와 같은 상세(유로폼 1200 + XCLIP / 플랫타이 / 버팀목 / 합판 / 장선 / 84각관 / 가새)
  를 데크 A-A 의 보에도 그린다. 기준도 같다 (보 하단 ~ 슬래브(데크) 하단).
  BEAM_FORM_DECK = False 면 예전처럼 데크는 뺀다.
  데크 B-B (보 하부 12/62/146/271 선) / MGT / 엑셀은 바뀌지 않는다.

안전 : 자체테스트 -> 앵커 전수 확인(각 1곳) -> 자동 백업 -> 치환 ->
       py_compile -> 실패 시 원복
사용 : python apply_beam_form_deck.py   (또는 더블클릭)
"""
import os
import sys
import shutil
import datetime
import py_compile

TARGET = "integrated.py"
GUARD = "BEAM_FORM_DECK"
NEED = "is_deck=False,no_rect=False,joist=None):"
ENCODINGS = ("utf-8", "cp949")

A_OLD = u'''BEAM_FORM_DETAIL    = True    # False 면 예전처럼 보 외곽만
'''
A_NEW = u'''BEAM_FORM_DETAIL    = True    # False 면 예전처럼 보 외곽만
BEAM_FORM_DECK      = True    # 데크(데크+RC보 / 하부경사+데크) 보에도 상세. False 면 데크는 뺌
'''

B_OLD = u'''        if BEAM_FORM_DETAIL and not is_deck:
'''
B_NEW = u'''        if BEAM_FORM_DETAIL and (BEAM_FORM_DECK or not is_deck):
'''

PATCHES = [
    (u"A 설정값", A_OLD, A_NEW),
    (u"B 데크 조건", B_OLD, B_NEW),
]


def selftest():
    print(u"[자체테스트]")
    ok = True
    for name, _o, new in PATCHES:
        frag = new if name.startswith(u"A") else u"def f():\n    if 1:\n" + new + u"            pass\n"
        try:
            compile(frag, name, "exec")
            print(u"   O  {0} 문법".format(name))
        except SyntaxError as e:
            print(u"   X  {0} 문법: {1}".format(name, e)); ok = False
    if ok:
        for detail, deck_on, is_deck, want in ((True, True, True, 1), (True, True, False, 1),
                                                (True, False, True, 0), (True, False, False, 1),
                                                (False, True, True, 0)):
            ns = {"BEAM_FORM_DETAIL": detail, "BEAM_FORM_DECK": deck_on, "is_deck": is_deck}
            exec(u"r = 0\nif 1:\n" + B_NEW.replace(u"        if", u"    if", 1) + u"        r = 1\n", ns)
            if ns["r"] != want:
                print(u"   X  조건 {0}".format((detail, deck_on, is_deck))); ok = False
        if ok:
            print(u"   O  데크 O / 일반 O / BEAM_FORM_DECK=False 면 데크 X / 상세 끄면 X")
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
        print(u"[중단] fix_stair_beam_bb_joist.py (패치 58) 까지 먼저 적용하세요.")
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
    print(u"[완료] 데크(데크+RC보 / 하부경사+데크) 에도 보 거푸집 상세를 그립니다 (BEAM_FORM_DECK).")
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
