# -*- coding: utf-8 -*-
"""
fix_cancel_no_rerun.py
[UI] [적용] 뒤 취소 / 창 닫기(X) 를 누르면 한 번 더 실행되던 것 (패치 54)

대상 : integrated.py (같은 폴더)
선행 : fix_stair_two_flights.py (패치 53)

[문제]
  [적용] (on_apply_click) 이 실행하면서 입력창 결과(result) 에 ok=True 를 남긴다.
  그 뒤 [취소] / 창 X 로 닫으면 창은 닫히지만 result 는 ok=True 그대로라
  main() 이 run_all 을 한 번 더 돌린다 (도면 / MGT / 엑셀 다시 실행 후 종료).
  [적용] 을 한 번도 안 눌렀으면 생기지 않는다.

[바뀌는 것]
  [취소] = result 의 ok 를 False 로 돌리고 닫는다 -> 닫은 뒤 아무것도 실행하지 않음.
  창 X 도 [취소] 와 같게 (예전엔 X 는 그냥 창만 부숴서 똑같이 한 번 더 실행).
  [확인] 은 지금과 같음 (실행 후 닫기). [적용] 도 지금과 같음 (창 안 닫고 실행).

안전 : 자체테스트 -> 앵커 전수 확인(각 1곳) -> 자동 백업 -> 치환 ->
       py_compile -> 실패 시 원복
사용 : python fix_cancel_no_rerun.py   (또는 더블클릭)
"""
import os
import sys
import shutil
import datetime
import py_compile

TARGET = "integrated.py"
GUARD = "# 취소 / 창 X: [적용] 이 남긴 ok 를 지운다"
NEED = "def find_stair_flights("
ENCODINGS = ("utf-8", "cp949")

A_OLD = u'''    def on_cancel(): dialog.destroy()
'''
A_NEW = u'''    def on_cancel():
        # 취소 / 창 X: [적용] 이 남긴 ok 를 지운다 (닫은 뒤 main 이 다시 실행하지 않게)
        result["ok"] = False
        dialog.destroy()
    dialog.protocol("WM_DELETE_WINDOW", on_cancel)
'''

PATCHES = [
    (u"A 취소 / 창 X", A_OLD, A_NEW),
]


def selftest():
    print(u"[자체테스트]")
    ok = True
    frag = u"def f(dialog):\n    result = {'ok': True}\n" + A_NEW + u"    return result, on_cancel\n"
    try:
        compile(frag, "A", "exec")
        print(u"   O  A 문법")
    except SyntaxError as e:
        print(u"   X  A 문법: {0}".format(e))
        print(u"\n   => 실패")
        return False

    class _D(object):
        def __init__(s): s.gone = False; s.proto = {}
        def destroy(s): s.gone = True
        def protocol(s, k, fn): s.proto[k] = fn
    ns = {}
    exec(frag, ns)
    d = _D()
    res, cancel = ns["f"](d)           # [적용] 뒤 상태 (ok=True) 에서
    d.proto["WM_DELETE_WINDOW"]()      # 창 X
    if res["ok"] or not d.gone or d.proto["WM_DELETE_WINDOW"] is not cancel:
        print(u"   X  [적용] 뒤 창 X -> ok={0}".format(res["ok"])); ok = False
    else:
        print(u"   O  [적용] 뒤 취소 / 창 X -> ok=False, 창 닫힘")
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
        print(u"[중단] fix_stair_two_flights.py (패치 53) 까지 먼저 적용하세요.")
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
    print(u"[완료] [적용] 뒤 취소 / 창 X 로 닫아도 다시 실행하지 않습니다.")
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
