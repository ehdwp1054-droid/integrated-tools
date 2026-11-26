# -*- coding: utf-8 -*-
"""
fix_xclip_deferred.py
[보 거푸집] 유로폼 XCLIP 을 그리는 도중이 아니라 다 그린 뒤 한 번에 보낸다 (패치 57)

대상 : integrated.py (같은 폴더)
선행 : apply_beam_form_slope_clip.py (패치 56)

[문제]
  6개 단면 실행 중 2번(계단실+보) B-B 를 그린 직후 프로그램이 멈춤.
  로그 / 콘솔에 오류 없음 -> ZWCAD COM 호출 안에서 대기.
  패치 51 부터 유로폼 자르기(XCLIP) 를 그리는 도중 SendCommand 로 보낸다.
  ZWCAD 는 그 명령을 비는 틈에 실행하는데, 그 사이 프로그램이 계속 선 / 블록 /
  치수를 넣으면 명령 처리와 COM 호출이 서로 기다리다 멈출 수 있다.

[바뀌는 것]
  xclip_block_rect / xclip_block_poly 는 명령을 바로 보내지 않고 모아 둔다.
  모든 단면 그리기 + Regen (+ 재실행 줌) 이 끝난 뒤, 완료 창 직전에 한 번에 보낸다
  (xclip_flush). 그 뒤로는 ZWCAD 에 COM 호출을 하지 않는다.
  XCLIP_DEFER = False 면 예전처럼 그 자리에서 바로 보낸다.
  자르는 모양 / 폴리선(색 4) / 도면 / MGT / 엑셀은 바뀌지 않는다 (보내는 시점만 바뀜).

안전 : 자체테스트 -> 앵커 전수 확인(각 1곳) -> 자동 백업 -> 치환 ->
       py_compile -> 실패 시 원복
사용 : python fix_xclip_deferred.py   (또는 더블클릭)
"""
import os
import sys
import shutil
import datetime
import py_compile

TARGET = "integrated.py"
GUARD = "def xclip_flush("
NEED = "def xclip_block_poly("
ENCODINGS = ("utf-8", "cp949")

# ── A: 모아 두기 / 한 번에 보내기 ──
A_OLD = u'''def beam_form_euro_clip_poly(x0, w, y0, ya, yb):
'''
A_NEW = u'''# 유로폼 XCLIP 은 그리는 도중에 보내지 않고 모아 두었다가 모든 단면을 다 그린 뒤
# 한 번에 보낸다 (그리는 중에 보내면 ZWCAD 명령 처리와 COM 호출이 서로 기다리다 멈출 수 있다).
XCLIP_DEFER = True
_XCLIP_QUEUE = []


def _xclip_send(ms, cmd):
    if XCLIP_DEFER:
        _XCLIP_QUEUE.append(cmd)
    else:
        ms.Document.SendCommand(cmd)


def xclip_flush(doc):
    """모아 둔 XCLIP 명령을 한 번에 보낸다. ZWCAD 에 하는 마지막 호출로 쓴다. 반환: 개수."""
    n = len(_XCLIP_QUEUE)
    if not n:
        return 0
    cmd = u"".join(_XCLIP_QUEUE)
    del _XCLIP_QUEUE[:]
    try:
        doc.SendCommand(cmd)
        print(u"[유로폼] XCLIP {0}개를 도면을 다 그린 뒤 한 번에 보냈습니다.".format(n))
    except Exception:
        _log_exc(u"유로폼 XCLIP 일괄")
    return n


def beam_form_euro_clip_poly(x0, w, y0, ya, yb):
'''

B_OLD = u'''        ms.Document.SendCommand(cmd + u"\\n")
'''
B_NEW = u'''        _xclip_send(ms, cmd + u"\\n")
'''

C_OLD = u'''        ms.Document.SendCommand(cmd)
        return True
'''
C_NEW = u'''        _xclip_send(ms, cmd)
        return True
'''

# ── D: 실행 시작 때 비우기 ──
D_OLD = u'''        for i, db in enumerate(inp["dongbari"]):
'''
D_NEW = u'''        del _XCLIP_QUEUE[:]             # 이번 실행에서 그린 유로폼만 자른다
        for i, db in enumerate(inp["dongbari"]):
'''

# ── E: 재실행(한 단면) - 줌까지 끝난 뒤 보내기 ──
E_OLD = u'''            if _drawn:
'''
E_NEW = u'''            xclip_flush(zwcad.ActiveDocument)   # ZWCAD 마지막 호출
            if _drawn:
'''

# ── F: 전체 실행 - 완료 창 직전에 보내기 ──
F_OLD = u'''        messagebox.showinfo(u"완료",
'''
F_NEW = u'''        xclip_flush(zwcad.ActiveDocument)       # ZWCAD 마지막 호출
        messagebox.showinfo(u"완료",
'''

PATCHES = [
    (u"A 모아 두기 / 한 번에", A_OLD, A_NEW),
    (u"B 다각형 -> 모으기", B_OLD, B_NEW),
    (u"C 사각 -> 모으기", C_OLD, C_NEW),
    (u"D 실행 시작 비우기", D_OLD, D_NEW),
    (u"E 재실행 끝 보내기", E_OLD, E_NEW),
    (u"F 전체 끝 보내기", F_OLD, F_NEW),
]


def selftest():
    print(u"[자체테스트]")
    ok = True
    wrap = {
        u"A": lambda n: n + u"    pass\n",
        u"B": lambda n: u"def f():\n    try:\n" + n + u"    except Exception:\n        pass\n",
        u"C": lambda n: u"def f():\n    try:\n" + n + u"    except Exception:\n        pass\n",
        u"D": lambda n: u"def f():\n    if 1:\n" + n + u"            pass\n",
        u"E": lambda n: u"def f():\n    if 1:\n        if 1:\n" + n + u"                pass\n",
        u"F": lambda n: u"def f():\n    if 1:\n" + n + u"            0)\n",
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
    sent = []

    class _Doc(object):
        def SendCommand(s, c): sent.append(c)

    class _MS(object):
        Document = _Doc()
    ns = {"_log_exc": lambda w: None}
    exec(A_NEW + u"    pass\n", ns)
    ns["_xclip_send"](_MS(), u"A\n")
    ns["_xclip_send"](_MS(), u"B\n")
    if sent:
        print(u"   X  그리는 도중에 보냄"); ok = False
    n = ns["xclip_flush"](_Doc())
    if n != 2 or sent != [u"A\nB\n"] or ns["_XCLIP_QUEUE"]:
        print(u"   X  한 번에 보내기 {0} {1!r}".format(n, sent)); ok = False
    if ns["xclip_flush"](_Doc()) != 0 or len(sent) != 1:
        print(u"   X  빈 큐에서 또 보냄"); ok = False
    ns["XCLIP_DEFER"] = False
    ns["_xclip_send"](_MS(), u"C\n")
    if sent[-1] != u"C\n":
        print(u"   X  XCLIP_DEFER=False 즉시 보내기"); ok = False
    if ok:
        print(u"   O  모으기 -> 끝에서 한 번에 1회 / 빈 큐 무시 / 즉시 모드")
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
        print(u"[중단] apply_beam_form_slope_clip.py (패치 56) 까지 먼저 적용하세요.")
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
    print(u"[완료] 유로폼 XCLIP 은 모든 도면을 그린 뒤 한 번에 보냅니다 (XCLIP_DEFER).")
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
