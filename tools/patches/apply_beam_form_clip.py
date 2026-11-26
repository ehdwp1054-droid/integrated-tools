# -*- coding: utf-8 -*-
"""
apply_beam_form_clip.py
[보 거푸집 상세 3] 유로폼은 1200 블록을 쌓고 남는 높이는 XCLIP 으로 자른다,
                   가새 윗단은 플랫타이 1·2단 사이 (패치 51)

대상 : integrated.py (같은 폴더)
선행 : apply_beam_form_blocks.py (패치 50)

[바뀌는 것]
  유로폼   세로 배율(늘리기/줄이기) 을 없앤다. '폼L' / '폼R' 1200 블록을 보 하단부터
           배율 1 로 쌓고, 마지막 한 장이 거푸집 높이(보높이 - 슬래브두께)를 넘으면
           그 블록만 XCLIP 사각 영역으로 슬래브 하단에서 자른다.
           (보 대부분은 1200 미만 -> 블록 1장 + XCLIP)
           XCLIP 은 ZWCAD 명령을 보내서 한다 (Document.SendCommand, handent).
           BEAM_FORM_EURO_CLIP = False 면 자르지 않고 1200 그대로 둔다.
  가새     윗단: 플랫타이가 2단 이상이면 1단과 2단 사이 가운데 (300/600 -> 450).
           1단 이하면 지금과 같음 (보 하단 + 600, 거푸집이 낮으면 슬래브 하단).
  insert_block 이 넣은 블록(참조)을 돌려준다 (예전엔 None. 쓰던 곳 없음).
  BEAM_FORM_DETAIL = False 면 예전 도면 그대로. MGT / 엑셀은 바뀌지 않는다.

안전 : 자체테스트 -> 앵커 전수 확인(각 1곳) -> 자동 백업 -> 치환 ->
       py_compile -> 실패 시 원복
사용 : python apply_beam_form_clip.py   (또는 더블클릭)
"""
import os
import sys
import shutil
import datetime
import py_compile

TARGET = "integrated.py"
GUARD = "BEAM_FORM_EURO_CLIP"
NEED = "BEAM_FORM_EURO_L"
ENCODINGS = ("utf-8", "cp949")

# ── A: insert_block 이 블록 참조를 돌려준다 ──
A_OLD = u'''    try: ms.InsertBlock(pt, name, scale, (scale if yscale is None else yscale), scale, rotation)
'''
A_NEW = u'''    try: return ms.InsertBlock(pt, name, scale, (scale if yscale is None else yscale), scale, rotation)
'''

# ── B: 설정값 ──
B_OLD = u'''BEAM_FORM_EURO_H    = 1200.0  # 유로폼 블록 높이 -> 세로 배율로 거푸집 높이에 맞춘다
'''
B_NEW = u'''BEAM_FORM_EURO_H    = 1200.0  # 유로폼 블록 높이 -> 보 하단부터 쌓고 남는 높이는 XCLIP 으로 자른다
BEAM_FORM_EURO_CLIP = True    # False 면 마지막 유로폼을 자르지 않는다 (1200 그대로)
'''

# ── C: 도우미 함수 (draw_beam_form_detail 앞) ──
C_OLD = u'''

def draw_beam_form_detail(ms, xl, xr, yb, ytl, ytr=None):
'''
C_NEW = u'''

def beam_form_euro_pieces(form_h):
    """
    유로폼 1200 블록을 보 하단부터 쌓는다.
    반환: [(보 하단 기준 블록 하단 높이, 보이는 높이)]. 보이는 높이 < 1200 이면 자를 블록.
    """
    out = []
    y = 0.0
    while form_h - y > 1e-6:
        out.append((y, min(BEAM_FORM_EURO_H, form_h - y)))
        y += BEAM_FORM_EURO_H
    return out


def beam_form_brace_top(ties, form_h):
    """
    가새 윗단 (보 하단 기준). 플랫타이 2단 이상: 1단과 2단 사이 가운데.
    1단 이하: BEAM_FORM_BRACE_TOP. 어느 쪽이든 거푸집 높이(슬래브 하단)를 넘지 않는다.
    """
    if len(ties) >= 2:
        y = (ties[0] + ties[1]) / 2.0
    else:
        y = BEAM_FORM_BRACE_TOP
    return min(y, form_h)


def xclip_block_rect(ms, blk, x1, y1, x2, y2):
    """
    블록 참조 blk 를 사각 영역 (x1, y1)-(x2, y2) 로 자른다 (ZWCAD XCLIP 명령).
    COM 에 XCLIP 이 없어 명령을 보낸다. 실패하면 경고 1회, 블록은 자르지 않은 채 둔다.
    """
    try:
        cmd = u'_.XCLIP (handent "{0}")\\n\\n_N\\n_R\\n{1:.4f},{2:.4f}\\n{3:.4f},{4:.4f}\\n'.format(
            blk.Handle, float(x1), float(y1), float(x2), float(y2))
        ms.Document.SendCommand(cmd)
        return True
    except Exception:
        _log_exc(u"유로폼 XCLIP")
        return False


def draw_beam_form_detail(ms, xl, xr, yb, ytl, ytr=None):
'''

# ── D: 플랫타이 높이를 가새보다 먼저 구한다 (아래 E 의 원래 줄은 뺀다) ──
D_OLD = u'''    # 플랫타이
    ties = beam_form_tie_levels(min(ytl, ytr) - yb)
'''
D_NEW = u'''    # 플랫타이 (높이 ties 는 위에서 구함)
'''
E_OLD = u'''    y_pipe = y_ply - BEAM_FORM_JOIST                # 장선 밑 = 각관 위
'''
E_NEW = u'''    y_pipe = y_ply - BEAM_FORM_JOIST                # 장선 밑 = 각관 위
    ties = beam_form_tie_levels(min(ytl, ytr) - yb)  # 플랫타이 (가새 윗단에도 씀)
    n_euro = 0
'''

# ── F: 유로폼 세로 배율 -> 1200 쌓기 + XCLIP ──
F_OLD = u'''        # 유로폼 블록: 좌측 하단 기준, 높이는 세로 배율로 (보높이 - 슬래브두께)
        insert_block(ms, BEAM_FORM_EURO_L if sg < 0 else BEAM_FORM_EURO_R,
                     min(x, xo), yb, yscale=(yt - yb) / BEAM_FORM_EURO_H)
'''
F_NEW = u'''        # 유로폼 블록 (좌측 하단 기준, 배율 1): 1200 씩 쌓고 마지막 장은 슬래브 하단에서 자른다
        x0 = min(x, xo)
        for p0, ph in beam_form_euro_pieces(yt - yb):
            blk = insert_block(ms, BEAM_FORM_EURO_L if sg < 0 else BEAM_FORM_EURO_R,
                               x0, yb + p0)
            n_euro += 1
            if (BEAM_FORM_EURO_CLIP and blk is not None
                    and ph < BEAM_FORM_EURO_H - 1e-6):
                xclip_block_rect(ms, blk, x0 - 1.0, yb + p0 - 1.0,
                                 x0 + e + 1.0, yb + p0 + ph)
'''

# ── G: 가새 윗단 = 플랫타이 1·2단 사이 ──
G_OLD = u'''        y_top = min(yb + BEAM_FORM_BRACE_TOP, yt)
'''
G_NEW = u'''        y_top = yb + beam_form_brace_top(ties, yt - yb)
'''

# ── H: 반환값에 유로폼 장수 ──
H_OLD = u'''    return {"ties": len(ties), "joists": len(js)}
'''
H_NEW = u'''    return {"ties": len(ties), "joists": len(js), "euro": n_euro}
'''

PATCHES = [
    (u"A insert_block 반환", A_OLD, A_NEW),
    (u"B 설정값", B_OLD, B_NEW),
    (u"C 도우미 함수", C_OLD, C_NEW),
    (u"D 플랫타이 줄 이동(뺌)", D_OLD, D_NEW),
    (u"E 플랫타이 줄 이동(넣음)", E_OLD, E_NEW),
    (u"F 유로폼 쌓기+XCLIP", F_OLD, F_NEW),
    (u"G 가새 윗단", G_OLD, G_NEW),
    (u"H 반환값", H_OLD, H_NEW),
]


def selftest():
    print(u"[자체테스트]")
    ok = True
    wrap = {
        u"A": lambda n: u"def f():\n" + n + u"    except Exception: pass\n",
        u"B": lambda n: n,
        u"C": lambda n: n + u"    pass\n",
        u"D": lambda n: u"def f():\n" + n + u"    pass\n",
        u"E": lambda n: u"def f():\n" + n,
        u"F": lambda n: u"def f():\n    for x, sg, yt in []:\n" + n,
        u"G": lambda n: u"def f():\n    for x in []:\n" + n,
        u"H": lambda n: u"def f():\n" + n,
    }
    ns = {}
    for name, _o, new in PATCHES:
        frag = wrap[name.split()[0]](new)
        try:
            compile(frag, name, "exec")
            print(u"   O  {0} 문법".format(name))
        except SyntaxError as e:
            print(u"   X  {0} 문법: {1}".format(name, e)); ok = False
    if not ok:
        print(u"\n   => 실패")
        return False

    # 동작: 유로폼 쌓기 / 가새 윗단 / XCLIP 명령 문자열
    ns = {"BEAM_FORM_EURO_H": 1200.0, "BEAM_FORM_BRACE_TOP": 600.0,
          "_log_exc": lambda w: None}
    exec(C_NEW + u"    pass\n", ns)
    pc = ns["beam_form_euro_pieces"]
    for fh, want in ((650.0, [(0.0, 650.0)]), (1200.0, [(0.0, 1200.0)]),
                     (1250.0, [(0.0, 1200.0), (1200.0, 50.0)]),
                     (2650.0, [(0.0, 1200.0), (1200.0, 1200.0), (2400.0, 250.0)])):
        got = pc(fh)
        if got != want:
            print(u"   X  유로폼 {0} -> {1} (기대 {2})".format(fh, got, want)); ok = False
    bt = ns["beam_form_brace_top"]
    for ties, fh, want in (([300.0, 600.0], 1050.0, 450.0), ([300.0, 600.0, 900.0], 1050.0, 450.0),
                           ([300.0], 650.0, 600.0), ([150.0], 300.0, 300.0), ([], 100.0, 100.0)):
        got = bt(ties, fh)
        if abs(got - want) > 1e-9:
            print(u"   X  가새 {0} {1} -> {2} (기대 {3})".format(ties, fh, got, want)); ok = False

    class _Doc(object):
        def __init__(s): s.cmds = []
        def SendCommand(s, c): s.cmds.append(c)

    class _MS(object):
        def __init__(s): s.Document = _Doc()

    class _Blk(object):
        Handle = "2A9F"
    ms = _MS()
    ns["xclip_block_rect"](ms, _Blk(), -313.5, -1.0, -248.0, 650.0)
    want = u'_.XCLIP (handent "2A9F")\n\n_N\n_R\n-313.5000,-1.0000\n-248.0000,650.0000\n'
    if ms.Document.cmds != [want]:
        print(u"   X  XCLIP 명령: {0!r}".format(ms.Document.cmds)); ok = False
    if ns["xclip_block_rect"](object(), _Blk(), 0, 0, 1, 1) is not False:
        print(u"   X  XCLIP 실패 처리"); ok = False
    if ok:
        print(u"   O  유로폼 쌓기 4건 / 가새 윗단 5건 / XCLIP 명령")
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
        print(u"[중단] apply_beam_form_blocks.py (패치 50) 까지 먼저 적용하세요.")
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
    print(u"[완료] 유로폼 = 1200 블록 쌓기 + 남는 높이 XCLIP, 가새 윗단 = 플랫타이 1·2단 사이")
    print(u"       (자르기 끄기: integrated.py 의 BEAM_FORM_EURO_CLIP = False)")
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
