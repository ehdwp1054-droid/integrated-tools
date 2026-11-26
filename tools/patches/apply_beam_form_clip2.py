# -*- coding: utf-8 -*-
"""
apply_beam_form_clip2.py
[보 거푸집 상세 4] XCLIP 영역을 유로폼에 딱 맞춤 + 경계 폴리선(색 4),
                   가새 윗단 450 / 보 옆면 선에서 시작 (패치 52)

대상 : integrated.py (같은 폴더)
선행 : apply_beam_form_clip.py (패치 51)

[바뀌는 것]
  XCLIP    자르는 사각형을 유로폼 블록에 딱 맞춘다 (예전: 사방 1 여유).
           잘린 유로폼마다 그 사각형과 같은 닫힌 폴리선을 그린다
           (XCLIP 의 'P 폴리선 생성' 과 같은 선, 색 4, 폭 0).
  가새     윗단 높이: 플랫타이 1단 + 150 (1단과 다음 단 300 사이 가운데).
           -> 1단뿐인 보(예: 800 / 슬래브 150)도 450. 플랫타이가 없거나
              거푸집이 낮으면 지금처럼 (보 하단 + 600 / 슬래브 하단).
           윗단 X: 유로폼 바깥면 -> 보 옆면 선에서 시작 (폭 50 은 바깥쪽으로).
  BEAM_FORM_DETAIL = False 면 예전 도면 그대로. MGT / 엑셀은 바뀌지 않는다.

안전 : 자체테스트 -> 앵커 전수 확인(각 1곳) -> 자동 백업 -> 치환 ->
       py_compile -> 실패 시 원복
사용 : python apply_beam_form_clip2.py   (또는 더블클릭)
"""
import os
import sys
import shutil
import datetime
import py_compile

TARGET = "integrated.py"
GUARD = "BEAM_FORM_CLIP_PL_COLOR"
NEED = "BEAM_FORM_EURO_CLIP"
ENCODINGS = ("utf-8", "cp949")

# ── A: 설정값 ──
A_OLD = u'''BEAM_FORM_EURO_CLIP = True    # False 면 마지막 유로폼을 자르지 않는다 (1200 그대로)
'''
A_NEW = u'''BEAM_FORM_EURO_CLIP = True    # False 면 마지막 유로폼을 자르지 않는다 (1200 그대로)
BEAM_FORM_CLIP_PL_COLOR = 4   # XCLIP 경계 폴리선 색 (XCLIP 'P' 로 만드는 선과 같은 사각형)
'''

# ── B: XCLIP 영역 딱 맞춤 + 경계 폴리선 ──
B_OLD = u'''                xclip_block_rect(ms, blk, x0 - 1.0, yb + p0 - 1.0,
                                 x0 + e + 1.0, yb + p0 + ph)
'''
B_NEW = u'''                if xclip_block_rect(ms, blk, x0, yb + p0, x0 + e, yb + p0 + ph):
                    # XCLIP 경계 폴리선 (XC -> P 와 같은 사각형), 색 4
                    draw_wall_pline(ms, [(x0, yb + p0), (x0 + e, yb + p0),
                                         (x0 + e, yb + p0 + ph), (x0, yb + p0 + ph)],
                                    closed=True, width=0.0, color=BEAM_FORM_CLIP_PL_COLOR)
'''

# ── C: 가새 윗단 X = 보 옆면 선 ──
C_OLD = u'''        # 가새: 발끝은 각관 끝, 윗단은 유로폼 바깥면
        f_o = x + sg * BEAM_FORM_PIPE_OUT
        f_i = f_o - sg * BEAM_FORM_BRACE_W
        t_i = xo
        t_o = xo + sg * BEAM_FORM_BRACE_W
'''
C_NEW = u'''        # 가새: 발끝은 각관 끝, 윗단은 보 옆면 선에서 시작 (폭은 바깥쪽)
        f_o = x + sg * BEAM_FORM_PIPE_OUT
        f_i = f_o - sg * BEAM_FORM_BRACE_W
        t_i = x
        t_o = x + sg * BEAM_FORM_BRACE_W
'''

# ── D: 가새 윗단 높이 = 플랫타이 1단 + 150 ──
D_OLD = u'''    가새 윗단 (보 하단 기준). 플랫타이 2단 이상: 1단과 2단 사이 가운데.
    1단 이하: BEAM_FORM_BRACE_TOP. 어느 쪽이든 거푸집 높이(슬래브 하단)를 넘지 않는다.
    """
    if len(ties) >= 2:
        y = (ties[0] + ties[1]) / 2.0
    else:
        y = BEAM_FORM_BRACE_TOP
'''
D_NEW = u'''    가새 윗단 (보 하단 기준). 플랫타이 1단과 다음 단 자리(+300) 사이 가운데
    = 1단 + 150 (300 / 600 -> 450). 플랫타이가 없으면 BEAM_FORM_BRACE_TOP.
    어느 쪽이든 거푸집 높이(슬래브 하단)를 넘지 않는다.
    """
    if ties:
        y = ties[0] + BEAM_FORM_TIE_SP / 2.0
    else:
        y = BEAM_FORM_BRACE_TOP
'''

PATCHES = [
    (u"A 설정값", A_OLD, A_NEW),
    (u"B XCLIP 딱 맞춤+폴리선", B_OLD, B_NEW),
    (u"C 가새 윗단 X", C_OLD, C_NEW),
    (u"D 가새 윗단 높이", D_OLD, D_NEW),
]


def selftest():
    print(u"[자체테스트]")
    ok = True
    wrap = {
        u"A": lambda n: n,
        u"B": lambda n: u"def f():\n    for p in []:\n            if 1:\n" + n,
        u"C": lambda n: u"def f():\n    for x in []:\n" + n,
        u"D": lambda n: u'def f(ties, form_h):\n    """\n' + n + u"    return min(y, form_h)\n",
    }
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
    # 동작: 가새 윗단 높이
    ns = {"BEAM_FORM_TIE_SP": 300.0, "BEAM_FORM_BRACE_TOP": 600.0}
    exec(wrap[u"D"](D_NEW), ns)
    for ties, fh, want in (([300.0], 650.0, 450.0), ([300.0, 600.0], 1050.0, 450.0),
                           ([300.0, 600.0, 900.0], 1350.0, 450.0), ([150.0], 300.0, 300.0),
                           ([150.0], 400.0, 300.0), ([], 100.0, 100.0)):
        got = ns["f"](ties, fh)
        if abs(got - want) > 1e-9:
            print(u"   X  가새 {0} {1} -> {2} (기대 {3})".format(ties, fh, got, want)); ok = False
    if ok:
        print(u"   O  가새 윗단 6건 (800/150 -> 450)")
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
        print(u"[중단] apply_beam_form_clip.py (패치 51) 까지 먼저 적용하세요.")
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
    print(u"[완료] XCLIP 딱 맞춤 + 경계 폴리선(색 4), 가새 윗단 = 플랫타이 1단+150 / 보 옆면 선에서")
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
