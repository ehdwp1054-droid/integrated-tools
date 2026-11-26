# -*- coding: utf-8 -*-
"""
apply_beam_form_blocks.py
[보 거푸집 상세 2] 유로폼을 블록으로, 플랫타이 가운데 선을 노란 폴리선으로 (패치 50)

대상 : integrated.py (같은 폴더)
선행 : apply_beam_form_detail.py (패치 49)

[바뀌는 것]
  유로폼   선 3줄 -> 블록. 왼쪽 '폼L' / 오른쪽 '폼R' (폭 63.5, 높이 1200, 삽입점 = 좌측 하단).
           높이는 세로 배율로 보높이 - 슬래브두께 에 맞춘다 (가로 배율 1).
  플랫타이 가운데 선 -> 폴리선, 색 2(노랑), 전역폭 2.45. 위·아래 선은 그대로.
  insert_block 에 세로 배율(yscale) 인자를 추가 (안 주면 지금과 같음).
  draw_wall_pline 에 폭 / 색 인자를 추가 (안 주면 벽연결재 값 그대로).
  BEAM_FORM_DETAIL = False 면 예전 도면 그대로. MGT / 엑셀은 바뀌지 않는다.

안전 : 자체테스트 -> 앵커 전수 확인(각 1곳) -> 자동 백업 -> 치환 ->
       py_compile -> 실패 시 원복
사용 : python apply_beam_form_blocks.py   (또는 더블클릭)
"""
import os
import sys
import shutil
import datetime
import py_compile

TARGET = "integrated.py"
GUARD = "BEAM_FORM_EURO_L"
NEED = "def draw_beam_form_detail("
ENCODINGS = ("utf-8", "cp949")

# ── A: insert_block 세로 배율 ──
A_OLD = u'''def insert_block(ms, name, x, y, z=0.0, scale=1.0, rotation=0.0):
    pt = win32com.client.VARIANT(pythoncom.VT_ARRAY|pythoncom.VT_R8,[float(x),float(y),float(z)])
    try: ms.InsertBlock(pt, name, scale, scale, scale, rotation)
'''
A_NEW = u'''def insert_block(ms, name, x, y, z=0.0, scale=1.0, rotation=0.0, yscale=None):
    pt = win32com.client.VARIANT(pythoncom.VT_ARRAY|pythoncom.VT_R8,[float(x),float(y),float(z)])
    try: ms.InsertBlock(pt, name, scale, (scale if yscale is None else yscale), scale, rotation)
'''

# ── B: draw_wall_pline 폭 / 색 인자 ──
B1_OLD = u'''def draw_wall_pline(ms, pts, closed=False):
'''
B1_NEW = u'''def draw_wall_pline(ms, pts, closed=False, width=None, color=None):
'''
B2_OLD = u'''        pl.ConstantWidth = WALL_TIE_WIDTH
'''
B2_NEW = u'''        pl.ConstantWidth = WALL_TIE_WIDTH if width is None else width
'''
B3_OLD = u'''                pl.SetWidth(_k, WALL_TIE_WIDTH, WALL_TIE_WIDTH)
'''
B3_NEW = u'''                _w = WALL_TIE_WIDTH if width is None else width
                pl.SetWidth(_k, _w, _w)
'''
B4_OLD = u'''        pl.Color = WALL_TIE_COLOR
'''
B4_NEW = u'''        pl.Color = WALL_TIE_COLOR if color is None else color
'''

# ── C: 설정값 ──
C_OLD = u'''BEAM_FORM_EURO_T    = 63.5    # 유로폼 두께
'''
C_NEW = u'''BEAM_FORM_EURO_T    = 63.5    # 유로폼 두께
BEAM_FORM_EURO_L    = u"폼L"  # 왼쪽 유로폼 블록 (폭 63.5, 높이 1200, 삽입점 = 좌측 하단)
BEAM_FORM_EURO_R    = u"폼R"  # 오른쪽 유로폼 블록 (같은 크기, 삽입점 = 좌측 하단)
BEAM_FORM_EURO_H    = 1200.0  # 유로폼 블록 높이 -> 세로 배율로 거푸집 높이에 맞춘다
BEAM_FORM_TIE_COLOR = 2       # 플랫타이 가운데 선 색 (노랑)
BEAM_FORM_TIE_WIDTH = 2.45    # 플랫타이 가운데 선 전역폭
'''

# ── D: 유로폼 선 -> 블록 ──
D_OLD = u'''        # 유로폼 (안쪽 면은 보 옆면 선)
        draw_line(ms, xo, yb, xo, yt)
        draw_line(ms, x, yb, xo, yb)
        draw_line(ms, x, yt, xo, yt)
'''
D_NEW = u'''        # 유로폼 블록: 좌측 하단 기준, 높이는 세로 배율로 (보높이 - 슬래브두께)
        insert_block(ms, BEAM_FORM_EURO_L if sg < 0 else BEAM_FORM_EURO_R,
                     min(x, xo), yb, yscale=(yt - yb) / BEAM_FORM_EURO_H)
'''

# ── E: 플랫타이 가운데 선 -> 노란 폴리선 ──
E_OLD = u'''        for dy in (-h, 0.0, h):
            draw_line(ms, xl - e, y + dy, xr + e, y + dy)
'''
E_NEW = u'''        for dy in (-h, h):
            draw_line(ms, xl - e, y + dy, xr + e, y + dy)
        draw_wall_pline(ms, [(xl - e, y), (xr + e, y)],
                        width=BEAM_FORM_TIE_WIDTH, color=BEAM_FORM_TIE_COLOR)
'''

PATCHES = [
    (u"A insert_block 세로 배율", A_OLD, A_NEW),
    (u"B1 폴리선 인자", B1_OLD, B1_NEW),
    (u"B2 폴리선 폭", B2_OLD, B2_NEW),
    (u"B3 폴리선 폭(대체)", B3_OLD, B3_NEW),
    (u"B4 폴리선 색", B4_OLD, B4_NEW),
    (u"C 설정값", C_OLD, C_NEW),
    (u"D 유로폼 블록", D_OLD, D_NEW),
    (u"E 플랫타이 노란 선", E_OLD, E_NEW),
]


def selftest():
    print(u"[자체테스트]")
    ok = True
    wrap = {
        u"A": lambda n: n + u"    except Exception: pass\n",
        u"B1": lambda n: n + u"    pass\n",
        u"B2": lambda n: u"def f():\n    try:\n" + n + u"    except Exception:\n        pass\n",
        u"B3": lambda n: u"def f():\n    for _k in []:\n            try:\n" + n
                         + u"            except Exception:\n                pass\n",
        u"B4": lambda n: u"def f():\n    try:\n" + n + u"    except Exception:\n        pass\n",
        u"C": lambda n: n,
        u"D": lambda n: u"def f():\n    for x, sg, yt in []:\n" + n,
        u"E": lambda n: u"def f():\n    for lv in []:\n" + n,
    }
    for name, _o, new in PATCHES:
        frag = wrap[name.split()[0]](new)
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
        print(u"[중단] apply_beam_form_detail.py (패치 49) 까지 먼저 적용하세요.")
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
    print(u"[완료] 유로폼 = 폼L / 폼R 블록, 플랫타이 가운데 = 노란 폴리선 (폭 2.45)")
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
