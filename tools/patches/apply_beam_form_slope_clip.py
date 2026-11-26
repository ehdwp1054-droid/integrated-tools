# -*- coding: utf-8 -*-
"""
apply_beam_form_slope_clip.py
[보 거푸집 상세 6] 상부경사+보: 유로폼 윗단을 슬래브 경사에 맞춰 사다리꼴로 자른다 (패치 56)

대상 : integrated.py (같은 폴더)
선행 : apply_beam_form_ply_ext.py (패치 55)

[바뀌는 것]
  상부경사+보 처럼 좌 / 우 슬래브 하단 높이가 다르면 (ytl != ytr) 슬래브 하단을
  보 양쪽 면을 잇는 직선(경사)으로 보고, 유로폼 블록 윗단을 그 경사를 따라 자른다.
    - XCLIP 다각형(P) 으로 자른다: 아래 두 점 + 위 두 점(경사 위) = 사다리꼴.
    - 색 4 경계 폴리선도 같은 다각형.
    - 1200 을 쌓는 장수는 바깥 / 안쪽 중 높은 쪽 기준. 1200 장 윗단이 경사선에 걸리면
      그 장도 경사선과 1200 윗단 중 낮은 쪽으로 자른다 (오각형).
  슬래브가 수평인 단면(일반 보 / 하부경사+보 / 계단실+보)은 지금과 같다 (사각 XCLIP).
  BEAM_FORM_DETAIL = False 면 예전 도면 그대로. MGT / 엑셀은 바뀌지 않는다.

안전 : 자체테스트 -> 앵커 전수 확인(각 1곳) -> 자동 백업 -> 치환 ->
       py_compile -> 실패 시 원복
사용 : python apply_beam_form_slope_clip.py   (또는 더블클릭)
"""
import os
import sys
import shutil
import datetime
import py_compile

TARGET = "integrated.py"
GUARD = "def xclip_block_poly("
NEED = "BEAM_FORM_PLY_EXT"
ENCODINGS = ("utf-8", "cp949")

# ── A: 다각형 XCLIP + 사다리꼴 계산 (xclip_block_rect 앞) ──
A_OLD = u'''def xclip_block_rect(ms, blk, x1, y1, x2, y2):
'''
A_NEW = u'''def beam_form_euro_clip_poly(x0, w, y0, ya, yb):
    """
    유로폼 한 장(좌측 하단 x0, y0 / 폭 w / 높이 BEAM_FORM_EURO_H) 을 슬래브 하단 경사선
    (x0 에서 ya, x0 + w 에서 yb) 으로 자르는 다각형 [(x, y), ...] (반시계).
    경사선이 이 장 윗단보다 모두 높으면 None (자를 필요 없음).
    """
    top = y0 + BEAM_FORM_EURO_H
    if min(ya, yb) >= top - 1e-6:
        return None
    pts = [(x0, y0), (x0 + w, y0), (x0 + w, min(yb, top))]
    if (ya > top + 1e-6) != (yb > top + 1e-6):      # 경사선이 이 장 윗단을 가로지름
        pts.append((x0 + w * (top - ya) / (yb - ya), top))
    pts.append((x0, min(ya, top)))
    return pts


def xclip_block_poly(ms, blk, pts):
    """
    블록 참조 blk 를 다각형 pts 로 자른다 (ZWCAD XCLIP -> 다각형). 실패하면 경고 1회.
    """
    try:
        cmd = u'_.XCLIP (handent "{0}")\\n\\n_N\\n_P\\n'.format(blk.Handle)
        for _x, _y in pts:
            cmd += u"{0:.4f},{1:.4f}\\n".format(float(_x), float(_y))
        ms.Document.SendCommand(cmd + u"\\n")
        return True
    except Exception:
        _log_exc(u"유로폼 XCLIP(다각형)")
        return False


def xclip_block_rect(ms, blk, x1, y1, x2, y2):
'''

# ── B: 슬래브 하단 경사 (보 좌·우 면을 잇는 직선) ──
B_OLD = u'''    n_euro = 0
'''
B_NEW = u'''    n_euro = 0
    # 슬래브 하단 경사 (상부경사+보). 수평이면 0 -> 예전과 같은 사각 자르기
    k_sl = (ytr - ytl) / (xr - xl) if (xr - xl) > 1e-6 else 0.0
'''

# ── C: 유로폼 - 경사면 사다리꼴 자르기 ──
C_OLD = u'''        x0 = min(x, xo)
        for p0, ph in beam_form_euro_pieces(yt - yb):
'''
C_NEW = u'''        x0 = min(x, xo)
        if abs(k_sl) > 1e-9:
            # 경사: 유로폼 바깥 / 안쪽 면의 슬래브 하단 높이
            y_a = yt + k_sl * (x0 - x); y_b = yt + k_sl * (x0 + e - x)
            for p0, ph in beam_form_euro_pieces(max(y_a, y_b) - yb):
                blk = insert_block(ms, BEAM_FORM_EURO_L if sg < 0 else BEAM_FORM_EURO_R,
                                   x0, yb + p0)
                n_euro += 1
                poly = beam_form_euro_clip_poly(x0, e, yb + p0, y_a, y_b)
                if BEAM_FORM_EURO_CLIP and blk is not None and poly:
                    if xclip_block_poly(ms, blk, poly):
                        draw_wall_pline(ms, poly, closed=True, width=0.0,
                                        color=BEAM_FORM_CLIP_PL_COLOR)
            pieces_flat = []
        else:
            pieces_flat = beam_form_euro_pieces(yt - yb)
        for p0, ph in pieces_flat:
'''

PATCHES = [
    (u"A 다각형 XCLIP", A_OLD, A_NEW),
    (u"B 슬래브 경사", B_OLD, B_NEW),
    (u"C 유로폼 사다리꼴", C_OLD, C_NEW),
]


def selftest():
    print(u"[자체테스트]")
    ok = True
    wrap = {
        u"A": lambda n: n + u"    pass\n",
        u"B": lambda n: u"def f(ytl, ytr, xl, xr):\n" + n,
        u"C": lambda n: u"def f():\n    for x, sg, yt in []:\n" + n + u"            pass\n",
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
    ns = {"BEAM_FORM_EURO_H": 1200.0, "_log_exc": lambda w: None}
    exec(A_NEW + u"    pass\n", ns)
    cp = ns["beam_form_euro_clip_poly"]
    # 사다리꼴: 바깥 3510.4 / 안쪽 3526.3 (보 하단 2900)
    got = cp(-63.5, 63.5, 2900.0, 3510.4, 3526.3)
    want = [(-63.5, 2900.0), (0.0, 2900.0), (0.0, 3526.3), (-63.5, 3510.4)]
    if got != want:
        print(u"   X  사다리꼴 {0}".format(got)); ok = False
    if cp(0.0, 63.5, 0.0, 1300.0, 1250.0) is not None:
        print(u"   X  1200 넘으면 자르지 않아야 함"); ok = False
    got = cp(0.0, 63.5, 0.0, 1190.0, 1210.0)     # 1200 윗단을 가로지름 -> 오각형
    if len(got) != 5 or abs(got[3][1] - 1200.0) > 1e-9 or abs(got[3][0] - 31.75) > 1e-9:
        print(u"   X  오각형 {0}".format(got)); ok = False

    class _Doc(object):
        def __init__(s): s.cmds = []
        def SendCommand(s, c): s.cmds.append(c)

    class _MS(object):
        def __init__(s): s.Document = _Doc()

    class _Blk(object):
        Handle = "1F"
    ms = _MS()
    ns["xclip_block_poly"](ms, _Blk(), want)
    w = (u'_.XCLIP (handent "1F")\n\n_N\n_P\n-63.5000,2900.0000\n0.0000,2900.0000\n'
         u'0.0000,3526.3000\n-63.5000,3510.4000\n\n')
    if ms.Document.cmds != [w]:
        print(u"   X  XCLIP 명령 {0!r}".format(ms.Document.cmds)); ok = False
    if ok:
        print(u"   O  사다리꼴 / 1200 넘음 / 오각형 / XCLIP 다각형 명령")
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
        print(u"[중단] apply_beam_form_ply_ext.py (패치 55) 까지 먼저 적용하세요.")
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
    print(u"[완료] 상부경사+보 유로폼 윗단 = 슬래브 경사 따라 사다리꼴 XCLIP")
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
