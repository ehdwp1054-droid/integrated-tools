# -*- coding: utf-8 -*-
"""
apply_beam_form_detail.py
[보 거푸집 상세] 보를 가로로 자른 단면(A-A 등)에 보 거푸집을 그린다 (패치 49)

대상 : integrated.py (같은 폴더)
선행 : apply_case_3_picker.py (패치 48)

[그리는 것]  (보 옆면 = 보 좌·우면, 보 하단 = 보 밑면)
  유로폼      보 옆면 바깥 63.5, 보 하단 ~ 슬래브 하단 (= 보높이 - 슬래브두께)
  플랫타이    보 하단에서 300, 600, ... (슬래브 하단 150 아래까지).
              하나도 안 들어가면 보 하단에서 150 에 한 단.
              유로폼 바깥면 ~ 바깥면, 양 끝에 '플랫중앙' 블록
  버팀목      '버팀목5050' 블록, 합판 위 유로폼 바로 바깥 (양쪽)
  합판 12     유로폼 바깥에서 버팀목 폭(50)만큼 더 내민 길이
  장선 50     기존 'js50' 블록, 합판 밑. 가운데부터 120 / 가운데 양쪽 60 부터
              중 더 많이 들어가는 쪽 (유로폼 바깥면 안쪽에 다 들어가는 것만)
  84 각관     장선 밑, 보 옆면에서 바깥으로 250 씩
  가새        각관 끝(발끝) ~ 유로폼 바깥면, 윗단은 보 하단 + 600.
              거푸집이 그보다 낮으면 윗단을 슬래브 하단에 맞춘다
  적용 단면   일반 보 / 하부경사+보 / 계단실+보 / 상부경사+보. 데크는 제외.
  BEAM_FORM_DETAIL = False 면 예전 도면 그대로. MGT / 엑셀은 바뀌지 않는다.

안전 : 자체테스트 -> 앵커 전수 확인(각 1곳) -> 자동 백업 -> 치환 ->
       py_compile -> 실패 시 원복
사용 : python apply_beam_form_detail.py   (또는 더블클릭)
"""
import os
import sys
import shutil
import datetime
import py_compile

TARGET = "integrated.py"
GUARD = "def draw_beam_form_detail("
NEED = "def _make_case_pick("
ENCODINGS = ("utf-8", "cp949")

# ── A: 보 거푸집 그리기 함수 (draw_section_outline 바로 앞) ──
FUNC = u'''# ============================================================
# 보 거푸집 상세 (보를 가로로 자른 단면)
# ============================================================
BEAM_FORM_DETAIL    = True    # False 면 예전처럼 보 외곽만
BEAM_FORM_EURO_T    = 63.5    # 유로폼 두께
BEAM_FORM_PLY_T     = 12.0    # 보 하부 합판
BEAM_FORM_JOIST     = 50.0    # 장선 50x50 (js50 블록, 삽입점 = 아래 가운데)
BEAM_FORM_JOIST_SP  = 120.0   # 장선 간격
BEAM_FORM_PIPE_H    = 84.0    # 84 각관
BEAM_FORM_PIPE_OUT  = 250.0   # 각관 끝 / 가새 발끝: 보 옆면에서 바깥으로
BEAM_FORM_STRUT     = u"버팀목5050"   # 블록 이름 (삽입점 = 아래 가운데로 가정)
BEAM_FORM_STRUT_W   = 50.0    # 버팀목 폭 = 합판 내민 길이
BEAM_FORM_TIE_BLK   = u"플랫중앙"     # 플랫타이 양 끝 블록 (삽입점 = 유로폼 두께 가운데, 타이 중심선)
BEAM_FORM_TIE_SP    = 300.0   # 플랫타이 간격 (보 하단부터)
BEAM_FORM_TIE_TOP   = 150.0   # 플랫타이는 슬래브 하단에서 이만큼 아래까지만
BEAM_FORM_TIE_LOW   = 150.0   # 300 간격이 하나도 안 들어가면 보 하단에서 이 높이 한 단
BEAM_FORM_TIE_T     = 19.6    # 플랫타이 표기 폭
BEAM_FORM_BRACE_TOP = 600.0   # 가새 윗단: 보 하단에서 이 높이 (거푸집이 낮으면 슬래브 하단)
BEAM_FORM_BRACE_W   = 50.0    # 가새 표기 폭


def beam_form_tie_levels(form_h):
    """보 하단 기준 플랫타이 높이 목록. form_h = 보높이 - 슬래브두께."""
    out = []
    y = BEAM_FORM_TIE_SP
    while y <= form_h - BEAM_FORM_TIE_TOP + 1e-6:
        out.append(y)
        y += BEAM_FORM_TIE_SP
    if not out and form_h > BEAM_FORM_TIE_LOW + 1e-6:
        out = [BEAM_FORM_TIE_LOW]
    return out


def beam_form_joist_xs(span):
    """
    장선 중심 X (가운데 = 0). 가운데부터 120 간격 / 가운데 양쪽 60 부터 120 간격
    중 span(유로폼 바깥면 ~ 바깥면) 안에 장선이 통째로 더 많이 들어가는 쪽.
    """
    half = span / 2.0 - BEAM_FORM_JOIST / 2.0
    best = []
    for x0 in (0.0, BEAM_FORM_JOIST_SP / 2.0):
        xs = []
        x = x0
        while x <= half + 1e-6:
            xs.append(x)
            if x > 1e-6:
                xs.append(-x)
            x += BEAM_FORM_JOIST_SP
        if len(xs) > len(best):
            best = xs
    return sorted(best)


def draw_beam_form_detail(ms, xl, xr, yb, ytl, ytr=None):
    """
    보 거푸집 상세. xl / xr = 보 좌·우면, yb = 보 하단,
    ytl / ytr = 좌·우 보 옆면의 슬래브 하단 (상부경사면 서로 다름).
    반환: {"ties": 플랫타이 단수, "joists": 장선 개수}
    """
    xl = float(xl); xr = float(xr); yb = float(yb); ytl = float(ytl)
    ytr = ytl if ytr is None else float(ytr)
    e = BEAM_FORM_EURO_T; s = BEAM_FORM_STRUT_W
    y_ply = yb - BEAM_FORM_PLY_T                    # 합판 밑 = 장선 위
    y_pipe = y_ply - BEAM_FORM_JOIST                # 장선 밑 = 각관 위
    for x, sg, yt in ((xl, -1.0, ytl), (xr, 1.0, ytr)):
        xo = x + sg * e
        # 유로폼 (안쪽 면은 보 옆면 선)
        draw_line(ms, xo, yb, xo, yt)
        draw_line(ms, x, yb, xo, yb)
        draw_line(ms, x, yt, xo, yt)
        # 버팀목
        insert_block(ms, BEAM_FORM_STRUT, xo + sg * s / 2.0, yb)
        # 가새: 발끝은 각관 끝, 윗단은 유로폼 바깥면
        f_o = x + sg * BEAM_FORM_PIPE_OUT
        f_i = f_o - sg * BEAM_FORM_BRACE_W
        t_i = xo
        t_o = xo + sg * BEAM_FORM_BRACE_W
        y_top = min(yb + BEAM_FORM_BRACE_TOP, yt)
        draw_line(ms, f_i, y_pipe, t_i, y_top)
        draw_line(ms, f_o, y_pipe, t_o, y_top)
        draw_line(ms, f_o, y_pipe, f_i, y_pipe)
        draw_line(ms, t_o, y_top, t_i, y_top)
    # 합판 / 각관
    draw_rect(ms, xl - e - s, y_ply, xr + e + s, yb)
    draw_rect(ms, xl - BEAM_FORM_PIPE_OUT, y_pipe - BEAM_FORM_PIPE_H,
              xr + BEAM_FORM_PIPE_OUT, y_pipe)
    # 장선
    xc = (xl + xr) / 2.0
    js = beam_form_joist_xs(xr - xl + 2.0 * e)
    for dx in js:
        insert_block(ms, "js50", xc + dx, y_pipe)
    # 플랫타이
    ties = beam_form_tie_levels(min(ytl, ytr) - yb)
    h = BEAM_FORM_TIE_T / 2.0
    for lv in ties:
        y = yb + lv
        for dy in (-h, 0.0, h):
            draw_line(ms, xl - e, y + dy, xr + e, y + dy)
        insert_block(ms, BEAM_FORM_TIE_BLK, xl - e / 2.0, y)
        insert_block(ms, BEAM_FORM_TIE_BLK, xr + e / 2.0, y)
    return {"ties": len(ties), "joists": len(js)}


'''
A_OLD = u'''def draw_section_outline(ms,ox,oy,length,height,slab_t,label="",has_beam=False'''
A_NEW = FUNC + A_OLD

# ── B: 일반 / 하부경사 / 계단실 보 단면에서 부른다 (데크 제외) ──
B_OLD = u'''        draw_line(ms,bx1,by_top,bx1,by_bot); draw_line(ms,bx1,by_bot,bx2,by_bot); draw_line(ms,bx2,by_bot,bx2,by_top)
'''
B_NEW = B_OLD + u'''        if BEAM_FORM_DETAIL and not is_deck:
            draw_beam_form_detail(ms, bx1, bx2, by_bot, by_top)
'''

# ── C: 상부경사 + 보 ──
C_OLD = u'''    draw_line(ms, ox + bx1, oy + yb, ox + bx1, oy + yt(bx1) - sv)
'''
C_NEW = C_OLD + u'''    if BEAM_FORM_DETAIL:
        draw_beam_form_detail(ms, ox + bx0, ox + bx1, oy + yb,
                              oy + yt(bx0) - sv, oy + yt(bx1) - sv)
'''

PATCHES = [
    (u"A 보 거푸집 함수", A_OLD, A_NEW),
    (u"B 보 단면에서 호출", B_OLD, B_NEW),
    (u"C 상부경사+보에서 호출", C_OLD, C_NEW),
]


def selftest():
    print(u"[자체테스트]")
    ok = True
    for name, _o, new in PATCHES:
        if name.startswith(u"A"):
            frag = FUNC
        elif name.startswith(u"B"):
            frag = u"def f():\n    if 1:\n" + new
        else:
            frag = u"def f():\n" + new
        try:
            compile(frag, name, "exec")
            print(u"   O  {0} 문법".format(name))
        except SyntaxError as e:
            print(u"   X  {0} 문법: {1}".format(name, e)); ok = False

    # 동작: 그리기 함수를 가짜 선/블록으로 돌려 규칙 확인
    ns = {}
    exec(FUNC, ns)
    L = []; B = []
    ns["draw_line"] = lambda ms, x1, y1, x2, y2: L.append((x1, y1, x2, y2))
    ns["draw_rect"] = lambda ms, x1, y1, x2, y2: L.append((x1, y1, x2, y2))
    ns["insert_block"] = lambda ms, n, x, y, *a, **k: B.append((n, x, y))

    def chk(cond, msg):
        if not cond:
            print(u"   X  " + msg)
        return cond
    tl = ns["beam_form_tie_levels"]
    ok &= chk(tl(650) == [300.0], u"타이 650 -> [300]")
    ok &= chk(tl(1050) == [300.0, 600.0, 900.0], u"타이 1050 -> 300/600/900")
    ok &= chk(tl(400) == [150.0], u"타이 400 -> [150]")
    ok &= chk(tl(100) == [], u"타이 100 -> 없음")
    jx = ns["beam_form_joist_xs"]
    # 보폭 400 + 유로폼 127 = 527: 가운데형 0,±120,±240(끝 265 > 263.5 X) -> 3 / 60형 ±60,±180 -> 4
    ok &= chk(len(jx(527.0)) == 4 and jx(527.0)[0] == -180.0, u"장선 527 -> 60형 4개")
    r = ns["draw_beam_form_detail"](None, 0.0, 500.0, 0.0, 650.0)
    ok &= chk(r["ties"] == 1, u"보 500x800(슬래브150) 타이 1단")
    names = [b[0] for b in B]
    ok &= chk(names.count(u"플랫중앙") == 2 and names.count(u"버팀목5050") == 2,
              u"블록 개수")
    del L[:]; del B[:]
    ns["draw_beam_form_detail"](None, 0.0, 500.0, 0.0, 300.0)   # 얕은 보: 가새 윗단 = 슬래브 하단
    tops = [ln[3] for ln in L if abs(ln[1] - (-62.0)) < 1e-6 and ln[3] > 0]
    ok &= chk(tops and max(tops) <= 300.0 + 1e-6, u"얕은 보 가새 윗단 <= 슬래브 하단")
    print(u"   {0}  규칙 시험".format(u"O" if ok else u"X"))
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
        print(u"[중단] apply_case_3_picker.py (패치 48) 까지 먼저 적용하세요.")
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
    print(u"[완료] 보 단면에 거푸집 상세를 그립니다.")
    print(u"       (끄기: integrated.py 의 BEAM_FORM_DETAIL = False)")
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
