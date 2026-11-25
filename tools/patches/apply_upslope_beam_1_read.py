# -*- coding: utf-8 -*-
"""
apply_upslope_beam_1_read.py
[기능] 상부경사+보 1단계 - [상부읽기] 가 보까지 인식

대상 : integrated.py (같은 폴더)
선행 : fix_excel_stair_values.py 까지 적용본

[지금]
  [상부읽기] 는 바닥선 + 경사선만 본다. 보 측면(수직선)은 버리고,
  보 하단(수평선)은 '수평선이 n개' 경고만 낸다. 보 있음이 켜져 있으면
  '아직 지원하지 않습니다' 만 띄운다.

[바뀌는 것]
  같은 선택(바닥선 + 경사선 + 보 측면/하단)에서 보를 찾는다.
    보 하단 = 바닥보다 높고, 슬래브 상단보다 아래, 구간 안에 있는 수평선 중
              같은 X 범위에서 가장 위의 선 (아래 형틀선은 무시)
    보 좌/우면 = 보 하단 양 끝 (가까운 수직선이 있으면 그 선에 맞춤)
    LS = 보 좌면 - 구간 왼쪽 끝,  RS = 구간 오른쪽 끝 - 보 우면,  보폭 = 우면 - 좌면
    보춤 = 보 중심의 슬래브 상단 - 보 하단 (수직, 일반 보와 같은 '전체 춤')
  탭3 LS / RS / 보폭 / 보높이 / 보 있음, 탭1 보폭 / 보높이(엑셀용)를 채운다.
  보가 없으면 보 있음을 끈다.
  보가 2개 이상이거나 보춤이 슬래브보다 얕으면 읽기를 멈추고 알린다.

안전 : 자체테스트 -> 앵커 전수 확인(각 1곳) -> 자동 백업 -> 치환 ->
       py_compile -> 실패 시 원복
사용 : python apply_upslope_beam_1_read.py   (또는 더블클릭)
"""
import os
import sys
import shutil
import datetime
import py_compile

TARGET = "integrated.py"
GUARD = "def upslope_detect_beam("
NEED = "def excel_layout_values("
ENCODINGS = ("utf-8", "cp949")

A_OLD = u'''def build_upslope_info(line_pairs, tol=1e-3):
'''
A_NEW = u'''UPSLOPE_BEAM_MIN_RISE = 100.0     # 바닥에서 이만큼 위의 수평선부터 보 하단 후보
UPSLOPE_BEAM_SNAP     = 30.0      # 보 하단 끝에서 이 안의 수직선에 좌/우면을 맞춘다


def upslope_detect_beam(horiz, verts, top, base_y, st=None):
    """
    상부 경사 단면 선에서 보(경사와 직교, 하단 수평) 하나를 찾는다.
    horiz : 수평선 [((x0,y),(x1,y)), ...]   verts : 수직선 [((x,ylo),(x,yhi)), ...]
    top   : 슬래브 상단 경사선 ((ax,ay),(bx,by)), ax < bx
    반환  : None(보 없음) / {"error": 사유} /
            {"has_beam", "beam_x0", "beam_w", "beam_h", "ls_l", "rs", "beam_y", "msg"}
    """
    (ax, ay), (bx, by) = top

    def ytop(x):
        return ay + (by - ay) * (float(x) - ax) / (bx - ax)

    cands = []
    for (p, q) in horiz:
        y = float(p[1])
        x0 = min(p[0], q[0]); x1 = max(p[0], q[0])
        if y < float(base_y) + UPSLOPE_BEAM_MIN_RISE:
            continue                         # 바닥선
        if x1 - x0 < 100.0 or x0 < ax - 1.0 or x1 > bx + 1.0:
            continue                         # 구간 밖 / 너무 짧음
        if y >= min(ytop(x0), ytop(x1)) - 1.0:
            continue                         # 슬래브 상단보다 위
        cands.append((x0, x1, y))
    if not cands:
        return None

    # 같은 X 범위끼리 묶고 가장 위의 선(= 보 하단)만 남긴다 (아래는 형틀선)
    groups = []
    for c in sorted(cands, key=lambda c: -c[2]):
        for g in groups:
            if c[0] < g[1] - 1.0 and c[1] > g[0] + 1.0:
                break
        else:
            groups.append(c)
    if len(groups) > 1:
        return {"error": u"보 하단으로 보이는 수평선이 {0}곳입니다 "
                         u"(X {1}).\\n상부경사+보는 보 1개만 지원합니다.".format(
                             len(groups), u", ".join(u"{0:.0f}~{1:.0f}".format(
                                 g[0] - ax, g[1] - ax) for g in groups))}
    x0, x1, yb = groups[0]

    # 보 측면 수직선이 있으면 거기에 맞춘다 (보 하단에서 위로 올라가는 선)
    def _snap(xe):
        best = None
        for (p, q) in verts:
            vx = float(p[0]); ylo = min(p[1], q[1]); yhi = max(p[1], q[1])
            if abs(vx - xe) > UPSLOPE_BEAM_SNAP:
                continue
            if ylo > yb + 1.0 or yhi < yb + 10.0:
                continue
            if best is None or abs(vx - xe) < abs(best - xe):
                best = vx
        return xe if best is None else best

    x0 = _snap(x0); x1 = _snap(x1)
    bw = x1 - x0
    bh = ytop((x0 + x1) / 2.0) - yb
    if bw < 150.0:
        return {"error": u"보폭이 {0:.0f} 로 너무 작습니다. 보 하단선을 확인하세요.".format(bw)}
    if st is not None and bh <= float(st) + 1.0:
        return {"error": u"보춤 {0:.0f} 이 슬래브 두께 {1:.0f} 보다 얕습니다.\\n"
                         u"보 하단선이 아니라 형틀선이 잡힌 게 아닌지 확인하세요.".format(bh, st)}
    ls_l = x0 - ax
    rs = bx - x1
    msg = (u"\\n\\n[보] LS {0:.0f} / 보폭 {1:.0f} / RS {2:.0f}\\n"
           u"보춤 {3:.0f} (보 중심 슬래브 상단 기준, 하단 수평)".format(ls_l, bw, rs, bh))
    return {"has_beam": True, "beam_x0": ls_l, "beam_w": bw, "beam_h": bh,
            "ls_l": ls_l, "rs": rs, "beam_y": yb - float(base_y), "msg": msg}


def build_upslope_info(line_pairs, tol=1e-3):
'''

B_OLD = u'''    horiz = []
    slope = []
    for (x1, y1), (x2, y2) in (line_pairs or []):
        if abs(x2 - x1) < tol:
            continue                       # 수직선(외곽 양 끝 등)은 무시
'''
B_NEW = u'''    horiz = []
    slope = []
    verts = []                             # 보 측면 확인용
    for (x1, y1), (x2, y2) in (line_pairs or []):
        if abs(x2 - x1) < tol:
            verts.append(((x1, min(y1, y2)), (x2, max(y1, y2))))
            continue                       # 수직선(외곽 양 끝 등)은 무시
'''

C_OLD = u'''    if len(horiz) > 1:
        warn += u"\\n\\n※ 수평선이 {0}개입니다. 가장 낮은 선을 바닥으로 봤습니다.".format(
            len(horiz))
'''
C_NEW = u'''    # 보(경사와 직교, 하단 수평) 인식
    beam = upslope_detect_beam(horiz, verts, slope[0], base_y, st)
    if beam is not None and "error" in beam:
        return {"error": beam["error"]}
    if beam is None and len(horiz) > 1:
        warn += u"\\n\\n※ 수평선이 {0}개입니다. 가장 낮은 선을 바닥으로 봤습니다.".format(
            len(horiz))
'''

D_OLD = u'''    return {"ls": ls, "drop": drop, "high": high, "h": h, "st": st,
            "cos": cosv, "base_y": base_y,
            "n_slope": len(slope), "n_horiz": len(horiz), "msg": msg}
'''
D_NEW = u'''    out = {"ls": ls, "drop": drop, "high": high, "h": h, "st": st,
           "cos": cosv, "base_y": base_y,
           "n_slope": len(slope), "n_horiz": len(horiz), "msg": msg,
           "has_beam": False}
    if beam is not None:
        out.update(beam)
        out["msg"] = msg + beam["msg"]
    return out
'''

E_OLD = u'''        def _make_read_upslope(_uv, _dropv, _dirv, _lsv, _t1_slab, _t1_h, _hasv):
            def on_click():
                info = read_upslope_from_cad()
                if info is None:
                    return
                _lsv.set("{0:.0f}".format(info["ls"]))
'''
E_NEW = u'''        def _make_read_upslope(_uv, _dropv, _dirv, _lsv, _t1_slab, _t1_h, _hasv,
                               _tv=None):
            def on_click():
                info = read_upslope_from_cad()
                if info is None:
                    return
                _lsv.set("{0:.0f}".format(info["ls"]))
                # 보까지 읽었으면 LS/RS/보폭/보높이/보 있음 + 탭1 보폭/보높이(엑셀용)
                _tv2 = _tv or {}
                def _put(_k, _val):
                    _v = _tv2.get(_k)
                    if _v is not None:
                        _v.set(_val)
                if info.get("has_beam"):
                    _lsv.set("{0:.0f}".format(info["ls_l"]))
                    _put("rs", "{0:.0f}".format(info["rs"]))
                    _put("beam_w", "{0:.0f}".format(info["beam_w"]))
                    _put("beam_h", "{0:.0f}".format(info["beam_h"]))
                    _put("bo1", "{0:.0f}".format(info["beam_w"]))
                    _put("bo2", "{0:.0f}".format(info["beam_h"]))
                    _hasv.set(True)
                elif _hasv.get():
                    _hasv.set(False)
                    _put("rs", "0")
                    info = dict(info)
                    info["msg"] = info["msg"] + u"\\n\\n※ 보가 없어 '보 있음' 을 껐습니다."
'''

F_OLD = u'''                _extra = u""
                if _hasv.get():
                    _extra = (u"\\n\\n※ 보 있음이 켜져 있습니다. 상부 경사 + 보 단면은 "
                              u"아직 지원하지 않습니다.")
                messagebox.showinfo(u"상부읽기 완료", info["msg"] + _extra)
'''
F_NEW = u'''                messagebox.showinfo(u"상부읽기 완료", info["msg"])
'''

G_OLD = u'''                    command=_make_read_upslope(_ups["on"], _ups["drop"],
                                               _ups["dir"], ls_v, sv[0], sv[3],
                                               has_v),
'''
G_NEW = u'''                    command=_make_read_upslope(_ups["on"], _ups["drop"],
                                               _ups["dir"], ls_v, sv[0], sv[3],
                                               has_v, _sb_tabvars),
'''

PATCHES = [
    (u"A 보 인식 함수", A_OLD, A_NEW),
    (u"B 수직선 보관", B_OLD, B_NEW),
    (u"C 보 인식 호출", C_OLD, C_NEW),
    (u"D 결과에 보 정보", D_OLD, D_NEW),
    (u"E 탭3/탭1 기입", E_OLD, E_NEW),
    (u"F 미지원 안내 제거", F_OLD, F_NEW),
    (u"G 버튼 연결", G_OLD, G_NEW),
]


def _lines_with_beam(ls=7000.0, drop=600.0, high="R", h=4500.0, st=200.0,
                     bx0=3000.0, bw=500.0, bh=800.0, form=True):
    """시험용 상부경사+보 단면 선 (바닥 0, 왼쪽 끝 x=0)."""
    def yt(x):
        r = (1.0 - x / ls) if high == "R" else (x / ls)
        return h - drop * r
    L = [((0.0, 0.0), (ls, 0.0)),                       # 바닥
         ((0.0, yt(0.0)), (ls, yt(ls))),                # 슬래브 상단
         ((0.0, 0.0), (0.0, yt(0.0))), ((ls, 0.0), (ls, yt(ls)))]
    import math
    cosv = ls / math.hypot(ls, drop)
    sv = st / cosv
    bx1 = bx0 + bw
    yb = yt(bx0 + bw / 2.0) - bh
    L += [((0.0, yt(0.0) - sv), (bx0, yt(bx0) - sv)),   # 슬래브 하단 좌
          ((bx1, yt(bx1) - sv), (ls, yt(ls) - sv)),     # 슬래브 하단 우
          ((bx0, yb), (bx0, yt(bx0) - sv)), ((bx1, yb), (bx1, yt(bx1) - sv)),
          ((bx0, yb), (bx1, yb))]                       # 보 하단
    if form:
        for off in (12, 62, 187):
            v = (st + off) / cosv
            L.append(((0.0, yt(0.0) - v), (bx0 - 63.5, yt(bx0 - 63.5) - v)))
            L.append(((bx1 + 63.5, yt(bx1 + 63.5) - v), (ls, yt(ls) - v)))
        for off in (12, 62, 271):
            L.append(((bx0 - 30, yb - off), (bx1 + 30, yb - off)))
    return L


def selftest():
    print(u"[자체테스트]")
    ok = True
    src_fn = A_NEW.split(u"def build_upslope_info(")[0]
    ns = {}
    exec(compile(src_fn, "<A>", "exec"), ns)
    det = ns["upslope_detect_beam"]

    def run(lines, st=200.0):
        horiz = []; verts = []; slope = []
        for (x1, y1), (x2, y2) in lines:
            if abs(x2 - x1) < 1e-3:
                verts.append(((x1, min(y1, y2)), (x2, max(y1, y2)))); continue
            a, b = ((x1, y1), (x2, y2)) if x1 <= x2 else ((x2, y2), (x1, y1))
            (horiz if abs(b[1] - a[1]) < 1e-3 else slope).append((a, b))
        base = min(a[1] for a, b in horiz)
        def _yx(sg, x):
            (ax_, ay_), (bx_, by_) = sg
            return ay_ + (by_ - ay_) * (x - ax_) / (bx_ - ax_)
        top = max(slope, key=lambda sg: _yx(sg, 0.0))     # 실제 코드와 같은 기준
        return det(horiz, verts, top, base, st)

    r = run(_lines_with_beam())
    if not r or r.get("error") or abs(r["ls_l"] - 3000) > 0.01 or abs(r["beam_w"] - 500) > 0.01 \
            or abs(r["rs"] - 3500) > 0.01 or abs(r["beam_h"] - 800) > 0.01:
        print(u"   X  보 인식: {0}".format(r)); ok = False
    else:
        print(u"   O  보 인식 (형틀선 포함): LS 3000 / 보폭 500 / RS 3500 / 보춤 800")
    r = run(_lines_with_beam(high="L", bx0=1200, bw=400, bh=650, form=False))
    if not r or abs(r["ls_l"] - 1200) > 0.01 or abs(r["beam_h"] - 650) > 0.01:
        print(u"   X  왼쪽이 높은 경사: {0}".format(r)); ok = False
    else:
        print(u"   O  왼쪽이 높은 경사 / 형틀선 없음")
    L = [l for l in _lines_with_beam() if not (abs(l[0][1] - l[1][1]) < 1e-3 and l[0][1] > 1)]
    if run(L) is not None:
        print(u"   X  보 하단이 없으면 None 이어야 함"); ok = False
    else:
        print(u"   O  보 하단선이 없으면 보 없음")
    L = _lines_with_beam() + [((5200.0, 3000.0), (5600.0, 3000.0))]
    r = run(L)
    if not (r and r.get("error")):
        print(u"   X  보 2개는 오류여야 함: {0}".format(r)); ok = False
    else:
        print(u"   O  보 2개는 멈추고 알림")
    import textwrap
    for nm, o, n in [p for p in PATCHES if p[0].startswith(u"E")]:
        _old = set(o.split(u"\n"))
        _add = u"\n".join(l for l in n.split(u"\n") if l not in _old)
        _add = textwrap.dedent(_add)
        if nm.startswith(u"B"):
            _add = u"for _q in []:\n    if 1:\n" + textwrap.indent(_add, u"        ")
        if nm.startswith(u"E"):
            _add = _add + u"\n            pass\n        return on_click\n"
        if nm.startswith(u"G"):
            _add = u"f(" + _add.strip() + u")"
        try:
            compile(_add.replace(u"return {", u"_r = {").replace(u"return out", u"_r = out"),
                    "<x>", "exec")
        except SyntaxError as e:
            print(u"   X  {0} 문법: {1}".format(nm, e)); ok = False
    if ok:
        print(u"   O  연결 코드 문법")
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
        print(u"[중단] fix_excel_stair_values.py 까지 먼저 적용하세요.")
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
    print(u"[완료] [상부읽기] 가 보(LS / 보폭 / 보춤 / RS)까지 읽습니다.")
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
