# -*- coding: utf-8 -*-
r"""
apply_upslope_polyline.py
[상부경사] 슬래브 상단이 꺾인 선 (평탄 + 경사 여러 단) (패치 75)

대상 : integrated.py (같은 폴더)
선행 : apply_one_side_slab_count.py (패치 74)

[원인]
  상부경사는 슬래브 상단을 경사 직선 1개(낙차 / 높은쪽)로만 계산했다. 평탄부 + 경사가 섞이면
  [상부읽기] / [단면읽기] 가 가장 위 경사선 1줄만 슬래브로 보고 (예: 구간폭 7957, 두께 126),
  평탄부와 그 안의 보는 빠졌다.

[바뀌는 것]
  1. 읽기: 슬래브 상단선이 여러 줄로 이어지면(평탄 포함) 꺾인 선 그대로 읽는다.
     두께 = 가장 긴 구간 아래 평행선까지 직교 거리. 보 = 전 구간에서, 양 끝에 보 옆면(수직선)이
     있는 수평선 (평탄부 슬래브 하단 / 형틀선과 구분). 탭3 낙차 / 높은쪽 은 참고값으로 채움.
  2. 배치 / 기둥: 수직재마다 그 X 의 슬래브 상단을 (두께 + 187) 직교 옵셋한 선으로 유헤드 목표.
     보 상단 = 보 중심의 꺾인 선 높이. 잭 전 구간 공통 / P17 위치별 (예전과 같음).
  3. A-A 외곽: 슬래브 상단 / 하단 / 형틀선(12/62/187) 꺾인 선, 장선은 마디마다 그 기울기.
     보: 옆면 연직, 하단 수평 (예전과 같음).
  4. B-B / 엑셀 층고 / 탭3 상태 색 / 미리보기: 같은 계산 (B-B = 동바리 최고 지점).
  꺾인 선은 단면 번호별로 기억 (하부경사 프로파일처럼 세션 동안). 구간폭이 바뀌면 직선으로 계산 + 안내.
  상단이 경사 직선 1개인 기존 단면은 결과 불변.

안전 : 자체테스트 -> 앵커 전수 확인(각 1곳) -> 자동 백업 -> 치환 ->
       py_compile -> 실패 시 원복
사용 : python apply_upslope_polyline.py   (또는 더블클릭)
"""
import os
import sys
import ast
import shutil
import datetime
import py_compile

TARGET = "integrated.py"
GUARD = "def upslope_read_prof("
NEED = "_sam_one and not _sam_sides[0]"
ENCODINGS = ("utf-8", "cp949")

PATCHES = []


def P(name, a, b):
    PATCHES.append((name, a, b))


HELPERS = u'''# ── 상부경사 꺾인 선 (패치 75) ──
# 슬래브 상단이 평탄 + 경사 여러 단으로 꺾인 단면. [상부읽기] 가 읽은 꼭짓점 [(x, y)] 를
# 단면 번호별로 둔다 (x = 구간 왼쪽 끝 0, y = 바닥 기준). 직선 1개는 None = 예전 계산 그대로.
UPSLOPE_PROFS = {}
_UPSLOPE_PROF_SAID = set()


def upslope_prof_use(prof, total, h):
    """읽은 꺾인 선을 지금 입력(구간폭 total, 층고 h = 최고점)에 맞춰 돌려준다. 못 쓰면 None."""
    if not prof or len(prof) < 3:
        return None
    try:
        pts = [(float(p[0]), float(p[1])) for p in prof]
        total = float(total); h = float(h)
    except Exception:
        return None
    w = pts[-1][0] - pts[0][0]
    if abs(w - total) > 2.0:
        _k = (int(round(w)), int(round(total)))
        if _k not in _UPSLOPE_PROF_SAID:
            _UPSLOPE_PROF_SAID.add(_k)
            print(u"[상부경사] 읽은 꺾인 선 폭 {0:.0f} 와 지금 구간폭 {1:.0f} 이 달라 "
                  u"직선(낙차 / 높은쪽)으로 계산합니다. [상부읽기] 를 다시 하세요.".format(w, total))
        return None
    x0 = pts[0][0]
    dy = h - max(y for _x, y in pts)
    return [(x - x0, y + dy) for x, y in pts]


def upslope_prof_seg(prof, x):
    """x 가 놓인 구간 번호 (양 끝 밖은 끝 구간)."""
    x = float(x)
    for k in range(len(prof) - 2):
        if x <= prof[k + 1][0]:
            return k
    return len(prof) - 2


def upslope_prof_y(prof, x):
    """꺾인 선 위 x 의 높이 (양 끝 밖은 끝 구간 연장)."""
    k = upslope_prof_seg(prof, x)
    (ax, ay), (bx, by) = prof[k], prof[k + 1]
    if abs(bx - ax) < 1e-9:
        return ay
    return ay + (by - ay) * (float(x) - ax) / (bx - ax)


def upslope_prof_offset(prof, d):
    """꺾인 선을 경사면 직교로 d 만큼 아래로 옮긴 선. 꼭짓점 = 이웃 옵셋선의 교점,
    양 끝은 구간 끝(X 0 / 끝) 수직선 위."""
    d = float(d)
    lines = []
    for k in range(len(prof) - 1):
        (ax, ay), (bx, by) = prof[k], prof[k + 1]
        dx = bx - ax; dy = by - ay
        ln = (dx * dx + dy * dy) ** 0.5
        lines.append(((ax + d * dy / ln, ay - d * dx / ln), (dx, dy)))

    def _y_on(l, x):
        (px, py), (dx, dy) = l
        return py + dy * (x - px) / dx

    out = [(prof[0][0], _y_on(lines[0], prof[0][0]))]
    for k in range(1, len(lines)):
        (p1x, p1y), (d1x, d1y) = lines[k - 1]
        (p2x, p2y), (d2x, d2y) = lines[k]
        den = d1x * d2y - d1y * d2x
        if abs(den) < 1e-9:
            out.append((prof[k][0], _y_on(lines[k], prof[k][0])))
            continue
        t = ((p2x - p1x) * d2y - (p2y - p1y) * d2x) / den
        out.append((p1x + t * d1x, p1y + t * d1y))
    out.append((prof[-1][0], _y_on(lines[-1], prof[-1][0])))
    return out


def upslope_prof_targets(prof, xs, st):
    """수직재 위치별 유헤드 상단 목표 = 슬래브 상단을 (두께 + 형틀 187) 직교 옵셋한 선."""
    off = upslope_prof_offset(prof, float(st) + UPSLOPE_FORM_H)
    return dict((x, upslope_prof_y(off, float(x))) for x in xs)


def upslope_prof_clip(prof, a, b):
    """꺾인 선의 X 구간 [a, b] 부분 선분 [((x0, y0), (x1, y1)), ...]."""
    out = []
    for k in range(len(prof) - 1):
        x0 = max(prof[k][0], a); x1 = min(prof[k + 1][0], b)
        if x1 - x0 > 1e-6:
            (ax, ay), (bx, by) = prof[k], prof[k + 1]
            out.append(((x0, ay + (by - ay) * (x0 - ax) / (bx - ax)),
                        (x1, ay + (by - ay) * (x1 - ax) / (bx - ax))))
    return out


def upslope_read_prof(horiz, slope, base_y, tol=1e-3):
    """선에서 슬래브 상단 꺾인 선을 찾는다 (평탄 + 경사 여러 단).
    반환 (꼭짓점, 상단 선들, 후보 선들). 상단이 직선 1개 / 이어지지 않으면 None (= 예전 읽기)."""
    cand = list(slope) + [s for s in horiz if s[0][1] > base_y + 1.0]
    if len(cand) < 2:
        return None

    def _y(s, x):
        (ax, ay), (bx, by) = s
        return ay if bx - ax < 1e-9 else ay + (by - ay) * (x - ax) / (bx - ax)

    top = []
    for s in cand:
        xm = (s[0][0] + s[1][0]) / 2.0
        ym = max(_y(t, xm) for t in cand if t[0][0] - 1.0 <= xm <= t[1][0] + 1.0)
        if _y(s, xm) >= ym - 1.0:
            top.append(s)
    top.sort(key=lambda s: s[0][0])
    if len(top) < 2 or not any(abs(s[1][1] - s[0][1]) > tol for s in top):
        return None
    pts = [top[0][0]]
    for k in range(len(top) - 1):
        e = top[k][1]; s2 = top[k + 1][0]
        if abs(e[0] - s2[0]) > 2.0 or abs(e[1] - s2[1]) > 2.0:
            return None
        pts.append(((e[0] + s2[0]) / 2.0, (e[1] + s2[1]) / 2.0))
    pts.append(top[-1][1])
    return pts, top, cand


def upslope_info_from_prof(pf, horiz, verts, base_y, n_slope):
    """꺾인 선 상부경사 읽기 결과 (build_upslope_info 와 같은 키 + 'prof')."""
    import math
    pts, top, cand = pf
    ax = pts[0][0]; bx = pts[-1][0]
    ls = bx - ax
    rel = [(x - ax, y - base_y) for x, y in pts]
    hs = [y for _x, y in rel]
    drop = max(hs) - min(hs)
    high = "L" if rel[0][1] >= rel[-1][1] else "R"
    h = max(hs)

    def _y(s, x):
        (sx, sy), (ex, ey) = s
        return sy if ex - sx < 1e-9 else sy + (ey - sy) * (x - sx) / (ex - sx)

    # 두께: 가장 긴 상단 구간 바로 아래 평행선까지 직교 거리
    st = None; cosv = 1.0
    for T in sorted(top, key=lambda s: -(s[1][0] - s[0][0])):
        kT = (T[1][1] - T[0][1]) / (T[1][0] - T[0][0])
        best = None
        for S in cand:
            if S in top or S[1][0] - S[0][0] < 1e-6:
                continue
            kS = (S[1][1] - S[0][1]) / (S[1][0] - S[0][0])
            if abs(kS - kT) > 0.003:
                continue
            o0 = max(T[0][0], S[0][0]); o1 = min(T[1][0], S[1][0])
            if o1 - o0 < 0.5 * min(T[1][0] - T[0][0], S[1][0] - S[0][0]):
                continue
            g = _y(T, (o0 + o1) / 2.0) - _y(S, (o0 + o1) / 2.0)
            if g > 1.0 and (best is None or g < best):
                best = g
        if best is not None:
            cosv = 1.0 / (1.0 + kT * kT) ** 0.5
            st = best * cosv
            break

    beam = upslope_detect_beam(horiz, verts, (pts[0], pts[-1]), base_y, st,
                               ytop_fn=lambda x: upslope_prof_y(pts, x), need_sides=True)
    if beam is not None and "error" in beam:
        return {"error": beam["error"]}

    parts = []
    for k in range(len(rel) - 1):
        dx = rel[k + 1][0] - rel[k][0]; dy = rel[k + 1][1] - rel[k][1]
        parts.append(u"{0:.0f}({1})".format(dx, u"평탄" if abs(dy) < 1.0 else u"{0:.1f}°".format(
            math.degrees(math.atan2(abs(dy), dx)))))
    warn = u""
    if st is not None and st > 400:
        warn = (u"\\n\\n※ 두께가 {0:.0f} 로 큽니다. 슬래브 상단·하단이 아니라 "
                u"합판/장선/멍에선이 위로 잡힌 게 아닌지 확인하세요.".format(st))
    msg = (u"슬래브 상단 꺾인 선 {0}구간: {1}\\n"
           u"구간폭 {2:.0f} / 낙차 {3:.1f} / 높은쪽 {4}\\n"
           u"층고(최고) {5:.0f} / 슬래브 두께 {6}{7}\\n"
           u"※ 꺾인 선은 읽은 모양 그대로 씁니다 (탭3 낙차 / 높은쪽은 참고값).".format(
               len(rel) - 1, u" + ".join(parts), ls, drop, high, h,
               (u"{0:.1f} (직교 거리)".format(st) if st is not None else u"미확인"), warn))
    out = {"ls": ls, "drop": drop, "high": high, "h": h, "st": st,
           "cos": cosv, "base_y": base_y,
           "n_slope": n_slope, "n_horiz": len(horiz), "msg": msg,
           "has_beam": False, "prof": [[x, y] for x, y in rel]}
    if beam is not None:
        out.update(beam)
        out["msg"] = msg + beam["msg"]
    return out


def build_upslope_info(line_pairs, tol=1e-3):
'''

P(u"A 꺾인 선 함수", u"def build_upslope_info(line_pairs, tol=1e-3):\n", HELPERS)

P(u"B 읽기: 꺾인 선이면 그 모양", u"""    x_ref = min(a[0] for a, b in slope)
    slope.sort(key=lambda s: -_y_at(s, x_ref))   # 위에서 아래로
""", u"""    # 슬래브 상단이 꺾인 선(평탄 + 경사 여러 단)이면 그 모양 그대로 읽는다 (패치 75)
    _pf75 = upslope_read_prof(horiz, slope, base_y, tol)
    if _pf75 is not None:
        return upslope_info_from_prof(_pf75, horiz, verts, base_y, len(slope))

    x_ref = min(a[0] for a, b in slope)
    slope.sort(key=lambda s: -_y_at(s, x_ref))   # 위에서 아래로
""")

P(u"C 보 찾기 인자", u"def upslope_detect_beam(horiz, verts, top, base_y, st=None):\n",
  u"def upslope_detect_beam(horiz, verts, top, base_y, st=None, ytop_fn=None, need_sides=False):\n")

P(u"D 보 찾기 상단 높이", u"""    (ax, ay), (bx, by) = top

    def ytop(x):
        return ay + (by - ay) * (float(x) - ax) / (bx - ax)
""", u"""    (ax, ay), (bx, by) = top

    def ytop(x):
        if ytop_fn is not None:                  # 꺾인 선 (패치 75)
            return ytop_fn(float(x))
        return ay + (by - ay) * (float(x) - ax) / (bx - ax)

    def _side_at(xe, y):
        # 보 하단 끝에서 위로 올라가는 보 옆면 (구간 양 끝 벽선 제외)
        for (p, q) in verts:
            vx = float(p[0]); ylo = min(p[1], q[1]); yhi = max(p[1], q[1])
            if abs(vx - xe) > UPSLOPE_BEAM_SNAP or not (ax + 1.0 < vx < bx - 1.0):
                continue
            if ylo <= y + 1.0 and yhi >= y + 10.0:
                return True
        return False
""")

P(u"E 보 찾기 옆면 필수", u"""        if y >= min(ytop(x0), ytop(x1)) - 1.0:
            continue                         # 슬래브 상단보다 위
""", u"""        if y >= min(ytop(x0), ytop(x1)) - 1.0:
            continue                         # 슬래브 상단보다 위
        if need_sides and not (_side_at(x0, y) and _side_at(x1, y)):
            continue                         # 평탄부 슬래브 하단 / 형틀선 (패치 75)
""")

P(u"F 상부읽기 저장", u"""        def _make_read_upslope(_uv, _dropv, _dirv, _lsv, _t1_slab, _t1_h, _hasv,
                               _tv=None):
            def on_click():
                info = read_upslope_from_cad()
                if info is None:
                    return
""", u"""        def _make_read_upslope(_uv, _dropv, _dirv, _lsv, _t1_slab, _t1_h, _hasv,
                               _tv=None, _idx=None):
            def on_click():
                info = read_upslope_from_cad()
                if info is None:
                    return
                if _idx is not None:              # 꺾인 선 (직선이면 None) (패치 75)
                    UPSLOPE_PROFS[_idx] = info.get("prof")
""")
P(u"G 상부읽기 단면 번호", u"has_v, _sb_tabvars),", u"has_v, _sb_tabvars, _idx=i),")

P(u"H db 꺾인 선", u"""                "upslope_high":(upslope_vars[i]["dir"].get().strip().upper() or "R"),
""", u"""                "upslope_high":(upslope_vars[i]["dir"].get().strip().upper() or "R"),
                "upslope_prof":UPSLOPE_PROFS.get(i),
""")

P(u"I B-B 층고(엑셀)", u"""        targets = {}
        for c in aa_coords:
            targets[float(c)] = upslope_h_at(h, drop, high, ls, float(c)) - _form_v
""", u"""        targets = {}
        for c in aa_coords:
            targets[float(c)] = upslope_h_at(h, drop, high, ls, float(c)) - _form_v
        _pf75 = upslope_prof_use(db.get("upslope_prof"), ls, h)
        if _pf75:
            targets = upslope_prof_targets(_pf75, list(targets.keys()), st)
""")

P(u"J 보 배치 보 상단", u"""    _cos = upslope_cos(drop, total)
    _form_v = (st + UPSLOPE_FORM_H) / _cos
    beam_top = upslope_h_at(h, drop, high, total, ls + bw / 2.0)
""", u"""    _cos = upslope_cos(drop, total)
    _form_v = (st + UPSLOPE_FORM_H) / _cos
    beam_top = upslope_h_at(h, drop, high, total, ls + bw / 2.0)
    _pf75 = upslope_prof_use(db.get("upslope_prof"), total, h)     # 꺾인 선 (패치 75)
    if _pf75:
        beam_top = upslope_prof_y(_pf75, ls + bw / 2.0)
""")
P(u"K 보 배치 슬래브 목표", u"""        targets[x] = upslope_h_at(h, drop, high, total, x) - _form_v
        group[x] = "slab"
""", u"""        targets[x] = upslope_h_at(h, drop, high, total, x) - _form_v
        group[x] = "slab"
    if _pf75:
        targets.update(upslope_prof_targets(
            _pf75, [x for x in targets if group[x] == "slab"], st))
""")
P(u"L 보 배치 반환", u"""            "uhead_map": dict((x, ("_uhb" if group[x] == "beam" else "_uha"))
                              for x in x_ord)}
""", u"""            "uhead_map": dict((x, ("_uhb" if group[x] == "beam" else "_uha"))
                              for x in x_ord),
            "prof": _pf75}
""")
P(u"M 보 도면 외곽", u"""    draw_upslope_beam_outline(ms, outline_ox, oy, total, L["h"], L["drop"], L["high"],
                              L["st"], L["ls"], L["bw"], L["bh"])
""", u"""    if L.get("prof"):
        draw_upslope_prof_outline(ms, outline_ox, oy, L["prof"], L["st"],
                                  beam=(L["ls"], L["bw"], L["bh"]))
    else:
        draw_upslope_beam_outline(ms, outline_ox, oy, total, L["h"], L["drop"], L["high"],
                                  L["st"], L["ls"], L["bw"], L["bh"])
""")
P(u"N 도면 목표", u"""    targets = {}
    for c in aa_coords:
        targets[float(c)] = upslope_h_at(h, drop, high, ls, float(c)) - _form_v
""", u"""    targets = {}
    for c in aa_coords:
        targets[float(c)] = upslope_h_at(h, drop, high, ls, float(c)) - _form_v
    _pf75 = upslope_prof_use(db.get("upslope_prof"), ls, h)        # 꺾인 선 (패치 75)
    if _pf75:
        targets = upslope_prof_targets(_pf75, list(targets.keys()), st)
""")
P(u"O 도면 외곽", u"""    draw_upslope_outline(ms, sec_ox_aa, oy, ls, h, drop, high, st,
                         with_joist=True)
""", u"""    if _pf75:
        draw_upslope_prof_outline(ms, sec_ox_aa, oy, _pf75, st)
    else:
        draw_upslope_outline(ms, sec_ox_aa, oy, ls, h, drop, high, st,
                             with_joist=True)
""")

OUTLINE = u'''def draw_upslope_prof_outline(ms, ox, oy, prof, slab_t, beam=None, with_joist=True):
    """
    상부경사 꺾인 선 A-A 외곽선 (패치 75). draw_upslope_outline / draw_upslope_beam_outline
    과 같은 선을 구간마다 꺾어 그린다. 슬래브 하단 / 형틀선(12/62/187)은 직교 옵셋선.
    beam = (보 왼쪽 X, 보폭, 보춤) 또는 None. 보: 옆면 연직, 하단 수평.
    """
    import math
    ox = float(ox); oy = float(oy); slab_t = float(slab_t)
    L = float(prof[-1][0])
    draw_line(ms, ox, oy, ox + L, oy)                              # 바닥
    draw_line(ms, ox, oy, ox, oy + prof[0][1])                     # 좌측
    draw_line(ms, ox + L, oy, ox + L, oy + prof[-1][1])            # 우측
    for k in range(len(prof) - 1):                                 # 슬래브 상단
        draw_line(ms, ox + prof[k][0], oy + prof[k][1],
                  ox + prof[k + 1][0], oy + prof[k + 1][1])

    def _off_lines(off, a, b):
        for (p, q) in upslope_prof_clip(off, a, b):
            draw_line(ms, ox + p[0], oy + p[1], ox + q[0], oy + q[1])

    if beam is None:
        rng_s = [(0.0, L)]; rng_f = [(0.0, L)]
    else:
        bx0 = float(beam[0]); bx1 = bx0 + float(beam[1])
        rng_s = [r for r in ((0.0, bx0), (bx1, L)) if r[1] - r[0] > 1e-6]
        rng_f = [r for r in ((0.0, bx0 - 63.5), (bx1 + 63.5, L)) if r[1] - r[0] > 1e-6]
    bot = upslope_prof_offset(prof, slab_t)
    for a, b in rng_s:                                             # 슬래브 하단
        _off_lines(bot, a, b)
    if beam is not None:
        yb = upslope_prof_y(prof, (bx0 + bx1) / 2.0) - float(beam[2])
        ytl = upslope_prof_y(bot, bx0); ytr = upslope_prof_y(bot, bx1)
        draw_line(ms, ox + bx0, oy + ytl, ox + bx0, oy + yb)
        draw_line(ms, ox + bx0, oy + yb, ox + bx1, oy + yb)
        draw_line(ms, ox + bx1, oy + yb, ox + bx1, oy + ytr)
        if BEAM_FORM_DETAIL:
            draw_beam_form_detail(ms, ox + bx0, ox + bx1, oy + yb, oy + ytl, oy + ytr)
    for d in (slab_t + 12, slab_t + 62, slab_t + 187):            # 형틀선
        _off = upslope_prof_offset(prof, d)
        for a, b in rng_f:
            _off_lines(_off, a, b)
    if not with_joist:
        return
    # 장선 - 구간(꺾인 마디)마다 가운데부터 경사면 SLAB_JOIST_SP 간격, 그 기울기로 회전
    js = upslope_prof_offset(prof, slab_t + 62)
    for a, b in rng_f:
        for (p, q) in upslope_prof_clip(js, a, b):
            dx = q[0] - p[0]; dy = q[1] - p[1]
            sl = (dx * dx + dy * dy) ** 0.5
            if sl < 1e-6:
                continue
            ang = math.atan2(dy, dx)
            step = SLAB_JOIST_SP * dx / sl
            cx = (p[0] + q[0]) / 2.0
            pos = [cx]
            t = cx + step
            while t <= q[0]:
                pos.append(t); t += step
            t = cx - step
            while t >= p[0]:
                pos.append(t); t -= step
            for px in pos:
                insert_block(ms, "js50", ox + px, oy + p[1] + dy * (px - p[0]) / dx,
                             rotation=ang)


def draw_upslope_beam_outline(ms, ox, oy, length, h_high, drop, high, slab_t,
'''
P(u"P 꺾인 선 도면 함수", u"""def draw_upslope_beam_outline(ms, ox, oy, length, h_high, drop, high, slab_t,
""", OUTLINE)

P(u"Q 상태색 상부경사+보", u"""                        "upslope_high": (_up["dir"].get().strip().upper() or "R"),
""", u"""                        "upslope_high": (_up["dir"].get().strip().upper() or "R"),
                        "upslope_prof": UPSLOPE_PROFS.get(i),
""")
P(u"R 상태색 상부경사", u"""                    _tg[float(_c)] = upslope_h_at(h, _drop, _hi2, ls,
                                                  float(_c)) - _fv
""", u"""                    _tg[float(_c)] = upslope_h_at(h, _drop, _hi2, ls,
                                                  float(_c)) - _fv
                _pf75 = upslope_prof_use(UPSLOPE_PROFS.get(i), ls, h)   # 패치 75
                if _pf75:
                    _tg = upslope_prof_targets(_pf75, list(_tg.keys()), st)
""")
P(u"S 미리보기 상부경사", u"""                    _tg_u[float(_c)] = upslope_h_at(
                        h, _drop, _high, ls, float(_c)) - _formv
""", u"""                    _tg_u[float(_c)] = upslope_h_at(
                        h, _drop, _high, ls, float(_c)) - _formv
                _pf75 = upslope_prof_use(UPSLOPE_PROFS.get(i), ls, h)   # 패치 75
                if _pf75:
                    _tg_u = upslope_prof_targets(_pf75, list(_tg_u.keys()), st)
""")


# 사용자 예시 (끝점 14개, 원점 이동) - 평탄 2951 + 4.9도 1521 + 9.6도 7957, 보 500 x 600
_EX_P = {1: (2938.618, 5900.0), 2: (0.0, 5900.0), 3: (4434.855, 5772.82), 4: (12430.0, 4426.61),
         5: (4235.0, 5789.807), 6: (3735.0, 5832.307), 7: (3735.0, 5512.139), 8: (4235.0, 5512.139),
         9: (0.0, 6200.0), 10: (0.0, 0.0), 11: (2951.345, 6200.0), 12: (4472.529, 6070.699),
         13: (12430.0, 4730.833), 14: (12430.0, 0.0)}
_EX_E = [(10, 14), (9, 10), (13, 14), (9, 11), (11, 12), (12, 13), (2, 1), (1, 6), (6, 7),
         (7, 8), (8, 5), (5, 3), (3, 4)]


def read_src(path):
    for enc in ENCODINGS:
        try:
            with open(path, "r", encoding=enc) as f:
                return f.read(), enc
        except UnicodeDecodeError:
            continue
    raise IOError(u"인코딩을 판별하지 못했습니다: {0}".format(path))


def _read_ns(src):
    """소스에서 상부경사 읽기 함수만 떼어 실행 (GUI / COM 없이)."""
    tree = ast.parse(src)
    body = []
    for n in tree.body:
        if isinstance(n, ast.FunctionDef) and (n.name.startswith("upslope_")
                                               or n.name == "build_upslope_info"):
            body.append(n)
        elif isinstance(n, ast.Assign) and any(
                isinstance(t, ast.Name) and t.id.lstrip("_").startswith("UPSLOPE")
                for t in n.targets):
            body.append(n)
    mod = ast.Module(body=body)
    if sys.version_info >= (3, 8):
        mod.type_ignores = []
    ns = {}
    exec(compile(mod, "upslope", "exec"), ns)
    return ns


def selftest(src=None):
    print(u"[자체테스트]")
    ok = True
    for name, old, new in PATCHES:
        if not old or old == new:
            print(u"   X  {0}: 빈 / 같은 조각".format(name)); ok = False
    if not ok:
        print(u"\n   => 실패"); return False
    print(u"   O  조각 {0}개".format(len(PATCHES)))
    if src is None:
        print(u"   (대상 파일 없음 - 동작 시험 생략)")
        print(u"\n   => 통과"); return True
    out = src
    for name, old, new in PATCHES:
        if out.count(old) != 1:
            print(u"   X  '{0}' 앵커 {1}번".format(name, out.count(old)))
            print(u"\n   => 실패"); return False
        out = out.replace(old, new, 1)
    try:
        compile(out, TARGET, "exec")
        print(u"   O  치환 결과 문법")
    except SyntaxError as e:
        print(u"   X  문법: {0}".format(e)); print(u"\n   => 실패"); return False
    try:
        a = _read_ns(src); b = _read_ns(out)
        lines = [(_EX_P[p], _EX_P[q]) for p, q in _EX_E]
        i = b["build_upslope_info"](lines)
        good = ("error" not in i and abs(i["ls"] - 12430) < 1 and abs(i["h"] - 6200) < 1
                and abs(i["st"] - 300) < 1 and i.get("has_beam")
                and abs(i["ls_l"] - 3735) < 1 and abs(i["beam_w"] - 500) < 1
                and abs(i["beam_h"] - 600) < 1 and len(i.get("prof") or []) == 4)
        print(u"   {0}  예시 읽기: 꺾인 선 {1}점 / 구간폭 {2:.0f} / 두께 {3:.0f} / 보 LS {4:.0f} 폭 {5:.0f} 춤 {6:.0f}".format(
            u"O" if good else u"X", len(i.get("prof") or []), i.get("ls", 0), i.get("st") or 0,
            i.get("ls_l", 0), i.get("beam_w", 0), i.get("beam_h", 0)))
        ok = ok and good
        bot = b["upslope_prof_offset"](i["prof"], 300.0)
        good = (abs(bot[1][0] - 2938.6) < 1 and abs(bot[1][1] - 5900) < 1
                and abs(bot[2][0] - 4434.9) < 1 and abs(bot[2][1] - 5772.8) < 1)
        print(u"   {0}  슬래브 하단 꺾임점 = 도면 끝점 E1 / E3 ({1:.1f},{2:.1f}) ({3:.1f},{4:.1f})".format(
            u"O" if good else u"X", bot[1][0], bot[1][1], bot[2][0], bot[2][1]))
        ok = ok and good
        same = True
        for W, H, dr, hi in ((6000, 5000, 600, True), (8000, 6200, 1500, False)):
            def yt(x):
                return (H - dr + dr * x / W) if hi else (H - dr * x / W)
            ln = [((0, 0), (W, 0)), ((0, 0), (0, yt(0))), ((W, 0), (W, yt(W))),
                  ((0, yt(0)), (W, yt(W))), ((0, yt(0) - 200), (W, yt(W) - 200))]
            if a["build_upslope_info"](ln) != b["build_upslope_info"](ln):
                same = False
        print(u"   {0}  경사 직선 1개 읽기 불변".format(u"O" if same else u"X"))
        ok = ok and same
        cut = b["upslope_prof_use"](i["prof"], 12000, 6200)
        print(u"   {0}  구간폭이 다르면 직선 계산으로".format(u"O" if cut is None else u"X"))
        ok = ok and cut is None
    except Exception as e:
        print(u"   X  동작 시험 오류: {0}".format(e)); ok = False
    print(u"\n   => {0}".format(u"통과" if ok else u"실패"))
    return ok


def main():
    if not os.path.exists(TARGET):
        print(u"[중단] {0} 을 찾을 수 없습니다.".format(TARGET))
        return 1
    src, enc = read_src(TARGET)
    if GUARD in src:
        print(u"[대상] {0} ({1}, {2:,} chars)".format(TARGET, enc, len(src)))
        print(u"[건너뜀] 이미 적용되어 있습니다.")
        return 0
    if NEED not in src:
        print(u"[중단] apply_one_side_slab_count.py (패치 74) 까지 먼저 적용하세요.")
        return 1
    if not selftest(src):
        print(u"\n[중단] 자체테스트 실패 - 파일을 건드리지 않았습니다.")
        return 1
    print("")
    print(u"[대상] {0} ({1}, {2:,} chars)".format(TARGET, enc, len(src)))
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
    print(u"[완료] 꺾인 선 상부경사: [상부읽기] 또는 [단면읽기] 로 다시 읽은 뒤 실행하세요.")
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
