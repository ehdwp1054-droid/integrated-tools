# -*- coding: utf-8 -*-
"""
fix_plan_read_panels.py
[수정] [평면읽기] 가 보로 둘러싸인 평면에서 YS 를 바깥 크기로 읽던 문제

대상 : integrated.py (같은 폴더)
선행 : fix_section_read_lines.py 까지 적용본

[증상]
  [평면읽기] 는 선택한 선 전체의 Y 폭을 YS 로 쓴다. 평면에 보(테두리 보)가
  같이 그려져 있으면 보 폭까지 YS 에 들어간다.
    예) 바깥 14800 x 3789.63, 위/아래 보 500, 슬래브 칸 Y 500~3289.63
        지금: YS 3789.63  /  맞는 값: 2789.63

[고치는 것]
  평면 선으로 닫힌 칸을 찾는다 (선 사이 격자를 칸으로 나눠, 선으로 막히지 않은 칸끼리 묶음).
    - 슬래브 칸 = 직사각형으로 닫힌 칸 중 가로 / 세로가 모두 PLAN_PANEL_MIN(1500) 초과
                  (보 띠 / 보가 만나는 모서리는 좁거나 직사각형이 아니라 빠진다.
                   칸 안에 기둥 같은 사각형이 있어도 칸으로 본다)
    - YS = 슬래브 칸의 Y 길이. 칸마다 다르면 짧은 쪽으로 통일하고 경고
      (보 기준 좌우 칸 길이가 다른 평면 등)
    - X 방향(LS / 보폭 / RS)은 보지 않는다 ([단면읽기] 담당)
  안쪽 칸이 없으면(외곽만 그린 평면 등) 지금처럼 전체 Y 폭.
  결과 창에 몇 개 칸을 찾았는지, 바깥 폭과 얼마나 다른지 적는다.

안전 : 자체테스트 -> 앵커 전수 확인(각 1곳) -> 자동 백업 -> 치환 ->
       py_compile -> 실패 시 원복
사용 : python fix_plan_read_panels.py   (또는 더블클릭)
"""
import os
import sys
import shutil
import datetime
import py_compile

TARGET = "integrated.py"
GUARD = "def build_plan_panels("
NEED = "def build_section_geometry_lines("
ENCODINGS = ("utf-8", "cp949")

A_OLD = u'''def read_plan_ys_from_cad(ls_hint=None, tol=1.0):
'''
A_NEW = r'''PLAN_PANEL_MIN = 1500.0     # 슬래브 칸으로 볼 최소 가로/세로 (이하면 보 띠로 본다)
PLAN_READ_LAST_NOTE = u""   # 마지막 [평면읽기] 판정 안내 (결과 창용)


def build_plan_panels(line_pairs, tol=1.0):
    """
    평면 선(수평 / 수직)으로 닫힌 칸을 찾는다.
    반환: {"panels": [(x0, x1, y0, y1), ...] (X 순), "w_x", "w_y"} / 선이 없으면 None
    """
    H = []; V = []
    for (x1, y1), (x2, y2) in (line_pairs or []):
        if abs(y2 - y1) <= tol and abs(x2 - x1) > tol:
            H.append((min(x1, x2), max(x1, x2), (y1 + y2) / 2.0))
        elif abs(x2 - x1) <= tol and abs(y2 - y1) > tol:
            V.append((min(y1, y2), max(y1, y2), (x1 + x2) / 2.0))
    if not H and not V:
        return None

    def uniq(vals):
        out = []
        for v in sorted(vals):
            if not out or v - out[-1] > tol:
                out.append(v)
        return out
    xs = uniq([s[0] for s in H] + [s[1] for s in H] + [s[2] for s in V])
    ys = uniq([s[2] for s in H] + [s[0] for s in V] + [s[1] for s in V])
    if len(xs) < 2 or len(ys) < 2:
        return None
    nx = len(xs) - 1; ny = len(ys) - 1

    def vwall(i, j):    # x = xs[i], y 구간 j
        x = xs[i]; a = ys[j]; b = ys[j + 1]
        return any(abs(s[2] - x) <= tol and s[0] <= a + tol and s[1] >= b - tol for s in V)

    def hwall(i, j):    # y = ys[j], x 구간 i
        y = ys[j]; a = xs[i]; b = xs[i + 1]
        return any(abs(s[2] - y) <= tol and s[0] <= a + tol and s[1] >= b - tol for s in H)

    seen = {}
    comps = []
    for i0 in range(nx):
        for j0 in range(ny):
            if (i0, j0) in seen:
                continue
            cid = len(comps); stack = [(i0, j0)]; seen[(i0, j0)] = cid; cells = []
            while stack:
                i, j = stack.pop(); cells.append((i, j))
                for di, dj, wall in ((1, 0, lambda: vwall(i + 1, j)),
                                     (-1, 0, lambda: vwall(i, j)),
                                     (0, 1, lambda: hwall(i, j + 1)),
                                     (0, -1, lambda: hwall(i, j))):
                    ni, nj = i + di, j + dj
                    if 0 <= ni < nx and 0 <= nj < ny and (ni, nj) not in seen and not wall():
                        seen[(ni, nj)] = cid; stack.append((ni, nj))
            comps.append(cells)

    box = []
    for cells in comps:
        box.append((min(c[0] for c in cells), max(c[0] for c in cells),
                    min(c[1] for c in cells), max(c[1] for c in cells)))
    panels = []
    for cid, cells in enumerate(comps):
        i_lo, i_hi, j_lo, j_hi = box[cid]
        if len(cells) != (i_hi - i_lo + 1) * (j_hi - j_lo + 1):
            # 빈 칸이 칸 안에 완전히 갇힌 작은 영역(기둥 등, 1500 이하)이면 직사각형으로 본다
            _cs = set(cells); _okr = True
            for i in range(i_lo, i_hi + 1):
                for j in range(j_lo, j_hi + 1):
                    if (i, j) in _cs:
                        continue
                    b = box[seen[(i, j)]]
                    _small = ((xs[b[1] + 1] - xs[b[0]]) <= PLAN_PANEL_MIN and
                              (ys[b[3] + 1] - ys[b[2]]) <= PLAN_PANEL_MIN)
                    if not (_small and b[0] > i_lo and b[1] < i_hi
                            and b[2] > j_lo and b[3] < j_hi):
                        _okr = False
                        break
                if not _okr:
                    break
            if not _okr:
                continue                            # 직사각형 아님 (보 띠가 이어진 영역)
        x0 = xs[i_lo]; x1 = xs[i_hi + 1]; y0 = ys[j_lo]; y1 = ys[j_hi + 1]
        if (x1 - x0) <= PLAN_PANEL_MIN or (y1 - y0) <= PLAN_PANEL_MIN:
            continue                                # 보 띠 / 모서리
        panels.append((x0, x1, y0, y1))
    panels.sort()
    return {"panels": panels, "w_x": xs[-1] - xs[0], "w_y": ys[-1] - ys[0]}


def plan_ys_from_panels(info, tol=1.0):
    """build_plan_panels 결과 -> (ys, 안내문, 경고문). 칸이 없으면 (전체 Y 폭, 안내, None)."""
    w_y = info["w_y"]
    P = info["panels"]
    if not P or (len(P) == 1 and abs((P[0][3] - P[0][2]) - w_y) <= tol
                 and abs((P[0][1] - P[0][0]) - info["w_x"]) <= tol):
        return w_y, u"", None                       # 외곽만 있는 평면: 지금과 같음
    hs = [p[3] - p[2] for p in P]
    ys = min(hs)
    note = u"슬래브 칸 {0}개 인식 - 바깥 Y 폭 {1:.0f} 에서 {2:.0f} 뺌 (보)".format(
        len(P), w_y, w_y - ys)
    warn = None
    if max(hs) - ys > tol:
        warn = (u"슬래브 칸마다 Y 길이가 다릅니다:\n" +
                u"\n".join(u"  칸 {0}: X {1:.0f}~{2:.0f}  Y 길이 {3:.2f}".format(
                    k + 1, p[0] - P[0][0], p[1] - P[0][0], p[3] - p[2])
                    for k, p in enumerate(P)) +
                u"\n\n짧은 쪽 YS {0:.2f} 로 통일합니다.\n"
                u"긴 칸은 동바리가 {1:.0f} 만큼 덜 들어가니 도면에서 확인하세요.".format(
                    ys, max(hs) - ys))
    return ys, note, warn


def read_plan_ys_from_cad(ls_hint=None, tol=1.0):
'''

B_OLD = u'''    ys_val = w_y
    try:
        dlog("PLAN_READ", w_x=w_x, w_y=w_y, ys=ys_val)
    except Exception:
        pass
    return ys_val
'''
B_NEW = u'''    ys_val = w_y
    # 보로 둘러싸인 평면: 닫힌 슬래브 칸의 Y 길이 (칸마다 다르면 짧은 쪽 + 경고)
    global PLAN_READ_LAST_NOTE
    PLAN_READ_LAST_NOTE = u""
    try:
        _pi = build_plan_panels(line_pairs, tol=tol)
        if _pi is not None:
            ys_val, PLAN_READ_LAST_NOTE, _pw = plan_ys_from_panels(_pi, tol=tol)
            if _pw:
                messagebox.showwarning(u"평면읽기 - 칸 길이 다름", _pw)
    except Exception as _e:
        print(u"[평면읽기] 칸 인식 실패 - 전체 Y 폭 사용: {0}".format(_e))
        ys_val = w_y
    try:
        dlog("PLAN_READ", w_x=w_x, w_y=w_y, ys=ys_val, note=PLAN_READ_LAST_NOTE)
    except Exception:
        pass
    return ys_val
'''

C_OLD = u'''                _ys.set("{0:.0f}".format(val))
                messagebox.showinfo(u"평면읽기 완료", u"YS {0:.0f}".format(val))
'''
C_NEW = u'''                _ys.set("{0:.0f}".format(val))
                _pn = PLAN_READ_LAST_NOTE
                messagebox.showinfo(u"평면읽기 완료", u"YS {0:.0f}{1}".format(
                    val, (u"\\n\\n" + _pn) if _pn else u""))
'''

PATCHES = [
    (u"A 칸 인식 함수", A_OLD, A_NEW),
    (u"B 평면읽기가 칸 Y 길이 사용", B_OLD, B_NEW),
    (u"C 결과 창 안내", C_OLD, C_NEW),
]


def _rect(x0, y0, x1, y1):
    return [((x0, y0), (x1, y0)), ((x1, y0), (x1, y1)), ((x1, y1), (x0, y1)), ((x0, y1), (x0, y0))]


def selftest():
    print(u"[자체테스트]")
    ok = True
    ns = {"print": print}
    exec(compile(A_NEW.split(u"def read_plan_ys_from_cad(")[0], "<A>", "exec"), ns)
    bp = ns["build_plan_panels"]; py = ns["plan_ys_from_panels"]

    def chk(name, lines, want_ys, want_warn):
        ys, note, warn = py(bp(lines))
        good = abs(ys - want_ys) < 0.01 and bool(warn) == want_warn
        print(u"   {0}  {1}: YS {2:.2f}{3}".format(u"O" if good else u"X", name, ys,
                                                    u" (경고)" if warn else u""))
        return good

    # 평면 1 (2026-11-24): 바깥 + 안쪽 칸 2개
    p1 = _rect(0, 0, 14800, 3789.63) + _rect(700, 500, 6910, 3289.63) + \
        _rect(7610, 500, 14100, 3289.63)
    ok &= chk(u"평면 1 (보로 둘러싼 칸 2개)", p1, 2789.63, False)
    # 평면 2: 왼쪽 칸은 위가 바깥선, 오른쪽 칸은 닫힌 사각형
    p2 = _rect(0, 0, 10970, 4033.33) + [((500, 500), (500, 4033.33)),
                                        ((3070, 500), (3070, 4033.33)),
                                        ((500, 500), (3070, 500))] + \
        _rect(3770, 500, 10270, 3533.33)
    ok &= chk(u"평면 2 (좌 3533.33 / 우 3033.33)", p2, 3033.33, True)
    ok &= chk(u"외곽만 그린 평면", _rect(0, 0, 7000, 3300), 3300.0, False)
    ok &= chk(u"보 없이 칸 1개 (안쪽 사각형)", _rect(0, 0, 7000, 3800) + _rect(250, 250, 6750, 3550),
              3300.0, False)
    col = p1 + _rect(3000, 1500, 3500, 2000) + _rect(0, 0, 700, 500) + _rect(6910, 0, 7610, 500)
    ok &= chk(u"평면 1 + 칸 안 기둥 / 보 교차부 기둥", col, 2789.63, False)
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
        print(u"[중단] fix_section_read_lines.py 까지 먼저 적용하세요.")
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
    print(u"[완료] [평면읽기] 가 보로 둘러싸인 슬래브 칸의 Y 길이를 YS 로 읽습니다.")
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
