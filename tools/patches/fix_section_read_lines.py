# -*- coding: utf-8 -*-
"""
fix_section_read_lines.py
[수정] [단면읽기] 가 선이 복잡한 단면(끝 보 / 기초선 등)에서 구간을 잘못 읽던 문제

대상 : integrated.py (같은 폴더)
선행 : apply_upslope_beam_3_excel.py 까지 적용본

[증상]
  [단면읽기] 는 선 끝점의 X 를 정렬해 '첫 간격 = LS, 둘째 = 보폭, 셋째 = RS',
  Y 는 '맨 위 ~ 맨 아래 = 층고' 로 센다. 그래서
    - 양 끝에 보가 있으면 끝 보 폭이 LS 로, 슬래브 구간이 보폭으로 읽힌다
    - 바닥 아래에 기초 / 하부 슬래브 선이 더 있으면 층고가 그만큼 커진다
  예) 끝 보 800 + 슬래브 7850 + 중간 보 700 + 슬래브 8450 + 끝 보 800, 바닥 1800 위
      지금: LS 800 / 보폭 7850 / RS 700 / 층고 8300
      맞는 값: LS 7850 / 보폭 700 / RS 8450 / 층고 6500

[고치는 것] 선마다 역할을 본다 (수평선 기준)
  - 슬래브 상단 = 가장 위의 수평선, 슬래브 하단 = 그 바로 아래 수평선(조각 여러 개 가능)
  - 바닥 = 슬래브 하단 / 보 하단보다 500 이상 아래에 있고 거의 전체 길이(80% 이상)인
           수평선 (형틀선을 같이 선택해도 바닥으로 안 잡힌다).
           여러 개면 가장 위의 것 (동바리가 서는 면 - 아래 선은 기초 / 하부 슬래브)
  - 보 하단 = 슬래브 하단과 바닥 사이의 짧은 수평선 (같은 X 범위면 가장 위의 것)
  - 동바리 구간 = 슬래브 하단 조각이 있는 범위. 끝에 걸친 보(끝 보)는 구간 밖
                  -> 끝 보 안쪽 면부터
  - 구간 안의 보 0개: 슬래브만 / 1개: LS · 보 · RS / 2개 이상: 멈추고 알림 (보 1개 모델)
  - 무엇을 바닥으로 봤는지, 뺀 선(아래 바닥선 / 끝 보)을 결과 창에 적는다
  새 판정이 성립하지 않으면(바닥 수평선 없음 = 경사 바닥 등) 지금 방식 그대로.
  하부 경사 꺾임점을 넘겨받는 경우([하부읽기] 후)도 지금 방식 그대로.

안전 : 자체테스트 -> 앵커 전수 확인(각 1곳) -> 자동 백업 -> 치환 ->
       py_compile -> 실패 시 원복
사용 : python fix_section_read_lines.py   (또는 더블클릭)
"""
import os
import sys
import shutil
import datetime
import py_compile

TARGET = "integrated.py"
GUARD = "def build_section_geometry_lines("
NEED = "def upslope_beam_status("
ENCODINGS = ("utf-8", "cp949")

A_OLD = u'''def build_section_geometry(line_pairs, tol=1.0, exclude_xs=None):
'''
A_NEW = r'''SECTION_FULL_RATIO = 0.8     # 바닥 후보: 슬래브 상단선 길이의 이 비율 이상인 수평선
SECTION_ST_MAX     = 1500.0  # 슬래브 두께로 볼 수 있는 최대값 (넘으면 새 판정 포기)
SECTION_FLOOR_GAP  = 500.0   # 바닥은 슬래브/보 하단보다 이만큼 이상 아래 (형틀선 제외)


def build_section_geometry_lines(line_pairs, tol=1.0):
    """
    선 역할로 단면을 읽는다 (수평선 기준). 반환:
      None              - 이 방식으로 판정 불가 (호출 쪽이 예전 방식으로)
      {"error": 사유}   - 판정은 됐지만 지원하지 않는 단면 (구간 안 보 2개 이상 등)
      build_section_geometry 와 같은 키 + "note"(결과 창 안내)
    """
    H = []
    for (x1, y1), (x2, y2) in (line_pairs or []):
        if abs(y2 - y1) <= tol and abs(x2 - x1) > tol:
            H.append((min(x1, x2), max(x1, x2), (y1 + y2) / 2.0))
    if len(H) < 3:
        return None

    # 같은 높이에서 이어지거나 겹치는 수평선은 합친다
    H.sort(key=lambda s: (round(s[2] / tol), s[0]))
    M = []
    for s in H:
        if M and abs(M[-1][2] - s[2]) <= tol and s[0] <= M[-1][1] + tol:
            M[-1] = (M[-1][0], max(M[-1][1], s[1]), M[-1][2])
        else:
            M.append(s)
    levels = []
    for s in sorted(M, key=lambda s: -s[2]):
        if not levels or levels[-1] - s[2] > tol:
            levels.append(s[2])
    if len(levels) < 3:
        return None

    def at(y):
        return [s for s in M if abs(s[2] - y) <= tol]

    top_y = levels[0]
    top = at(top_y)
    tx0 = min(s[0] for s in top); tx1 = max(s[1] for s in top)
    span = tx1 - tx0
    all_x0 = min(s[0] for s in M); all_x1 = max(s[1] for s in M)
    if span < SECTION_FULL_RATIO * (all_x1 - all_x0):
        return None                      # 맨 위 수평선이 슬래브 상단이 아님(경사 상단 등)
    sb_y = levels[1]
    st = top_y - sb_y
    if st <= tol or st > SECTION_ST_MAX:
        return None
    sb = at(sb_y)

    below = [s for s in M if s[2] < sb_y - tol]
    full = [s for s in below if (s[1] - s[0]) >= SECTION_FULL_RATIO * span]
    short = [s for s in below if (s[1] - s[0]) < SECTION_FULL_RATIO * span]
    if not full:
        return None                      # 수평 바닥선 없음 (경사 바닥 등)
    _bmin = min([s[2] for s in short] + [sb_y])
    floor_c = [s for s in full if s[2] < _bmin - SECTION_FLOOR_GAP]
    if not floor_c:
        return None
    floor = max(floor_c, key=lambda s: s[2])
    floor_y = floor[2]
    other_floor = sorted(set(round(s[2] - floor_y) for s in floor_c
                             if abs(s[2] - floor_y) > tol))

    # 보 하단: 바닥 위 짧은 수평선, 같은 X 범위면 가장 위의 것 (아래는 형틀선)
    beams = []
    for s in sorted([s for s in short if s[2] > floor_y + tol], key=lambda s: -s[2]):
        if any(s[0] < b[1] - tol and s[1] > b[0] + tol for b in beams):
            continue
        beams.append(s)

    lo = min(s[0] for s in sb); hi = max(s[1] for s in sb)
    edge = []
    changed = True
    while changed:
        changed = False
        for b in beams:
            if b in edge:
                continue
            if b[1] <= lo + tol or b[0] >= hi - tol:
                edge.append(b); changed = True            # 구간 밖
            elif b[0] <= lo + tol:
                lo = b[1]; edge.append(b); changed = True  # 왼쪽 끝 보
            elif b[1] >= hi - tol:
                hi = b[0]; edge.append(b); changed = True  # 오른쪽 끝 보
    inner = sorted([b for b in beams if b not in edge], key=lambda b: b[0])
    if hi - lo <= tol:
        return None

    note = [u"바닥: 슬래브 상단에서 {0:.0f} 아래 선".format(top_y - floor_y)]
    if other_floor:
        note.append(u"그 아래 선 {0}개는 기초/하부로 보고 제외".format(len(other_floor)))
    if edge:
        note.append(u"끝 보 {0}개는 구간 밖 (보 안쪽 면부터)".format(len(edge)))
    if len(inner) >= 2:
        return {"error": u"동바리 구간({0:.0f}) 안에 보가 {1}개 있습니다 "
                         u"(X {2}).\n지금은 보 1개 단면만 지원합니다.".format(
                             hi - lo, len(inner),
                             u", ".join(u"{0:.0f}~{1:.0f}".format(b[0] - lo, b[1] - lo)
                                        for b in inner))}
    h = top_y - floor_y
    ys = [floor_y] + sorted(set([b[2] for b in inner])) + [sb_y, top_y]
    if inner:
        b = inner[0]
        ls = b[0] - lo; bw = b[1] - b[0]; rs = hi - b[1]
        bh = top_y - b[2]
        xs = [lo, b[0], b[1], hi]
        return {"has_beam": True, "ls": ls, "rs": rs, "beam_w": bw, "beam_h": bh,
                "h": h, "st": st, "xs": xs, "ys": ys, "n_x": 4, "n_y": len(ys),
                "note": u"\n".join(note), "by_lines": True}
    return {"has_beam": False, "ls": hi - lo, "rs": 0.0, "beam_w": 0.0, "beam_h": 0.0,
            "h": h, "st": st, "xs": [lo, hi], "ys": ys, "n_x": 2, "n_y": len(ys),
            "note": u"\n".join(note), "by_lines": True}


def build_section_geometry(line_pairs, tol=1.0, exclude_xs=None):
'''

B_OLD = u'''    pts = []
    for p1, p2 in line_pairs:
        pts.append(p1); pts.append(p2)
    if not pts:
        return None

    def uniq(vals):
'''
B_NEW = u'''    # 선 역할로 먼저 읽는다 (끝 보 / 기초선 등 복잡한 단면). 판정 불가면 예전 방식.
    # 하부 경사 꺾임점을 받은 경우(exclude_xs)는 예전 방식 그대로.
    if not exclude_xs:
        try:
            _g = build_section_geometry_lines(line_pairs, tol=tol)
        except Exception:
            _g = None
        if _g is not None:
            return _g

    pts = []
    for p1, p2 in line_pairs:
        pts.append(p1); pts.append(p2)
    if not pts:
        return None

    def uniq(vals):
'''

C_OLD = u'''    geo = build_section_geometry(line_pairs, exclude_xs=exclude_xs)
    if geo is None:
'''
C_NEW = u'''    geo = build_section_geometry(line_pairs, exclude_xs=exclude_xs)
    if geo is not None and geo.get("error"):
        messagebox.showwarning(u"단면읽기 중단", geo["error"])
        return None
    if geo is None:
'''

D_OLD = u'''                _note = u""
                if _ex:
'''
D_NEW = u'''                _note = u""
                if geo.get("note"):
                    _note = u"\\n\\n" + geo["note"]
                if _ex:
'''

PATCHES = [
    (u"A 선 역할 판정 함수", A_OLD, A_NEW),
    (u"B 단면읽기가 먼저 사용", B_OLD, B_NEW),
    (u"C 지원 안 하는 단면 알림", C_OLD, C_NEW),
    (u"D 결과 창에 판정 내용", D_OLD, D_NEW),
]


def _user_case():
    """2026-11-24 보낸 단면 (끝점 16개, 왼쪽 아래 기준)."""
    return [((0, 0), (18600, 0)), ((0, 1800), (18600, 1800)), ((0, 8300), (18600, 8300)),
            ((800, 8150), (8650, 8150)), ((9350, 8150), (17800, 8150)),
            ((0, 7700), (800, 7700)), ((8650, 7700), (9350, 7700)),
            ((17800, 7700), (18600, 7700))]


def selftest():
    print(u"[자체테스트]")
    ok = True
    ns = {}
    exec(compile(A_NEW.split(u"def build_section_geometry(")[0], "<A>", "exec"), ns)
    f = ns["build_section_geometry_lines"]

    def chk(name, lines, want):
        g = f(lines)
        if want is None:
            good = g is None
        elif want == "error":
            good = bool(g and g.get("error"))
        else:
            good = bool(g) and not g.get("error") and all(
                abs(g[k] - v) < 0.01 if isinstance(v, float) else g[k] == v
                for k, v in want.items())
        print(u"   {0}  {1}{2}".format(u"O" if good else u"X", name,
                                       u"" if good else u"  -> {0}".format(g)))
        return good

    ok &= chk(u"보낸 단면: LS 7850 / 보 700 x 600 / RS 8450 / 층고 6500",
              _user_case(), {"has_beam": True, "ls": 7850.0, "beam_w": 700.0,
                             "rs": 8450.0, "beam_h": 600.0, "h": 6500.0, "st": 150.0})
    v = [((0, 0), (0, 8300)), ((18600, 0), (18600, 8300))]
    ok &= chk(u"외곽 수직선이 있어도 같음", _user_case() + v,
              {"ls": 7850.0, "rs": 8450.0, "h": 6500.0})
    one = [l for l in _user_case() if l[0][1] != 1800]
    ok &= chk(u"바닥선 1개", one, {"h": 8300.0, "ls": 7850.0})
    simple = [((0, 0), (7000, 0)), ((0, 4000), (7000, 4000)),
              ((0, 3800), (3000, 3800)), ((3500, 3800), (7000, 3800)),
              ((3000, 3200), (3500, 3200)), ((0, 0), (0, 4000)), ((7000, 0), (7000, 4000)),
              ((3000, 3200), (3000, 3800)), ((3500, 3200), (3500, 3800))]
    ok &= chk(u"보통 보 단면", simple, {"ls": 3000.0, "beam_w": 500.0, "rs": 3500.0,
                                      "beam_h": 800.0, "h": 4000.0, "st": 200.0})
    cont = [((0, 0), (7000, 0)), ((0, 4000), (7000, 4000)), ((0, 3800), (7000, 3800)),
            ((3000, 3200), (3500, 3200))]
    ok &= chk(u"슬래브 하단선이 보를 가로질러도", cont, {"ls": 3000.0, "rs": 3500.0})
    slab = [((0, 0), (5000, 0)), ((0, 3000), (5000, 3000)), ((0, 2820), (5000, 2820))]
    ok &= chk(u"슬래브만", slab, {"has_beam": False, "ls": 5000.0, "h": 3000.0, "st": 180.0})
    two = _user_case() + [((4000, 7700), (4500, 7700))]
    ok &= chk(u"구간 안 보 2개 -> 알림", two, "error")
    slope = [((0, 0), (7000, 600)), ((0, 4000), (7000, 4000)), ((0, 3800), (7000, 3800))]
    ok &= chk(u"경사 바닥 -> 예전 방식", slope, None)
    frm = slab + [((0, 2820 - o), (5000, 2820 - o)) for o in (12, 62, 187)]
    ok &= chk(u"슬래브 아래 형틀선까지 선택해도", frm, {"h": 3000.0, "st": 180.0})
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
        print(u"[중단] apply_upslope_beam_3_excel.py 까지 먼저 적용하세요.")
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
    print(u"[완료] [단면읽기] 가 선 역할(슬래브 / 보 / 바닥 / 끝 보)로 구간을 읽습니다.")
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
