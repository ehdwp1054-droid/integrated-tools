# -*- coding: utf-8 -*-
r"""
apply_bb_floor_wt_slab.py
[B-B 바닥] 벽연결재 + 탭3 상태색 + 슬래브만 단면 지원 (패치 84)

대상 : integrated.py (같은 폴더)
선행 : apply_stair_jack_fit.py (패치 83)

[바뀌는 것]
  1) 벽연결재: B-B 바닥 MGT(generate_mgt_slope_beam) 에 벽연결재 절점 / 부재 / 구속 / 릴리즈.
     자리 / 높이는 generate_mgt_beam / generate_mgt 와 같은 규칙 (슬래브 기둥, 가장 낮은 바닥 기준 레벨,
     그 기둥에 절점이 없는 높이는 건너뜀). 풍하중 부재 범위에서 제외. 도면 표기도 MGT 와 같은 자리.
     ("아직 미지원" 안내 삭제. 예전엔 앞 단면의 벽연결재 위치가 남아 그려질 수 있었음 -> 매번 초기화)
  2) 슬래브만 단면: [B-B바닥] 을 읽으면 보 + 슬래브와 같이 A-A / 층고 = 동바리가 가장 높은 Y 줄,
     B-B = 읽은 바닥 + 위치별 하부 재분해, MGT = generate_mgt_slope_beam(slab_only). 엑셀 층고도 같은 기준.
     X 가새 규칙은 generate_mgt 와 같음 (평탄 바닥이면 예전 슬래브 MGT 와 절점 / 부재 / 구속 동일).
  3) 탭3 상태색 / 미리보기(슬래브): B-B 바닥 층고로 판정 + 위치별 잭 범위밖 / 미지지 경고.
  B-B 바닥을 읽지 않은 단면 / 다른 모드는 결과 불변.

안전 : 자체테스트 -> 앵커 전수 확인(각 1곳) -> 자동 백업 -> 치환 ->
       py_compile -> 실패 시 원복
사용 : python apply_bb_floor_wt_slab.py   (또는 더블클릭)
"""
import os
import sys
import shutil
import datetime
import py_compile
import tempfile

TARGET = "integrated.py"
GUARD = "floor_y=None, wall_tie=None, slab_only=False):"
NEED = "def stair_jack_fit("
ENCODINGS = ("utf-8", "cp949")

PATCHES = []
def P(name, a, b): PATCHES.append((name, a, b))

P(u"A: generate_mgt_slope_beam 인자 wall_tie / slab_only",
u'''                            base_total_slab, base_total_beam, load_data=None,
                            floor_y=None):''',
u'''                            base_total_slab, base_total_beam, load_data=None,
                            floor_y=None, wall_tie=None, slab_only=False):''')

P(u"B: 슬래브만 - X 가새 규칙 = generate_mgt (왼쪽부터 %4)",
u'''    def _brace_rule(xi):
        """스팬 xi 의 (side_idx, first_side). gap 구간은 (None, None)."""
''',
u'''    def _brace_rule(xi):
        """스팬 xi 의 (side_idx, first_side). gap 구간은 (None, None)."""
        if slab_only:                       # 슬래브만 (패치 84): generate_mgt 와 같은 왼쪽부터 %4
            return xi, "l"
''')

P(u"C: 벽연결재 절점 (기둥 공통 레벨, 그 기둥에 절점이 있는 높이만)",
u'''        return [out[k] for k in sorted(out)]

    # ── 부재 ──
''',
u'''        return [out[k] for k in sorted(out)]

    # ── 벽연결재 절점 (패치 84): generate_mgt_beam 과 같은 자리 / 높이 (가장 낮은 바닥 기둥의 레벨 기준) ──
    wall_tie_geom_reset()
    _wt = wall_tie_norm(wall_tie)
    _wt_items = []
    if _wt:
        _scols = [_x for _x in range(nx) if not is_beam(_x)]
        _has_l = bool(_scols) and (slab_only or nxl > 0)
        _has_r = bool(_scols) and (slab_only or (nx - 1 - beam_hi) > 0)
        _bt = base_total_slab
        _zf = [_bt - _k * 1725 for _k in range(sec_slab["n_p17"], -1, -1)]
        if sec_slab["upper"] > 0:
            _zf.append(_bt + sec_slab["upper"])
        _zf.append(_bt + sec_slab["upper"] + sec_slab["top"])
        _zs_wt = wall_tie_z_indices(len(_zf), _wt["z_multi"])
        _picks = []
        for _f in WALL_TIE_FACES:
            if not _wt["faces"].get(_f):
                continue
            if _f == "L" and _has_l:
                _picks += [(_f, _scols[0], _yi) for _yi in range(0, ny, WALL_TIE_STEP)]
            elif _f == "R" and _has_r:
                _picks += [(_f, _scols[-1], _yi) for _yi in range(0, ny, WALL_TIE_STEP)]
            elif _f in ("F", "B") and _scols:
                _yi = 0 if _f == "F" else ny - 1
                _picks += [(_f, _scols[_k], _yi) for _k in range(0, len(_scols), WALL_TIE_STEP)]
        for _f, _xi, _yi in _picks:
            for _zi in _zs_wt:
                _cn = nd(_xi, _yi, _zf[_zi])
                if _cn is None:
                    continue
                _dx, _dy = wall_tie_offset(_f, _wt["dist"])
                lines.insert(_node_end, "{0}, {1}, {2}, {3}".format(
                    node_id, mm2m(xs[_xi] + _dx), mm2m(ys[_yi] + _dy), mm2m(_zf[_zi])))
                _node_end += 1
                _wt_items.append((_cn, node_id, _f)); node_id += 1
                wall_tie_geom_add(_f, xs[_xi], ys[_yi], _zf[_zi], _dx, _dy)

    # ── 부재 ──
''')

P(u"C2: 절점 끝 위치 기록",
u'''    def nd(xi, yi, z):
        return node_map.get((xi, yi, round(z, 3)))

    def conn_x(a, b, yi):''',
u'''    _node_end = len(lines)

    def nd(xi, yi, z):
        return node_map.get((xi, yi, round(z, 3)))

    def conn_x(a, b, yi):''')

P(u"D: 벽연결재 부재 / 구속 / 릴리즈 / 하중 제외",
u'''                if r == 0:
                    n1 = nd(xi, yi, zc[k]); n2 = nd(xi, yi + 1, zc[k + 1])
                else:
                    n1 = nd(xi, yi + 1, zc[k]); n2 = nd(xi, yi, zc[k + 1])
                lines.append("{0}, BEAM  ,    2,     3,    {1},    {2},    0".format(
                    el_id, n1, n2))
                release_els.append(el_id); el_id += 1

    # ── 구속 / 단부해제 ──
    lines += ["", "*CONSTRAINT", "; NODE_LIST, CONST, GROUP"]
    for nid in floor_nodes:
        lines.append("{0}, 111000".format(nid))

    lines += ["", "*FRAME-RLS",
              "; ELEM_LIST, bVALUE, FLAG-i, Fxi, Fyi, Fzi, Mxi, Myi, Mzi",
              ";                    FLAG-j, Fxj, Fyj, Fzj, Mxj, Myj, Mzj, GROUP"]
    for el in release_els:
        lines.append("   {0},  NO, 000011, 0, 0, 0, 0, 0.1, 0.1".format(el))
        lines.append("             000011, 0, 0, 0, 0, 0.1, 0.1, ")
''',
u'''                if r == 0:
                    n1 = nd(xi, yi, zc[k]); n2 = nd(xi, yi + 1, zc[k + 1])
                else:
                    n1 = nd(xi, yi + 1, zc[k]); n2 = nd(xi, yi, zc[k + 1])
                lines.append("{0}, BEAM  ,    2,     3,    {1},    {2},    0".format(
                    el_id, n1, n2))
                release_els.append(el_id); el_id += 1

    # ── 벽연결재 부재 (패치 84): 주 부재 뒤 - 하중(풍하중)은 range(1, _wt_first_el) ──
    _wt_first_el = el_id
    _wt_els = []
    for _cn, _wn, _f in _wt_items:
        lines.append(wall_tie_elem_line(el_id, _cn, _wn))
        _wt_els.append(el_id); el_id += 1

    # ── 구속 / 단부해제 ──
    lines += ["", "*CONSTRAINT", "; NODE_LIST, CONST, GROUP"]
    for nid in floor_nodes:
        lines.append("{0}, 111000".format(nid))
    for _cn, _wn, _f in _wt_items:
        lines.append(wall_tie_const_line(_wn))

    lines += ["", "*FRAME-RLS",
              "; ELEM_LIST, bVALUE, FLAG-i, Fxi, Fyi, Fzi, Mxi, Myi, Mzi",
              ";                    FLAG-j, Fxj, Fyj, Fzj, Mxj, Myj, Mzj, GROUP"]
    for el in release_els:
        lines.append("   {0},  NO, 000011, 0, 0, 0, 0, 0.1, 0.1".format(el))
        lines.append("             000011, 0, 0, 0, 0, 0.1, 0.1, ")
    for el in _wt_els:
        lines += wall_tie_rls_lines(el)
''')

P(u"D2: 하중 부재 범위",
u'''                if col[(xi, yi)]["beam"]:
                    top_beam_nodes.append(_n)
                else:
                    top_slab_nodes.append(_n)
        lines += make_load_block(load_data, top_slab_nodes, top_beam_nodes,
                                 elem_ids=range(1, el_id))''',
u'''                if col[(xi, yi)]["beam"]:
                    top_beam_nodes.append(_n)
                else:
                    top_slab_nodes.append(_n)
        lines += make_load_block(load_data, top_slab_nodes, top_beam_nodes,
                                 elem_ids=range(1, _wt_first_el))''')

P(u"E: bb_floor_layout - 슬래브만도",
u'''    if not pf or not pf.get("seg") or section_case(db) != "beam" or db.get("is_deck"):''',
u'''    if not pf or not pf.get("seg") or section_case(db) not in ("beam", "slab") or db.get("is_deck"):''')

P(u"F: bb_floor_mgt - 벽연결재 / 슬래브만",
u'''    if db is not None and wall_tie_conf(db):
        print(u"  [벽연결재] {0}번 단면은 B-B 바닥 경사라 벽연결재를 넣지 않았습니다 (아직 미지원).".format(
            dan_idx or u"?"))
''',
u'''''')

P(u"F2: bb_floor_mgt 호출 인자",
u'''                            load_data=load_data, floor_y=L["levels"])''',
u'''                            load_data=load_data, floor_y=L["levels"],
                            wall_tie=(wall_tie_conf(db) if db is not None else None),
                            slab_only=not list(bc))''')

P(u"G: 슬래브 도면 - B-B 바닥이면 층고 = 최고 Y 줄",
u'''        _jack_user2 = int(db["jack_user"]) if db.get("jack_user") else None
        sec = calc_section(h,st,jack_user=_jack_user2)
''',
u'''        _jack_user2 = int(db["jack_user"]) if db.get("jack_user") else None
        # B-B 방향 바닥 경사 / 단차 - 슬래브만 (패치 84): 보 단면(패치 78)과 같은 규칙
        _bbf_s = bb_floor_layout(db, bb_coords, dan_idx=dan_idx) if bb_coords else None
        if _bbf_s is not None:
            if abs(_bbf_s["h"] - h) > 1.0:
                print(u"[B-B 바닥] {0}번 층고 {1:.0f} -> {2:.0f} (B-B 바닥 최저 수직재 Y {3:.0f} 기준)".format(
                    dan_idx or u"?", h, _bbf_s["h"], _bbf_s["y_low"]))
            h = _bbf_s["h"]
        sec = calc_section(h,st,jack_user=_jack_user2)
''')

P(u"G2: 슬래브 도면 - 평면 A-A 선 / 잭 확인",
u'''        draw_plan_markers(ms,ox,oy,ls,ys)
''',
u'''        if _bbf_s is not None and not bb_floor_check(_bbf_s, sec, None):
            print(u"[B-B 바닥] 사용자가 중단")
            return 0
        draw_plan_markers(ms,ox,oy,ls,ys,
                          aa_y=(_bbf_s["y_low"] if _bbf_s is not None else None))
''')

P(u"G3: 슬래브 도면 - B-B 단면 / MGT",
u'''        sec_ox2 = sec_ox+ls+5000
        draw_section(ms,sec_ox2,oy,sec,bb_coords,bb_spacings,"B-B")
        draw_section_outline(ms,sec_ox2,oy,ys,h,st,"B-B")
        draw_dims_section(ms,sec_ox2,oy,bb_gap,bb_coords,bb_spacings,ys,h,st,sec)
        draw_section_ss_blocks(ms,sec_ox2,oy,sec,bb_coords,bb_spacings)

        generate_mgt(mgt_path, aa_coords, bb_coords, sec,
                     load_data=read_load_data(dan_idx) if dan_idx else None,
                     wall_tie=wall_tie_conf(db))
''',
u'''        sec_ox2 = sec_ox+ls+5000
        if _bbf_s is not None:
            draw_bb_floor_section(ms, sec_ox2, oy, _bbf_s, sec, bb_gap, bb_coords,
                                  bb_spacings, ys, st)
        else:
            draw_section(ms,sec_ox2,oy,sec,bb_coords,bb_spacings,"B-B")
            draw_section_outline(ms,sec_ox2,oy,ys,h,st,"B-B")
            draw_dims_section(ms,sec_ox2,oy,bb_gap,bb_coords,bb_spacings,ys,h,st,sec)
            draw_section_ss_blocks(ms,sec_ox2,oy,sec,bb_coords,bb_spacings)

        if _bbf_s is not None:
            bb_floor_mgt(mgt_path, aa_coords, [], [], bb_coords, bb_spacings, sec, sec, _bbf_s,
                         load_data=read_load_data(dan_idx) if dan_idx else None,
                         db=db, dan_idx=dan_idx)
        else:
            generate_mgt(mgt_path, aa_coords, bb_coords, sec,
                         load_data=read_load_data(dan_idx) if dan_idx else None,
                         wall_tie=wall_tie_conf(db))
''')

P(u"H: 미리보기 슬래브 - B-B 바닥",
u'''            xr = calc_spacing(ls, hl)
            yr = calc_spacing(ys, hy)
            sec = calc_section(h, st, jack_user=jack_user)
''',
u'''            xr = calc_spacing(ls, hl)
            yr = calc_spacing(ys, hy)
            _bbf_pv = None; _bbf_note = u""       # B-B 바닥 - 슬래브만 (패치 84)
            _bbf_raw = BB_FLOOR_PROFS.get(i)
            if _bbf_raw:
                try:
                    _bbf_pv = bb_floor_layout({"bb_floor": _bbf_raw, "ys": ys, "hy": hy, "has_beam": False,
                                               "slope_mode": bool(slope_v.get()), "is_deck": False},
                                              dan_idx=n)
                    if _bbf_pv is not None:
                        h = _bbf_pv["h"]
                    elif not slope_v.get() and abs(ys - float(_bbf_raw.get("width") or 0)) > BB_FLOOR_TOL:
                        _bbf_note = u"※B-B바닥 폭 {0:,.0f} ≠ YS → 평탄으로 계산".format(_bbf_raw.get("width") or 0)
                except Exception:
                    _log_exc(u"show_preview_window")
                    _bbf_pv = None
            sec = calc_section(h, st, jack_user=jack_user)
            if _bbf_pv is not None and sec:
                try:
                    _bbf_note = bb_floor_preview(_bbf_pv, sec, None)["txt"]
                except Exception:
                    _log_exc(u"show_preview_window")
''')

P(u"H2: 미리보기 슬래브 Y 줄",
u'''                u"{0:,.1f} / {0:,.1f}".format(yr[0] if yr else 0),
                u""))

    # ── Treeview 창 ──''',
u'''                u"{0:,.1f} / {0:,.1f}".format(yr[0] if yr else 0),
                _bbf_note))

    # ── Treeview 창 ──''')

P(u"I: 탭3 상태 - B-B 바닥 층고",
u'''        # ── 배치 ──
        w = []
''',
u'''        # ── 배치 ──
        w = []
        # B-B 바닥 (패치 84): 도면과 같은 층고 (동바리가 가장 높은 Y 줄) + 위치별 잭 / 미지지
        _bbf_t = None
        if BB_FLOOR_PROFS.get(i) and not slope_v.get() and not is_deck:
            try:
                _bbf_t = bb_floor_layout({"bb_floor": BB_FLOOR_PROFS.get(i), "ys": ys, "hy": hy,
                                          "has_beam": bool(has_beam), "is_deck": False}, dan_idx=i + 1)
            except Exception:
                _bbf_t = None
            if _bbf_t is not None:
                _h2 = _bbf_t["h"]
            else:
                w.append(u"B-B바닥 폭≠YS (평탄)")
''')

P(u"I2: 탭3 상태 - B-B 바닥 경고",
u'''        for _t in _tops:
            if _t < 280 - 1e-6 or _t > 400 + 1e-6:
                return "bad", u"유헤드 {0:.0f} 범위밖 (280~400)".format(_t)
''',
u'''        for _t in _tops:
            if _t < 280 - 1e-6 or _t > 400 + 1e-6:
                return "bad", u"유헤드 {0:.0f} 범위밖 (280~400)".format(_t)
        if _bbf_t is not None:
            try:
                if has_beam:
                    _bs1, _bs2 = calc_section_pair(_h2, st, float(bh_v.get() or 800), jack_user=jack_user)
                else:
                    _bs1, _bs2 = calc_section(_h2, st, jack_user=jack_user), None
                if _bs1 is not None:
                    _bfp = bb_floor_preview(_bbf_t, _bs1, _bs2)
                    if _bfp["bad_jack"]:
                        w.append(u"B-B 잭 {0}곳 범위밖".format(_bfp["bad_jack"]))
                    if _bfp["bad_free"]:
                        w.append(u"B-B 미지지 {0:.0f}".format(_bfp["free"]))
            except Exception:
                _log_exc(u"_tab3_status_of")
''')

P(u"J: [B-B바닥] 안내 문구",
u'''                    u"보 + 슬래브 단면에서 B-B 를 이 바닥으로 그리고 MGT 도 Y 위치마다 바닥을 씁니다.\\n"''',
u'''                    u"보 + 슬래브 / 슬래브 단면에서 B-B 를 이 바닥으로 그리고 MGT 도 Y 위치마다 바닥을 씁니다.\\n"''')


def read_src(path):
    for enc in ENCODINGS:
        try:
            with open(path, "r", encoding=enc) as f:
                return f.read(), enc
        except UnicodeDecodeError:
            continue
    raise IOError(u"인코딩을 판별하지 못했습니다: {0}".format(path))


def _grab(src, head):
    i = src.index("\n" + head) + 1
    j = i + len(head)
    while True:
        k = src.find("\n", j)
        if k < 0:
            return src[i:]
        nxt = src[k + 1:k + 2]
        if nxt and nxt not in (" ", "\t", "\n", "#", ")", "]", "}"):
            return src[i:k + 1]
        j = k + 1
def _behavior(out):
    ns = {"UPPER_PARTS": [1507, 1291, 1079, 863, 648, 432, 216], "SPACING": [305, 609, 914, 1219]}
    code = ""
    for h in ("WALL_TIE_SEC ", "WALL_TIE_MAT ", "WALL_TIE_CONST ", "WALL_TIE_DIST ", "WALL_TIE_STEP ",
              "WALL_TIE_FACES ", "_WALL_TIE_GEOM ", "def wall_tie_z_indices(", "def wall_tie_norm(",
              "def wall_tie_elem_line(", "def wall_tie_rls_lines(", "def wall_tie_const_line(",
              "def wall_tie_geom_reset(", "def wall_tie_geom_add(", "def wall_tie_offset(",
              "def make_load_block(", "def calc_v_coords(", "def calc_section(", "def find_valid_jacks(",
              "def solve_stair_jack_composition(", "BRACE_H ", "BRACE_V ", "def mgt_y_brace_class(", "def y_brace_rev(", "def generate_mgt_slope_beam("):
        code += _grab(out, h) + "\n"
    exec(compile(code, "selftest", "exec"), ns)
    # 슬래브만, B-B 피트: Y 0~6400 중 1300~2700 / 4100~5500 이 1000 낮음, 층고(최고 Y 줄) 6600, 슬래브 200
    xs = [305.0, 1524.0, 2743.0]
    ys = [305.0, 1219.0, 2133.0, 3047.0, 3961.0, 4875.0, 5789.0, 6095.0]
    fy = dict((y, (1000.0 if (1300 < y < 2700 or 4100 < y < 5500) else 0.0)) for y in ys)
    ns["print"] = lambda *a, **k: None
    sec = ns["calc_section"](6600.0, 200.0)
    bt = sec["jack"] + sec["n_p17"] * 1725
    res = {}
    for key, wt in (("no", None), ("wt", {"faces": {"L": 1, "R": 1, "F": 1, "B": 1}, "dist": 300.0, "z_multi": False})):
        p = os.path.join(tempfile.gettempdir(), "_p84_selftest.mgt")
        ns["generate_mgt_slope_beam"](p, xs, [], [], [1219.0, 1219.0], ys, [914.0] * 7, sec, sec, {}, bt, bt, floor_y=fy,
                                      wall_tie=wt, slab_only=True)
        with open(p, encoding="utf-8") as f:
            t = f.read()
        os.remove(p)
        sec_ = None; N = set(); E = []; C = 0
        for ln in t.split("\n"):
            if ln.startswith("*"):
                sec_ = ln.split()[0]; continue
            if not ln.strip() or ln.startswith(";"):
                continue
            q = [v.strip() for v in ln.split(",")]
            if sec_ == "*NODE": N.add(int(q[0]))
            if sec_ == "*ELEMENT": E.append((int(q[4]), int(q[5])))
            if sec_ == "*CONSTRAINT": C += 1
        used = set(a for a, b in E) | set(b for a, b in E)
        res[key] = (len(N), len(E), C, len(N - used), len(ns["_WALL_TIE_GEOM"]))
    a, b = res["no"], res["wt"]
    ok1 = a[3] == 0 and a[4] == 0 and a[1] > 0
    print(u"   {0}  슬래브만 B-B 피트 MGT: 절점 {1} / 부재 {2} / 고립 {3}".format(u"O" if ok1 else u"X", a[0], a[1], a[3]))
    ok2 = b[3] == 0 and b[4] > 0 and b[0] - a[0] == b[4] and b[1] - a[1] == b[4] and b[2] - a[2] == b[4]
    print(u"   {0}  벽연결재 {1}개 (절점 / 부재 / 구속 +{1})".format(u"O" if ok2 else u"X", b[4]))
    return ok1 and ok2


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
        print(u"   (대상 파일 없음 - 문법 시험 생략)")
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
        ok = _behavior(out) and ok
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
        print(u"[중단] apply_stair_jack_fit.py (패치 83) 까지 먼저 적용하세요.")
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
    print(u"[완료] B-B 바닥: 벽연결재 / 탭3 상태색 / 슬래브만 단면을 지원합니다.")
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
