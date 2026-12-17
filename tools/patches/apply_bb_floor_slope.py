# -*- coding: utf-8 -*-
r"""
apply_bb_floor_slope.py
[보+슬래브] B-B 방향 바닥 경사 / 단차 (패치 78)

대상 : integrated.py (같은 폴더)
선행 : apply_stair_return_pair.py (패치 77)

[바뀌는 것]
  1) 탭3 3행 [B-B바닥] 버튼: B-B 단면 선(슬래브 상단 / 하단 + 바닥선)을 선택하면 Y 방향 바닥 프로파일.
     바닥선 = 슬래브 하단보다 낮은 수평 / 경사선 (수직선 = 벽 / 단차). 피트 / 경사 피트 / 꺾인 경사 모두.
     읽은 폭 -> YS. 선택을 취소하면 저장된 B-B 바닥을 지울지 묻는다.
  2) 보 + 슬래브 단면 (데크 / 경사 / 계단실 아님) 에서 B-B 바닥이 있으면:
     A-A / 층고 = 동바리가 가장 높은 Y 줄 (그 줄 바닥 기준), 평면 A-A 선도 그 Y.
     B-B = 읽은 바닥 그대로, 잭 공통 + P17 / 하부재 위치별 (하부경사 A-A 와 같은 방식), 잭 / 하부 연결 검사.
     MGT = 수직재마다 Y 바닥 (generate_mgt_slope_beam 에 floor_y 추가), 바닥이 다른 Y 이웃은 하부 가변 링크.
     엑셀 층고 = 동바리가 가장 높은 Y 줄.
  3) B-B 바닥이 없는 단면, 하부경사+보 MGT (floor_y 없음) 는 결과 그대로.
  아직: 벽연결재(경사 모드처럼 미지원 안내), 미리보기 / 탭3 색은 예전 계산, YS 가 읽은 폭과 다르면 평탄 + 안내.

안전 : 자체테스트 -> 앵커 전수 확인(각 1곳) -> 자동 백업 -> 치환 ->
       py_compile -> 실패 시 원복
사용 : python apply_bb_floor_slope.py   (또는 더블클릭)
"""
import os
import sys
import shutil
import datetime
import py_compile

TARGET = "integrated.py"
GUARD = "def build_bb_floor_profile("
NEED = "def stair_pair_prepare("
ENCODINGS = ("utf-8", "cp949")

PATCHES = []


def P(name, a, b):
    PATCHES.append((name, a, b))


P(u'A B-B 바닥 함수', u"""def read_slope_profile_from_cad():
""",
  u'# ── B-B 방향 바닥 경사 / 단차 (패치 78, 보 + 슬래브) ──\n# 탭3 [B-B바닥] 으로 B-B 단면(슬래브 상단 / 하단 + 바닥선)을 읽으면 그 바닥을 Y 방향 바닥으로 쓴다.\n#   바닥선 = 슬래브 하단보다 낮은 수평 / 경사선 (수직선 = 벽 / 단차는 구간이 아님). 피트 / 경사 피트 / 꺾인 경사 모두.\n#   A-A = 동바리가 가장 높은 Y 줄 (그 줄 바닥 기준 층고), 잭 전 구간 공통, P17 / 하부재는 Y 위치마다.\n#   B-B = 그 바닥 그대로 (draw_section_stair), MGT = 수직재마다 Y 바닥 (generate_mgt_slope_beam floor_y).\n#   일반 보 + 슬래브만 (데크 / 경사 / 계단실 아님). 읽지 않은 단면은 예전 그대로.\nBB_FLOOR_PROFS = {}       # 단면 번호(0부터) -> B-B 바닥 프로파일\nBB_FLOOR_TOL = 1.0\n_BB_FLOOR_SAID = set()\n\n\ndef build_bb_floor_profile(line_pairs, tol=1e-3):\n    """B-B 단면 선 -> 바닥 프로파일 (seg = [(x1, y1, x2, y2)], slab_top / slab_t). 실패 시 {"err": 사유}."""\n    hz = []; sl = []\n    for (x1, y1), (x2, y2) in (line_pairs or []):\n        if abs(x2 - x1) < tol:\n            continue\n        if x1 > x2:\n            x1, y1, x2, y2 = x2, y2, x1, y1\n        if abs(y2 - y1) < tol:\n            hz.append((x1, y1, x2, y1))\n        else:\n            sl.append((x1, y1, x2, y2))\n    if len(hz) < 2:\n        return {"err": u"수평선이 2개 미만 (슬래브 상단 / 하단을 함께 선택하세요)"}\n    lv = sorted(set(round(s[1], 3) for s in hz), reverse=True)\n    top_y = lv[0]\n    bots = [y for y in lv[1:] if 30.0 <= top_y - y <= 1000.0]\n    if not bots:\n        return {"err": u"슬래브 하단선(상단에서 30~1000 아래)을 찾지 못했습니다"}\n    bot_y = bots[0]\n    tops = [s for s in hz if abs(s[1] - top_y) < 1e-3]\n    x0 = min(s[0] for s in tops); x1 = max(s[2] for s in tops)\n    floor = sorted(s for s in hz + sl if max(s[1], s[3]) < bot_y - 1.0)\n    if not floor:\n        return {"err": u"바닥선(슬래브 하단보다 낮은 선)이 없습니다"}\n    cur = x0\n    for s in floor:\n        if s[0] > cur + 5.0:\n            return {"err": u"바닥선이 X {0:.0f} ~ {1:.0f} 에서 끊겼습니다".format(cur, s[0])}\n        cur = max(cur, s[2])\n    if cur < x1 - 5.0:\n        return {"err": u"바닥선이 슬래브 끝까지 가지 않습니다 (X {0:.0f} 까지)".format(cur)}\n    ys_all = [s[1] for s in floor] + [s[3] for s in floor]\n    n_step = sum(1 for k in range(len(floor) - 1)\n                 if abs(floor[k + 1][0] - floor[k][2]) < 1.0\n                 and abs(floor[k + 1][1] - floor[k][3]) > 1.0)\n    return {"seg": floor, "x_min": x0, "x_max": x1, "width": x1 - x0,\n            "y_min": min(ys_all), "y_max": max(ys_all),\n            "slab_top": top_y, "slab_t": top_y - bot_y,\n            "n_flat": sum(1 for s in floor if abs(s[3] - s[1]) < tol),\n            "n_slope": sum(1 for s in floor if abs(s[3] - s[1]) >= tol),\n            "n_step": n_step}\n\n\ndef bb_floor_level(prof, abs_x, tol=1e-6):\n    """바닥 레벨. 단차 경계(두 구간이 만나는 X)는 높은 쪽."""\n    best = None\n    for a, ya, b, yb in prof["seg"]:\n        if a - tol <= abs_x <= b + tol:\n            y = ya if abs(b - a) < tol else ya + (yb - ya) * (abs_x - a) / (b - a)\n            best = y if best is None else max(best, y)\n    if best is None:\n        return slope_level_at(prof, abs_x)\n    return best\n\n\ndef bb_floor_layout(db, bb_coords=None, dan_idx=None):\n    """B-B 바닥: 수직재 Y 별 바닥(최저 0) / 층고(최저 줄 기준). 쓰지 않으면 None."""\n    pf = db.get("bb_floor")\n    if not pf or not pf.get("seg") or section_case(db) != "beam" or db.get("is_deck"):\n        return None\n    ys = float(db["ys"]); hy = float(db["hy"])\n    if abs(ys - float(pf["width"])) > BB_FLOOR_TOL:\n        _k = ("w", dan_idx, round(ys), round(pf["width"]))\n        if _k not in _BB_FLOOR_SAID:\n            _BB_FLOOR_SAID.add(_k)\n            print(u"[B-B 바닥] {0}번 YS {1:.0f} 가 읽은 B-B 폭 {2:.0f} 과 달라 B-B 를 평탄으로 계산합니다. "\n                  u"[B-B바닥] 을 다시 읽거나 YS 를 맞추세요.".format(dan_idx or u"?", ys, pf["width"]))\n        return None\n    if bb_coords is None:\n        bb_coords = get_coords(ys, hy)[1]\n    if not bb_coords:\n        return None\n    raw = dict((float(c), bb_floor_level(pf, float(pf["x_min"]) + float(c))) for c in bb_coords)\n    low = min(raw.values())\n    y_low = min(raw, key=lambda k: (raw[k], k))\n    return {"levels": dict((k, raw[k] - low) for k in raw), "h": float(pf["slab_top"]) - low,\n            "delta": low - float(pf["y_min"]), "h_prof": float(pf["slab_top"]) - float(pf["y_min"]),\n            "y_low": y_low, "prof": pf}\n\n\ndef bb_floor_height(db):\n    """엑셀 층고 (동바리가 가장 높은 Y 줄). B-B 바닥이 없으면 None."""\n    try:\n        L = bb_floor_layout(db)\n    except Exception:\n        return None\n    return None if L is None else L["h"]\n\n\ndef bb_floor_check(L, sec_slab, sec_beam):\n    lv = L["levels"]\n    for s in [sec_slab] + ([sec_beam] if sec_beam else []):\n        if not check_jack_range(lv, s["jack"] + s["n_p17"] * 1725):\n            return False\n    return check_lower_link(sorted(lv), lv, sec_slab["jack"] + sec_slab["n_p17"] * 1725,\n                            upper=sec_slab["upper"], label=u"B-B")\n\n\ndef draw_bb_floor_section(ms, ox, oy, L, sec_slab, bb_gap, bb_coords, bb_spacings, ys, st):\n    """B-B 단면: 읽은 바닥 그대로 + 위치별 하부 재분해 (하부경사 A-A 와 같은 방식)."""\n    pf = L["prof"]; lv = L["levels"]; h = L["h"]\n    draw_slope_outline(ms, ox, oy - L["delta"], pf, pf["y_min"], L["h_prof"])\n    draw_section_outline(ms, ox, oy, ys, h, st, "B-B", no_rect=True)\n    _bfr = lv.get(float(bb_coords[-1]), 0.0) < lv.get(float(bb_coords[0]), 0.0)\n    draw_section_stair(ms, ox, oy, sec_slab, bb_coords, bb_spacings, lv,\n                       label="B-B", uhead="_uhb", brace_from_right=_bfr)\n    draw_dims_section(ms, ox, oy, bb_gap, bb_coords, bb_spacings, ys, h, st, sec_slab)\n    draw_section_ss_blocks(ms, ox, oy, sec_slab, bb_coords, bb_spacings,\n                           floor_rise=lv.get(float(bb_coords[0]), 0.0))\n\n\ndef bb_floor_mgt(path, lc, bc, rc, bb_coords, bb_spacings, sec_s, sec_b, L,\n                 load_data=None, db=None, dan_idx=None):\n    xs = [float(c) for c in list(lc) + list(bc) + list(rc)]\n    asp = [xs[k + 1] - xs[k] for k in range(len(xs) - 1)]\n    if db is not None and wall_tie_conf(db):\n        print(u"  [벽연결재] {0}번 단면은 B-B 바닥 경사라 벽연결재를 넣지 않았습니다 (아직 미지원).".format(\n            dan_idx or u"?"))\n    generate_mgt_slope_beam(path, lc, bc, rc, asp, bb_coords, bb_spacings, sec_s, sec_b, {},\n                            sec_s["jack"] + sec_s["n_p17"] * 1725,\n                            sec_b["jack"] + sec_b["n_p17"] * 1725,\n                            load_data=load_data, floor_y=L["levels"])\n\n\ndef read_slope_profile_from_cad():\n')
P(u'B MGT 경사+보: Y 바닥 (floor_y)', u'def generate_mgt_slope_beam(filepath, left_coords, beam_coords, right_coords,\n                            aa_spacings, bb_coords, bb_spacings,\n                            sec_slab, sec_beam, floor_levels,\n                            base_total_slab, base_total_beam, load_data=None):\n    """하부 경사 + 보 MGT — 도면(draw_dongbari_slope_beam)과 같은 구조로 모델링."""\n    def mm2m(v):\n        return round(v / 1000.0, 6)\n\n    xs = [float(c) for c in (list(left_coords) + list(beam_coords) + list(right_coords))]\n    ys = [float(c) for c in bb_coords]\n    nx = len(xs); ny = len(ys)\n    nxl = len(left_coords); nxb = len(beam_coords)\n    beam_lo = nxl; beam_hi = nxl + nxb - 1\n\n    def is_beam(xi):\n        return beam_lo <= xi <= beam_hi\n\n    # ── 기둥별 구성 (Y방향은 평탄이므로 X 에만 의존) ──\n    col = {}\n    for xi in range(nx):\n        _s = sec_beam if is_beam(xi) else sec_slab\n        bt = base_total_beam if is_beam(xi) else base_total_slab\n        up = _s["upper"]; tp = _s["top"]\n        fr = float(floor_levels.get(xs[xi], 0.0))\n        jl, ul, nl, err = solve_stair_jack_composition(bt - fr)\n        jacktop = bt - nl * 1725 - ul\n        z = [jacktop]\n        if ul > 0:\n            z.append(jacktop + ul)\n        for k in range(1, nl + 1):\n            z.append(jacktop + ul + k * 1725)\n        if up > 0:\n            z.append(bt + up)\n        ztop = bt + up + tp\n        z.append(ztop)\n        col[xi] = {"fr": fr, "n": nl, "jack": jl, "upper_local": ul,\n                   "jacktop": jacktop, "ztop": ztop, "beam": is_beam(xi),\n                   "zset": set(z), "zbase": set(round(v, 6) for v in z)}\n\n    # 하부 가변구간 링크 레벨을 양쪽 기둥에 절점으로 추가\n    for xi in range(nx - 1):\n        y_conn = max(col[xi]["jacktop"], col[xi + 1]["jacktop"])\n        col[xi]["zset"].add(y_conn)\n        col[xi + 1]["zset"].add(y_conn)\n\n    # 보 상부재 레벨(도면의 특수 블록) — 경계 슬래브 기둥에 절점 추가\n    if sec_beam["upper"] > 0:\n        _lvl_bu = base_total_beam + sec_beam["upper"]\n        _lim = base_total_slab + sec_slab["upper"]\n        for xi in (beam_lo - 1, beam_hi + 1):\n            if 0 <= xi < nx and not is_beam(xi):\n                if col[xi]["jacktop"] + 1e-6 < _lvl_bu < _lim - 1e-6:\n                    col[xi]["zset"].add(_lvl_bu)\n\n    for xi in range(nx):\n        col[xi]["z"] = sorted(col[xi]["zset"])\n\n    # ── 절점 ──\n    lines = ["*NODE    ; Nodes", "; iNO, X, Y, Z"]\n    node_id = 1\n    node_map = {}\n    floor_nodes = []\n    for yi in range(ny):\n        for xi in range(nx):\n            c = col[xi]\n            lines.append("{0}, {1}, {2}, {3}".format(\n                node_id, mm2m(xs[xi]), mm2m(ys[yi]), mm2m(c["fr"])))\n            node_map[("fl", xi, yi)] = node_id\n            floor_nodes.append(node_id)\n            node_id += 1\n            for z in c["z"]:\n                lines.append("{0}, {1}, {2}, {3}".format(\n                    node_id, mm2m(xs[xi]), mm2m(ys[yi]), mm2m(z)))\n                node_map[(xi, yi, round(z, 3))] = node_id\n                node_id += 1\n\n    def nd(xi, yi, z):\n        return node_map.get((xi, yi, round(z, 3)))\n\n    def conn_x(a, b):\n        za = set(v for v in col[a]["zset"] if v < col[a]["ztop"] - 1e-6)\n        zb = set(v for v in col[b]["zset"] if v < col[b]["ztop"] - 1e-6)\n        return sorted(za & zb)\n\n    def conn_y(xi):\n        c = col[xi]\n        return sorted(v for v in c["zset"]\n                      if round(v, 6) in c["zbase"] and v < c["ztop"] - 1e-6)\n\n    # ── 부재 ──\n    lines += ["", "*ELEMENT    ; Elements",\n              "; iEL, TYPE, iMAT, iPRO, iN1, iN2, ANGLE, iSUB, EXVAL, iOPT(EXVAL2)"]\n    el_id = 1\n    release_els = []\n\n    # 수직재\n    for yi in range(ny):\n        for xi in range(nx):\n            zl = col[xi]["z"]\n            lines.append("{0}, BEAM  ,    2,     6,    {1},    {2},    0".format(\n                el_id, node_map[("fl", xi, yi)], nd(xi, yi, zl[0])))\n            el_id += 1\n            for k in range(len(zl) - 1):\n                ipro = 6 if k == len(zl) - 2 else 1\n                lines.append("{0}, BEAM  ,    1,     {1},    {2},    {3},    0".format(\n                    el_id, ipro, nd(xi, yi, zl[k]), nd(xi, yi, zl[k + 1])))\n                el_id += 1\n\n    # 수평재 X\n    x_panels = {}\n    for xi in range(nx - 1):\n        zc = conn_x(xi, xi + 1)\n        for yi in range(ny):\n            x_panels[(xi, yi)] = zc\n            for z in zc:\n                lines.append("{0}, BEAM  ,    2,     2,    {1},    {2},    0".format(\n                    el_id, nd(xi, yi, z), nd(xi + 1, yi, z)))\n                release_els.append(el_id); el_id += 1\n\n    # 수평재 Y\n    y_panels = {}\n    for xi in range(nx):\n        zc = conn_y(xi)\n        for yi in range(ny - 1):\n            y_panels[(xi, yi)] = zc\n            for z in zc:\n                lines.append("{0}, BEAM  ,    2,     2,    {1},    {2},    0".format(\n                    el_id, nd(xi, yi, z), nd(xi, yi + 1, z)))\n                release_els.append(el_id); el_id += 1\n\n    # ── 가새 ──\n    def _side_of(side_idx, first):\n        if first == "l":\n            return "l" if side_idx % 4 == 0 else ("r" if side_idx % 4 == 2 else None)\n        return "r" if side_idx % 4 == 0 else ("l" if side_idx % 4 == 2 else None)\n\n    def _brace_rule(xi):\n        """스팬 xi 의 (side_idx, first_side). gap 구간은 (None, None)."""\n        if xi <= nxl - 2:\n            return (nxl - 2 - xi), "l"      # 좌슬래브: 보쪽 끝에서부터\n        if xi == nxl - 1:\n            return None, None               # 좌 gap\n        if xi <= beam_hi - 1:\n            return (xi - beam_lo), "l"      # 보 하부\n        if xi == beam_hi:\n            return None, None               # 우 gap\n        return (xi - (beam_hi + 1)), "r"    # 우슬래브\n\n    for xi in range(nx - 1):\n        sp = int(round(aa_spacings[xi])) if xi < len(aa_spacings) else 0\n        if sp not in BRACE_H:\n            continue\n        si, first = _brace_rule(xi)\n        if si is None:\n            continue\n        side = _side_of(si, first)\n        if not side:\n            continue\n        for yi in range(ny):\n            zc = x_panels.get((xi, yi), [])\n            for k in range(len(zc) - 1):\n                vh = int(round(zc[k + 1] - zc[k]))\n                if vh not in BRACE_V:\n                    continue\n                if side == "l":\n                    n1 = nd(xi, yi, zc[k]); n2 = nd(xi + 1, yi, zc[k + 1])\n                else:\n                    n1 = nd(xi + 1, yi, zc[k]); n2 = nd(xi, yi, zc[k + 1])\n                lines.append("{0}, BEAM  ,    2,     3,    {1},    {2},    0".format(\n                    el_id, n1, n2))\n                release_els.append(el_id); el_id += 1\n\n    for yi in range(ny - 1):\n        sp = int(round(bb_spacings[yi])) if yi < len(bb_spacings) else 0\n        if sp not in BRACE_H:\n            continue\n        r = mgt_y_brace_class(bb_spacings, ny - 1)[yi]   # 도면과 동일\n        if r is None:\n            continue\n        for xi in range(nx):\n            zc = y_panels.get((xi, yi), [])\n            for k in range(len(zc) - 1):\n                vh = int(round(zc[k + 1] - zc[k]))\n                if vh not in BRACE_V:\n                    continue\n                if r == 0:\n                    n1 = nd(xi, yi, zc[k]); n2 = nd(xi, yi + 1, zc[k + 1])\n                else:\n                    n1 = nd(xi, yi + 1, zc[k]); n2 = nd(xi, yi, zc[k + 1])\n                lines.append("{0}, BEAM  ,    2,     3,    {1},    {2},    0".format(\n                    el_id, n1, n2))\n                release_els.append(el_id); el_id += 1\n\n    # ── 구속 / 단부해제 ──\n    lines += ["", "*CONSTRAINT", "; NODE_LIST, CONST, GROUP"]\n    for nid in floor_nodes:\n        lines.append("{0}, 111000".format(nid))\n\n    lines += ["", "*FRAME-RLS",\n              "; ELEM_LIST, bVALUE, FLAG-i, Fxi, Fyi, Fzi, Mxi, Myi, Mzi",\n              ";                    FLAG-j, Fxj, Fyj, Fzj, Mxj, Myj, Mzj, GROUP"]\n    for el in release_els:\n        lines.append("   {0},  NO, 000011, 0, 0, 0, 0, 0.1, 0.1".format(el))\n        lines.append("             000011, 0, 0, 0, 0, 0.1, 0.1, ")\n\n    # ── 하중 ──\n    if load_data is not None:\n        top_slab_nodes = []\n        top_beam_nodes = []\n        for yi in range(ny):\n            for xi in range(nx):\n                _n = nd(xi, yi, col[xi]["ztop"])\n                if _n is None:\n                    continue\n                if col[xi]["beam"]:\n                    top_beam_nodes.append(_n)\n                else:\n                    top_slab_nodes.append(_n)\n        lines += make_load_block(load_data, top_slab_nodes, top_beam_nodes,\n                                 elem_ids=range(1, el_id))\n\n    with open(filepath, "w", encoding="utf-8") as f:\n        f.write("\\n".join(lines))\n    try:\n        dlog("MGT_SLOPE_BEAM", path=filepath, nodes=node_id - 1,\n             elements=el_id - 1, nx=nx, ny=ny, nxl=nxl, nxb=nxb,\n             base_slab=base_total_slab, base_beam=base_total_beam)\n    except Exception:\n        pass\n    print("MGT(경사+보) 생성: {0}, 노드:{1}, 부재:{2}".format(\n        filepath, node_id - 1, el_id - 1))\n',
  u'def generate_mgt_slope_beam(filepath, left_coords, beam_coords, right_coords,\n                            aa_spacings, bb_coords, bb_spacings,\n                            sec_slab, sec_beam, floor_levels,\n                            base_total_slab, base_total_beam, load_data=None,\n                            floor_y=None):\n    """하부 경사 + 보 MGT — 도면(draw_dongbari_slope_beam)과 같은 구조로 모델링.\n    floor_y: {Y: 바닥 레벨} - B-B 방향 바닥 경사 / 단차 (패치 78). None 이면 Y 평탄 (예전 그대로)."""\n    def mm2m(v):\n        return round(v / 1000.0, 6)\n\n    xs = [float(c) for c in (list(left_coords) + list(beam_coords) + list(right_coords))]\n    ys = [float(c) for c in bb_coords]\n    nx = len(xs); ny = len(ys)\n    nxl = len(left_coords); nxb = len(beam_coords)\n    beam_lo = nxl; beam_hi = nxl + nxb - 1\n\n    def is_beam(xi):\n        return beam_lo <= xi <= beam_hi\n\n    # ── 기둥별 구성 (X / Y 위치마다. floor_y 가 없으면 Y 평탄) ──\n    _fy = floor_y or {}\n    col = {}\n    for yi, xi in [(_yi, _xi) for _yi in range(ny) for _xi in range(nx)]:\n        _s = sec_beam if is_beam(xi) else sec_slab\n        bt = base_total_beam if is_beam(xi) else base_total_slab\n        up = _s["upper"]; tp = _s["top"]\n        fr = float(floor_levels.get(xs[xi], 0.0)) + float(_fy.get(ys[yi], 0.0))\n        jl, ul, nl, err = solve_stair_jack_composition(bt - fr)\n        jacktop = bt - nl * 1725 - ul\n        z = [jacktop]\n        if ul > 0:\n            z.append(jacktop + ul)\n        for k in range(1, nl + 1):\n            z.append(jacktop + ul + k * 1725)\n        if up > 0:\n            z.append(bt + up)\n        ztop = bt + up + tp\n        z.append(ztop)\n        col[(xi, yi)] = {"fr": fr, "n": nl, "jack": jl, "upper_local": ul,\n                         "jacktop": jacktop, "ztop": ztop, "beam": is_beam(xi),\n                         "zset": set(z), "zbase": set(round(v, 6) for v in z),\n                         "yext": set()}\n\n    # 하부 가변구간 링크 레벨을 양쪽 기둥에 절점으로 추가\n    for yi in range(ny):\n        for xi in range(nx - 1):\n            y_conn = max(col[(xi, yi)]["jacktop"], col[(xi + 1, yi)]["jacktop"])\n            col[(xi, yi)]["zset"].add(y_conn)\n            col[(xi + 1, yi)]["zset"].add(y_conn)\n    # Y 방향 (B-B 바닥이 다른 이웃): 하부 가변구간 링크 (Y 수평재만, X 수평재는 안 건다)\n    for xi in range(nx):\n        for yi in range(ny - 1):\n            _a = col[(xi, yi)]; _b = col[(xi, yi + 1)]\n            if abs(_a["fr"] - _b["fr"]) > 1e-6:\n                _yc = max(_a["jacktop"], _b["jacktop"])\n                _a["yext"].add(_yc); _b["yext"].add(_yc)\n\n    # 보 상부재 레벨(도면의 특수 블록) — 경계 슬래브 기둥에 절점 추가\n    if sec_beam["upper"] > 0:\n        _lvl_bu = base_total_beam + sec_beam["upper"]\n        _lim = base_total_slab + sec_slab["upper"]\n        for xi in (beam_lo - 1, beam_hi + 1):\n            if 0 <= xi < nx and not is_beam(xi):\n                for yi in range(ny):\n                    if col[(xi, yi)]["jacktop"] + 1e-6 < _lvl_bu < _lim - 1e-6:\n                        col[(xi, yi)]["zset"].add(_lvl_bu)\n\n    for _k in col:\n        if not col[_k]["yext"]:\n            col[_k]["z"] = sorted(col[_k]["zset"])\n            continue\n        _zz = {}\n        for _v in sorted(col[_k]["zset"] | col[_k]["yext"]):\n            _zz.setdefault(round(_v, 3), _v)\n        col[_k]["z"] = [_zz[_r] for _r in sorted(_zz)]\n\n    # ── 절점 ──\n    lines = ["*NODE    ; Nodes", "; iNO, X, Y, Z"]\n    node_id = 1\n    node_map = {}\n    floor_nodes = []\n    for yi in range(ny):\n        for xi in range(nx):\n            c = col[(xi, yi)]\n            lines.append("{0}, {1}, {2}, {3}".format(\n                node_id, mm2m(xs[xi]), mm2m(ys[yi]), mm2m(c["fr"])))\n            node_map[("fl", xi, yi)] = node_id\n            floor_nodes.append(node_id)\n            node_id += 1\n            for z in c["z"]:\n                lines.append("{0}, {1}, {2}, {3}".format(\n                    node_id, mm2m(xs[xi]), mm2m(ys[yi]), mm2m(z)))\n                node_map[(xi, yi, round(z, 3))] = node_id\n                node_id += 1\n\n    def nd(xi, yi, z):\n        return node_map.get((xi, yi, round(z, 3)))\n\n    def conn_x(a, b, yi):\n        za = set(v for v in col[(a, yi)]["zset"] if v < col[(a, yi)]["ztop"] - 1e-6)\n        zb = set(v for v in col[(b, yi)]["zset"] if v < col[(b, yi)]["ztop"] - 1e-6)\n        return sorted(za & zb)\n\n    def _zy(c):\n        return [v for v in c["zset"]\n                if round(v, 6) in c["zbase"] and v < c["ztop"] - 1e-6] + \\\n               [v for v in c["yext"] if v < c["ztop"] - 1e-6]\n\n    def conn_y(xi, yi):\n        a = _zy(col[(xi, yi)])\n        rb = set(round(v, 3) for v in _zy(col[(xi, yi + 1)]))\n        return sorted(set(v for v in a if round(v, 3) in rb))\n\n    # ── 부재 ──\n    lines += ["", "*ELEMENT    ; Elements",\n              "; iEL, TYPE, iMAT, iPRO, iN1, iN2, ANGLE, iSUB, EXVAL, iOPT(EXVAL2)"]\n    el_id = 1\n    release_els = []\n\n    # 수직재\n    for yi in range(ny):\n        for xi in range(nx):\n            zl = col[(xi, yi)]["z"]\n            lines.append("{0}, BEAM  ,    2,     6,    {1},    {2},    0".format(\n                el_id, node_map[("fl", xi, yi)], nd(xi, yi, zl[0])))\n            el_id += 1\n            for k in range(len(zl) - 1):\n                ipro = 6 if k == len(zl) - 2 else 1\n                lines.append("{0}, BEAM  ,    1,     {1},    {2},    {3},    0".format(\n                    el_id, ipro, nd(xi, yi, zl[k]), nd(xi, yi, zl[k + 1])))\n                el_id += 1\n\n    # 수평재 X\n    x_panels = {}\n    for xi in range(nx - 1):\n        for yi in range(ny):\n            zc = conn_x(xi, xi + 1, yi)\n            x_panels[(xi, yi)] = zc\n            for z in zc:\n                lines.append("{0}, BEAM  ,    2,     2,    {1},    {2},    0".format(\n                    el_id, nd(xi, yi, z), nd(xi + 1, yi, z)))\n                release_els.append(el_id); el_id += 1\n\n    # 수평재 Y\n    y_panels = {}\n    for xi in range(nx):\n        for yi in range(ny - 1):\n            zc = conn_y(xi, yi)\n            y_panels[(xi, yi)] = zc\n            for z in zc:\n                lines.append("{0}, BEAM  ,    2,     2,    {1},    {2},    0".format(\n                    el_id, nd(xi, yi, z), nd(xi, yi + 1, z)))\n                release_els.append(el_id); el_id += 1\n\n    # ── 가새 ──\n    def _side_of(side_idx, first):\n        if first == "l":\n            return "l" if side_idx % 4 == 0 else ("r" if side_idx % 4 == 2 else None)\n        return "r" if side_idx % 4 == 0 else ("l" if side_idx % 4 == 2 else None)\n\n    def _brace_rule(xi):\n        """스팬 xi 의 (side_idx, first_side). gap 구간은 (None, None)."""\n        if xi <= nxl - 2:\n            return (nxl - 2 - xi), "l"      # 좌슬래브: 보쪽 끝에서부터\n        if xi == nxl - 1:\n            return None, None               # 좌 gap\n        if xi <= beam_hi - 1:\n            return (xi - beam_lo), "l"      # 보 하부\n        if xi == beam_hi:\n            return None, None               # 우 gap\n        return (xi - (beam_hi + 1)), "r"    # 우슬래브\n\n    for xi in range(nx - 1):\n        sp = int(round(aa_spacings[xi])) if xi < len(aa_spacings) else 0\n        if sp not in BRACE_H:\n            continue\n        si, first = _brace_rule(xi)\n        if si is None:\n            continue\n        side = _side_of(si, first)\n        if not side:\n            continue\n        for yi in range(ny):\n            zc = x_panels.get((xi, yi), [])\n            for k in range(len(zc) - 1):\n                vh = int(round(zc[k + 1] - zc[k]))\n                if vh not in BRACE_V:\n                    continue\n                if side == "l":\n                    n1 = nd(xi, yi, zc[k]); n2 = nd(xi + 1, yi, zc[k + 1])\n                else:\n                    n1 = nd(xi + 1, yi, zc[k]); n2 = nd(xi, yi, zc[k + 1])\n                lines.append("{0}, BEAM  ,    2,     3,    {1},    {2},    0".format(\n                    el_id, n1, n2))\n                release_els.append(el_id); el_id += 1\n\n    for yi in range(ny - 1):\n        sp = int(round(bb_spacings[yi])) if yi < len(bb_spacings) else 0\n        if sp not in BRACE_H:\n            continue\n        r = mgt_y_brace_class(bb_spacings, ny - 1)[yi]   # 도면과 동일\n        if r is None:\n            continue\n        for xi in range(nx):\n            zc = y_panels.get((xi, yi), [])\n            for k in range(len(zc) - 1):\n                vh = int(round(zc[k + 1] - zc[k]))\n                if vh not in BRACE_V:\n                    continue\n                if r == 0:\n                    n1 = nd(xi, yi, zc[k]); n2 = nd(xi, yi + 1, zc[k + 1])\n                else:\n                    n1 = nd(xi, yi + 1, zc[k]); n2 = nd(xi, yi, zc[k + 1])\n                lines.append("{0}, BEAM  ,    2,     3,    {1},    {2},    0".format(\n                    el_id, n1, n2))\n                release_els.append(el_id); el_id += 1\n\n    # ── 구속 / 단부해제 ──\n    lines += ["", "*CONSTRAINT", "; NODE_LIST, CONST, GROUP"]\n    for nid in floor_nodes:\n        lines.append("{0}, 111000".format(nid))\n\n    lines += ["", "*FRAME-RLS",\n              "; ELEM_LIST, bVALUE, FLAG-i, Fxi, Fyi, Fzi, Mxi, Myi, Mzi",\n              ";                    FLAG-j, Fxj, Fyj, Fzj, Mxj, Myj, Mzj, GROUP"]\n    for el in release_els:\n        lines.append("   {0},  NO, 000011, 0, 0, 0, 0, 0.1, 0.1".format(el))\n        lines.append("             000011, 0, 0, 0, 0, 0.1, 0.1, ")\n\n    # ── 하중 ──\n    if load_data is not None:\n        top_slab_nodes = []\n        top_beam_nodes = []\n        for yi in range(ny):\n            for xi in range(nx):\n                _n = nd(xi, yi, col[(xi, yi)]["ztop"])\n                if _n is None:\n                    continue\n                if col[(xi, yi)]["beam"]:\n                    top_beam_nodes.append(_n)\n                else:\n                    top_slab_nodes.append(_n)\n        lines += make_load_block(load_data, top_slab_nodes, top_beam_nodes,\n                                 elem_ids=range(1, el_id))\n\n    with open(filepath, "w", encoding="utf-8") as f:\n        f.write("\\n".join(lines))\n    try:\n        dlog("MGT_SLOPE_BEAM", path=filepath, nodes=node_id - 1,\n             elements=el_id - 1, nx=nx, ny=ny, nxl=nxl, nxb=nxb,\n             base_slab=base_total_slab, base_beam=base_total_beam,\n             floor_y=("Y" if floor_y else "N"))\n    except Exception:\n        pass\n    print("MGT(경사+보) 생성: {0}, 노드:{1}, 부재:{2}".format(\n        filepath, node_id - 1, el_id - 1))\n')
P(u'C 보 경로: B-B 바닥 + 층고', u"""        left_gap,aa_coords,aa_spacings,left_sp,right_sp,right_gap,beam_half = beam_result
        bb_gap,bb_coords = get_coords(ys,hy)
        _,bb_spacings    = calc_spacing(ys,hy)
        _jack_user = int(db["jack_user"]) if db.get("jack_user") else None
""",
  u"""        left_gap,aa_coords,aa_spacings,left_sp,right_sp,right_gap,beam_half = beam_result
        bb_gap,bb_coords = get_coords(ys,hy)
        _,bb_spacings    = calc_spacing(ys,hy)
        _jack_user = int(db["jack_user"]) if db.get("jack_user") else None
        # B-B 방향 바닥 경사 / 단차 (패치 78): A-A / 층고 = 동바리가 가장 높은 Y 줄
        _bbf = None if is_deck else bb_floor_layout(db, bb_coords, dan_idx=dan_idx)
        if _bbf is not None:
            if abs(_bbf["h"] - h) > 1.0:
                print(u"[B-B 바닥] {0}번 층고 {1:.0f} -> {2:.0f} (B-B 바닥 최저 수직재 Y {3:.0f} 기준)".format(
                    dan_idx or u"?", h, _bbf["h"], _bbf["y_low"]))
            h = _bbf["h"]
""")
P(u'D 보 경로: B-B 잭 / 하부 검사', u"""        # 좌우 슬래브 두께가 다르면 A-A 는 각자 두께로 (상단 같음, 잭 공통).
""",
  u"""        if _bbf is not None and not bb_floor_check(_bbf, sec_slab, sec_beam):
            print(u"[B-B 바닥] 사용자가 중단")
            return 0
        # 좌우 슬래브 두께가 다르면 A-A 는 각자 두께로 (상단 같음, 잭 공통).
""")
P(u'E 보 경로: B-B 도면', u"""        else:
            draw_section(ms,sec_ox2,oy,sec_slab,bb_coords,bb_spacings,"B-B")
""",
  u"""        elif _bbf is not None:
            draw_bb_floor_section(ms, sec_ox2, oy, _bbf, sec_slab, bb_gap, bb_coords,
                                  bb_spacings, ys, st)
        else:
            draw_section(ms,sec_ox2,oy,sec_slab,bb_coords,bb_spacings,"B-B")
""")
P(u'F 보 경로: 평면 A-A 선 Y', u"""        draw_plan_markers_beam(ms,plan_left_end,oy,plan_total,ys,
                               bb_x=(None if is_deck else plan_bb_line_x(plan_total,ls,rs)))""",
  u"""        draw_plan_markers_beam(ms,plan_left_end,oy,plan_total,ys,
                               bb_x=(None if is_deck else plan_bb_line_x(plan_total,ls,rs)),
                               aa_y=(_bbf["y_low"] if _bbf is not None else None))""")
P(u'F2 평면 표시 aa_y', u'def draw_plan_markers(ms, ox, oy, ls, ys, bb_x=None):\n    """평면도 단부 표시선 및 블록 (end-A/A-A, end-B/B-B)\n    bb_x: B-B 절단선 X (좌측 끝 기준). None 이면 예전처럼 우측 끝 - 800 (패치 71)"""\n    ox = float(ox); oy = float(oy); ls = float(ls); ys = float(ys)\n    # X방향 수평선: 평면도 하부 X선(oy)에서 Y축으로 +800, 좌우 300씩 연장\n    x_line_y  = oy + 800.0\n',
  u'def draw_plan_markers(ms, ox, oy, ls, ys, bb_x=None, aa_y=None):\n    """평면도 단부 표시선 및 블록 (end-A/A-A, end-B/B-B)\n    bb_x: B-B 절단선 X (좌측 끝 기준). None 이면 예전처럼 우측 끝 - 800 (패치 71)\n    aa_y: A-A 절단선 Y (하단 기준). None 이면 예전처럼 +800 (패치 78, B-B 바닥 경사)"""\n    ox = float(ox); oy = float(oy); ls = float(ls); ys = float(ys)\n    # X방향 수평선: 평면도 하부 X선(oy)에서 Y축으로 +800, 좌우 300씩 연장\n    x_line_y  = (oy + 800.0) if aa_y is None else (oy + float(aa_y))\n')
P(u'F3 평면 표시(보) aa_y', u'def draw_plan_markers_beam(ms, plan_left_end, oy, plan_total, ys, bb_x=None):\n    """보 있는 경우 평면도 단부 표시선 및 블록"""\n    draw_plan_markers(ms, plan_left_end, oy, plan_total, ys, bb_x=bb_x)',
  u'def draw_plan_markers_beam(ms, plan_left_end, oy, plan_total, ys, bb_x=None, aa_y=None):\n    """보 있는 경우 평면도 단부 표시선 및 블록"""\n    draw_plan_markers(ms, plan_left_end, oy, plan_total, ys, bb_x=bb_x, aa_y=aa_y)')
P(u'G 보 경로: MGT', u"""        generate_mgt_beam(mgt_path,
                          _mgt_left_coords, beam_coords, _mgt_right_coords,
                          bb_coords, _mgt_sec_slab,
                          sec_beam if sec_beam else sec_slab,
                          load_data=read_load_data(dan_idx) if dan_idx else None,
                          is_deck=is_deck,
                          brace_map=brace_map if is_deck else None,
                          wall_tie=wall_tie_conf(db))
""",
  u"""        if _bbf is not None:
            bb_floor_mgt(mgt_path, _mgt_left_coords, beam_coords, _mgt_right_coords,
                         bb_coords, bb_spacings, _mgt_sec_slab,
                         sec_beam if sec_beam else sec_slab, _bbf,
                         load_data=read_load_data(dan_idx) if dan_idx else None,
                         db=db, dan_idx=dan_idx)
        else:
            generate_mgt_beam(mgt_path,
                              _mgt_left_coords, beam_coords, _mgt_right_coords,
                              bb_coords, _mgt_sec_slab,
                              sec_beam if sec_beam else sec_slab,
                              load_data=read_load_data(dan_idx) if dan_idx else None,
                              is_deck=is_deck,
                              brace_map=brace_map if is_deck else None,
                              wall_tie=wall_tie_conf(db))
""")
P(u'H 엑셀 층고', u"""        # 상부경사+보: 보 하부 행 층고는 '보 중심의 슬래브 상단' (= 보 하단 + 보춤).
""",
  u"""        # B-B 바닥 경사 (패치 78): 동바리가 가장 높은 Y 줄 층고 (도면 A-A 와 같음)
        if dongbari_data and i < len(dongbari_data):
            _hbf = bb_floor_height(dongbari_data[i])
            if _hbf is not None:
                _cheungo = u"{0:.0f}".format(_hbf)
                print(u"[B-B 바닥] {0}번 엑셀 층고 {1} -> {2} (동바리가 가장 높은 Y 줄)".format(
                    n, d["cheungo"] or u"-", _cheungo))
        # 상부경사+보: 보 하부 행 층고는 '보 중심의 슬래브 상단' (= 보 하단 + 보춤).
""")
P(u'I 실행 db: bb_floor', u"""                "upslope_prof":UPSLOPE_PROFS.get(i),
""",
  u"""                "upslope_prof":UPSLOPE_PROFS.get(i),
                "bb_floor":BB_FLOOR_PROFS.get(i),
""")
P(u'J 탭3 [B-B바닥] 버튼', u"""        _ups_read_btn.grid(row=_r3, column=3, padx=3, pady=2)
""",
  u'        _ups_read_btn.grid(row=_r3, column=3, padx=3, pady=2)\n\n        # ── B-B 바닥 (패치 78): B-B 단면 선(슬래브 상단 / 하단 + 바닥선)을 읽어 Y 방향 바닥 경사 / 단차 ──\n        dark_label(tab3, text=u"B-B바닥").grid(row=_rh3, column=4, padx=3, pady=2)\n        _bbf_btn = dark_button(tab3, text=(u"B-B바닥 *" if BB_FLOOR_PROFS.get(i) else u"B-B바닥"), command=None,\n                               width=9, color="#3f7fa8")\n        _bbf_btn.grid(row=_r3, column=4, padx=3, pady=2)\n\n        def _make_read_bbf(_i, _ysv, _btn):\n            def on_click():\n                line_pairs, _pts = _pick_cad_line_points()\n                prof = build_bb_floor_profile(line_pairs) if line_pairs else None\n                if prof is None or prof.get("err"):\n                    _why = (u"\\n\\n" + prof["err"]) if prof else u""\n                    if BB_FLOOR_PROFS.get(_i) is not None:\n                        if messagebox.askyesno(\n                                u"B-B바닥",\n                                u"B-B 바닥을 읽지 못했습니다.{0}\\n\\n저장된 B-B 바닥을 지울까요?\\n"\n                                u"(지우면 B-B 는 예전처럼 평탄)".format(_why)):\n                            BB_FLOOR_PROFS.pop(_i, None)\n                            _btn.config(text=u"B-B바닥")\n                    elif line_pairs:\n                        messagebox.showwarning(u"B-B바닥", u"B-B 바닥을 읽지 못했습니다.{0}".format(_why))\n                    return\n                BB_FLOOR_PROFS[_i] = prof\n                _ysv.set("{0:.0f}".format(prof["width"]))\n                _btn.config(text=u"B-B바닥 *")\n                messagebox.showinfo(\n                    u"B-B바닥 읽기 완료",\n                    u"YS {0:.0f} / 슬래브 {1:.0f} / 바닥 높이차 {2:.0f}\\n"\n                    u"(수평 {3} · 경사 {4} · 단차 {5})\\n\\n"\n                    u"보 + 슬래브 단면에서 B-B 를 이 바닥으로 그리고 MGT 도 Y 위치마다 바닥을 씁니다.\\n"\n                    u"A-A / 층고 = 동바리가 가장 높은 Y 줄 기준.\\n"\n                    u"지우려면 [B-B바닥] 을 누르고 선택을 취소하세요.".format(\n                        prof["width"], prof["slab_t"], prof["y_max"] - prof["y_min"],\n                        prof["n_flat"], prof["n_slope"], prof["n_step"]))\n            return on_click\n        _bbf_btn.config(command=_make_read_bbf(i, ys_v, _bbf_btn))\n')


def read_src(path):
    for enc in ENCODINGS:
        try:
            with open(path, "r", encoding=enc) as f:
                return f.read(), enc
        except UnicodeDecodeError:
            continue
    raise IOError(u"인코딩을 판별하지 못했습니다: {0}".format(path))


def _grab(src, head):
    # 최상위 정의 하나(head 로 시작하는 줄 ~ 다음 최상위 줄 전)를 떼어 온다
    i = src.index(head)
    j = i + len(head)
    while True:
        k = src.find("\n", j)
        if k < 0:
            return src[i:]
        nxt = src[k + 1:k + 2]
        if nxt and nxt not in (" ", "\t", "\n", "#"):
            return src[i:k + 1]
        j = k + 1


def _behavior(out):
    # 사용자 예시 (직각 피트 / 꺾인 경사) 로 B-B 바닥 읽기 + 레벨 시험
    ns = {"slope_level_at": (lambda p, x: p["seg"][0][1])}
    code = ""
    for h in ("def build_bb_floor_profile(", "def bb_floor_level("):
        code += _grab(out, h) + "\n"
    exec(compile(code, "selftest", "exec"), ns)
    y0 = -181223.664; y1 = -182223.664; top = -175623.664; bot = -175823.664
    X = [724299.121, 725599.121, 726999.121, 729099.121, 730499.121, 730699.121]
    L = [((X[0], top), (X[5], top)), ((X[0], bot), (X[5], bot)),
         ((X[0], top), (X[0], y0)), ((X[5], top), (X[5], y0)),
         ((X[0], y0), (X[1], y0)), ((X[1], y0), (X[1], y1)), ((X[1], y1), (X[2], y1)),
         ((X[2], y1), (X[2], y0)), ((X[2], y0), (X[3], y0)), ((X[3], y0), (X[3], y1)),
         ((X[3], y1), (X[4], y1)), ((X[4], y1), (X[4], y0)), ((X[4], y0), (X[5], y0))]
    pf = ns["build_bb_floor_profile"](L)
    ok1 = (not pf.get("err") and abs(pf["width"] - 6400) < 1e-6 and abs(pf["slab_t"] - 200) < 1e-6
           and pf["n_step"] == 4 and pf["n_flat"] == 5)
    lv = [round(ns["bb_floor_level"](pf, X[0] + v) - y1, 1) for v in (306, 1524, 1300, 3352, 6094)]
    ok2 = lv == [1000.0, 0.0, 1000.0, 1000.0, 0.0]
    print(u"   {0}  직각 피트: 폭 6400 / 슬래브 200 / 단차 4 / 레벨 {1}".format(u"O" if ok1 and ok2 else u"X", lv))
    P3 = [(752883.263, -181223.664), (756538.598, -181848.990), (757863.318, -182193.417),
          (759283.263, -182278.827)]
    L3 = [((752883.263, top), (759283.263, top)), ((752883.263, bot), (759283.263, bot))]
    L3 += [(P3[k], P3[k + 1]) for k in range(3)]
    pf3 = ns["build_bb_floor_profile"](L3)
    ok3 = not pf3.get("err") and pf3["n_slope"] == 3 and abs(
        ns["bb_floor_level"](pf3, 756538.598) + 181848.990) < 1e-6
    print(u"   {0}  꺾인 경사: 경사 3구간, 꺾인 점 레벨".format(u"O" if ok3 else u"X"))
    ok4 = bool(ns["build_bb_floor_profile"](L[:2]).get("err"))
    print(u"   {0}  바닥선 없으면 읽기 실패 사유".format(u"O" if ok4 else u"X"))
    return ok1 and ok2 and ok3 and ok4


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
    need = [u"def draw_section_stair(", u"def check_jack_range(", u"def check_lower_link(",
            u"def draw_slope_outline(", u"def solve_stair_jack_composition(", u"def wall_tie_conf(",
            u"def _pick_cad_line_points(", u"ys_v=tk.StringVar()"]
    miss = [s for s in need if s not in src]
    print(u"   {0}  쓰는 이름 모두 있음{1}".format(u"O" if not miss else u"X",
                                            u"" if not miss else u" (없음: " + u", ".join(miss) + u")"))
    ok = ok and not miss
    if ok:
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
        print(u"[중단] apply_stair_return_pair.py (패치 77) 까지 먼저 적용하세요.")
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
    print(u"[완료] 탭3 [B-B바닥] 으로 B-B 방향 바닥 경사 / 단차를 읽습니다 (보 + 슬래브).")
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
