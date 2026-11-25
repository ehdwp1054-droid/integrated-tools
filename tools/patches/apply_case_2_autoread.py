# -*- coding: utf-8 -*-
"""
apply_case_2_autoread.py
[케이스 정리 2단계 1차] 단면읽기 하나로 케이스 자동 판별 (패치 42)

대상 : integrated.py (같은 폴더)
선행 : apply_case_1_core.py 까지 적용본 (패치 1~41)

[바뀌는 것]
  탭3 [단면읽기] 하나로 단면 전체(바닥 + 슬래브 + 보)를 한 번 선택하면
  케이스를 판별하고, 그 케이스에 맞는 기존 읽기를 같은 선으로 대신 돌린다.
    계단 (같은 단높이·폭 디딤판 3단 이상)       -> 기존 [A-A읽기]   (계단실)
    계단 + 보                                    -> [계단실+보] 창을 연다
    바닥 외곽에 경사선                            -> 기존 [하부읽기](바닥선만) + [단면읽기]
    위쪽에 경사선                                 -> 기존 [상부읽기]
    평탄                                          -> 기존 [단면읽기] (보 유무 판정 그대로)
    위·아래 둘 다 경사                            -> '아직 미지원' 안내
  칸 채우는 동작은 기존 읽기 함수를 그대로 쓴다 (같은 선을 넘겨줄 뿐).
  결과 창은 하나로 모아 '판별: 케이스 / 근거' 를 먼저 보여준다.
  탭3 3행에 '케이스' 표시칸 추가 (체크박스 상태에서 자동 갱신).
  [하부읽기] [상부읽기] [A-A읽기] 버튼은 화면에서 숨긴다 (기능은 단면읽기가 대신).
  [B-B읽기](계단 두 번째 단면) / [평면읽기] / 체크박스는 그대로.
  숨긴 버튼을 가리키던 안내문은 [단면읽기] 로 바꿔 보여준다.
  덤: 아래 상태줄 투명도 안내를 'Alt + 휠' 로 (패치 40 반영).
  CASE_AUTO_READ = False 로 하면 예전 화면 / 동작으로 돌아간다.

안전 : 자체테스트 -> 앵커 전수 확인(각 1곳) -> 자동 백업 -> 치환 ->
       py_compile -> 실패 시 원복
사용 : python apply_case_2_autoread.py   (또는 더블클릭)
"""
import os
import sys
import shutil
import datetime
import py_compile

TARGET = "integrated.py"
GUARD = "def classify_section_lines("
NEED = "def section_case("
ENCODINGS = ("utf-8", "cp949")

# ── A: 판별기 + 선 미리넣기 (공통 선택 함수 앞) ──
CORE = u'''# ============================================================
# 단면읽기 하나로 케이스 판별 (케이스 2단계)
# ============================================================
CASE_AUTO_READ = True        # False 면 예전처럼 읽기 버튼을 따로 쓴다
_PICK_PRESET = []            # 미리 넣은 선 (있으면 화면 선택 대신 이걸 쓴다)


def classify_section_lines(line_pairs, tol=1.0):
    """
    단면 전체 선(바닥 + 슬래브 + 보)에서 케이스를 판별한다 (ZWCAD 불필요).
    반환: {"case": 케이스키, "why": 근거, "floor": 바닥선(하부경사용)}
          또는 {"error": 사유}
    판별 순서: 계단 -> 경사(위 / 아래) -> 평탄. 보 유무는 케이스별 기존 판정을 쓴다.
    데크는 선 모양이 보와 같아 판별하지 않는다 (탭1 데크 체크로 정한다).
    """
    from collections import Counter
    lp = list(line_pairs or [])
    segs = []
    for (x1, y1), (x2, y2) in lp:
        if abs(x2 - x1) < tol:
            continue                                   # 수직선은 판별에 안 쓴다
        segs.append(((x1, y1), (x2, y2)) if x1 <= x2 else ((x2, y2), (x1, y1)))
    if len(segs) < 2:
        return {"error": u"선을 2개 이상 읽지 못했습니다.\\n"
                         u"바닥선 / 슬래브선 / 보 외곽을 함께 선택하세요."}

    def _yat(s, x):
        (ax, ay), (bx, by) = s
        return ay if bx - ax < 1e-9 else ay + (by - ay) * (x - ax) / (bx - ax)

    def _is_slope(s):
        return abs(s[1][1] - s[0][1]) > tol

    # 1) 계단: 상부 슬래브 전폭선을 뺀 수평선에서 '같은 단높이 + 같은 디딤판' 3단 이상
    rest, _stop, _sbot, _fw, _nc = split_stair_top_lines(lp)
    sp = build_stair_profile(rest)
    if sp is not None and sp["N"] >= 3:
        _hs = [b - a for a, b, _y in sp["seg"]]
        _n_t = Counter(round(v, 0) for v in _hs).most_common(1)[0][1]
        _ds = []
        for k in range(len(sp["seg"]) - 1):
            d = abs(sp["seg"][k + 1][2] - sp["seg"][k][2])
            if d > tol:
                _ds.append(round(d, 0))
        _n_r = Counter(_ds).most_common(1)[0][1] if _ds else 0
        if _n_r >= 3 and _n_t >= 3:
            _r2, _st2, _sb2, _fw2 = stair_beam_split_slab(lp)
            beam = stair_beam_find_beam(lp, _sb2) if _sb2 is not None else None
            why = u"바닥: 계단 (단높이 {0:.0f} x {1}단, 디딤판 {2:.0f})".format(
                sp["R"], sp["N"], sp["T"])
            if beam:
                return {"case": "sb", "why": why + u" / 보: 있음 (폭 {0:.0f})".format(
                    beam[1] - beam[0])}
            return {"case": "stair", "why": why + u" / 보: 없음"}

    # 2) 바닥 = 아래쪽 외곽선 (각 선 가운데에서 가장 낮은 선)
    floor = []; upper = []
    for s in segs:
        xm = (s[0][0] + s[1][0]) / 2.0
        ymin = min(_yat(t, xm) for t in segs if t[0][0] - tol <= xm <= t[1][0] + tol)
        (floor if _yat(s, xm) <= ymin + tol else upper).append(s)
    fl_sl = [s for s in floor if _is_slope(s)]
    up_sl = [s for s in upper if _is_slope(s)]

    if fl_sl and up_sl:
        return {"error": u"바닥과 슬래브가 둘 다 경사로 보입니다.\\n"
                         u"상부 + 하부 경사 동시는 아직 지원하지 않습니다."}
    if up_sl:
        info = build_upslope_info(lp)
        if info.get("error"):
            return {"error": info["error"]}
        why = u"위: 경사 (낙차 {0:.0f}, 높은쪽 {1}) / 바닥: 평탄".format(info["drop"], info["high"])
        if info.get("has_beam"):
            return {"case": "upslope_beam", "why": why + u" / 보: 있음"}
        return {"case": "upslope", "why": why + u" / 보: 없음"}
    if fl_sl:
        fl = [(a, b) for a, b in floor]
        prof = build_slope_profile(fl)
        ex = []
        for _a, _ya, _b, _yb in (prof["seg"] if prof else []):
            ex.append(_a); ex.append(_b)
        try:
            geo = build_section_geometry(lp, exclude_xs=ex)
        except Exception:
            geo = None
        has_b = bool(geo and not geo.get("error") and geo.get("has_beam"))
        why = u"바닥: 경사 (경사 {0}구간 / 수평 {1}구간) / 위: 평탄".format(
            prof["n_slope"] if prof else len(fl_sl), prof["n_flat"] if prof else 0)
        return {"case": "slope_beam" if has_b else "slope", "floor": fl,
                "why": why + (u" / 보: 있음" if has_b else u" / 보: 없음")}

    # 3) 평탄 - 기존 단면읽기 판정
    geo = build_section_geometry(lp)
    if geo is None:
        return {"error": u"단면 치수를 읽지 못했습니다.\\n"
                         u"바닥선 / 슬래브 / 보 외곽을 선택했는지 확인하세요."}
    if geo.get("error"):
        return {"error": geo["error"]}
    return {"case": "beam" if geo["has_beam"] else "slab",
            "why": u"바닥: 평탄 / 위: 평탄 / 보: {0}".format(
                u"있음" if geo["has_beam"] else u"없음")}


def case_read_name(kind):
    """안내문에 쓸 읽기 버튼 이름. 자동 판별이면 모두 [단면읽기]."""
    if CASE_AUTO_READ:
        return u"[단면읽기]"
    return {"slope": u"[하부읽기]", "up": u"[상부읽기]"}.get(kind, u"[단면읽기]")


class _MBCollect(object):
    """읽기 함수들의 '완료' 창을 모아 한 번에 보여주기 위한 대리 messagebox."""
    def __init__(self, real):
        self.real = real
        self.info = []

    def showinfo(self, title=None, message=None, **kw):
        self.info.append(u"[{0}]\\n{1}".format(title or u"", message or u""))
        return "ok"

    def __getattr__(self, name):
        return getattr(self.real, name)


def run_reads_with_lines(steps):
    """
    steps: [(호출할 함수, 넘길 선), ...]. 각 함수 안의 화면 선택을 그 선으로 대신한다.
    반환: 모은 완료 메시지 목록. 경고 / 오류 창은 그대로 뜬다.
    """
    global messagebox
    real = messagebox
    col = _MBCollect(real)
    messagebox = col
    try:
        for fn, lines in steps:
            del _PICK_PRESET[:]
            _PICK_PRESET.append(list(lines))
            fn()
    finally:
        del _PICK_PRESET[:]
        messagebox = real
    return col.info


'''

A_OLD = u'''def _pick_cad_line_points():
'''
A_NEW = CORE + A_OLD

B_OLD = u'''    선분 리스트, all_points는 모든 끝점을 펼친 리스트. 실패/취소 시 (None, None).
    """
'''
B_NEW = B_OLD + u'''    if _PICK_PRESET:                       # 단면읽기 자동 판별이 미리 넣은 선
        _lp = _PICK_PRESET.pop(0)
        return _lp, [p for _pair in _lp for p in _pair]
'''

C_OLD = u'''        sec_read_btn = dark_button(
            tab3, text=u"단면읽기",
            command=_make_read_section(ls_v, rs_v, bw_v, bh_v, has_v,
                                       sv[0], sv[1], sv[2], sv[3],
                                       slope_profiles[i]),
            width=9, color="#2ea86e")
'''
C_NEW = u'''        _sec_click = _make_read_section(ls_v, rs_v, bw_v, bh_v, has_v,
                                        sv[0], sv[1], sv[2], sv[3],
                                        slope_profiles[i])
        sec_read_btn = dark_button(
            tab3, text=u"단면읽기",
            command=_sec_click,
            width=9, color="#2ea86e")
'''

D_OLD = u'''        dark_button(tab3, text=u"상부읽기",
                    command=_make_read_upslope(_ups["on"], _ups["drop"],
                                               _ups["dir"], ls_v, sv[0], sv[3],
                                               has_v, _sb_tabvars),
                    width=9, color="#7a4fa8").grid(row=_r3, column=3,
                                                   padx=3, pady=2)
'''
D_NEW = u'''        _ups_read_btn = dark_button(tab3, text=u"상부읽기",
                    command=_make_read_upslope(_ups["on"], _ups["drop"],
                                               _ups["dir"], ls_v, sv[0], sv[3],
                                               has_v, _sb_tabvars),
                    width=9, color="#7a4fa8")
        _ups_read_btn.grid(row=_r3, column=3, padx=3, pady=2)
'''

E_OLD = u'''        # 역방향 배타: 계단실/하부경사를 켜면 상부경사를 끈다.
'''
E_NEW = u'''        # ── 케이스 표시 + 단면읽기 자동 판별 (케이스 2단계) ──
        _case_v = tk.StringVar(value=u"-")
        dark_label(tab3, text=u"케이스").grid(row=_rh3, column=9, columnspan=3,
                                             padx=3, pady=2)
        tk.Label(tab3, textvariable=_case_v, width=16, bg=DK_BG3, fg=DK_GREEN,
                 font=(u"맑은 고딕", 9, "bold"), relief=tk.FLAT, bd=1,
                 anchor="w").grid(row=_r3, column=9, columnspan=3, padx=3,
                                  pady=2, sticky="w")

        def _make_case_sync(_i, _has, _deck, _st, _sl, _up, _cv):
            def sync(*a):
                try:
                    _d = bool(_deck.get())
                    db = {"sb_mode": bool(sb_boxes[_i].get("on")),
                          "stair_mode": bool(_st.get()), "slope_mode": bool(_sl.get()),
                          "upslope_mode": bool(_up.get()), "is_deck": _d,
                          "has_beam": True if _d else bool(_has.get())}
                    _t = SECTION_CASE_NAME[section_case(db)]
                    if _cv.get() != _t:
                        _cv.set(_t)
                except Exception:
                    pass
            return sync
        _case_sync = _make_case_sync(i, has_v, bv, stair_v, slope_v, _ups["on"], _case_v)
        for _tv in (has_v, bv, stair_v, slope_v, _ups["on"]):
            _tv.trace_add("write", _case_sync)
        _case_sync()

        def _make_case_poll(_w, _f):
            def poll():          # 계단실+보 창은 체크 변수가 없어 가끔 다시 본다
                try:
                    _f()
                    _w.after(800, poll)
                except Exception:
                    pass
            return poll
        tab3.after(800, _make_case_poll(tab3, _case_sync))

        def _make_auto_read(_i, _sec, _slope_btn, _aa_btn, _ups_btn, _sb_btn, _sync, _cv):
            def on_click():
                lp, _pts = _pick_cad_line_points()
                if lp is None:
                    return
                r = classify_section_lines(lp)
                if r.get("error"):
                    messagebox.showwarning(u"단면읽기", r["error"])
                    return
                c = r["case"]
                name = SECTION_CASE_NAME.get(c, c)
                if c == "sb":
                    messagebox.showinfo(
                        u"단면읽기 - " + name,
                        u"판별: {0}\\n근거: {1}\\n\\n[계단실+보] 창에서 A-A / B-B 를 "
                        u"읽어주세요.".format(name, r["why"]))
                    _sb_btn.invoke()
                    _sync()
                    return
                if c in ("slope", "slope_beam"):
                    steps = [(_slope_btn.invoke, r["floor"]), (_sec, lp)]
                elif c in ("upslope", "upslope_beam"):
                    steps = [(_ups_btn.invoke, lp)]
                elif c == "stair":
                    steps = [(_aa_btn.invoke, lp)]
                else:
                    steps = [(_sec, lp)]
                msgs = run_reads_with_lines(steps)
                # 자동 판별에선 '[하부읽기] 먼저' 안내가 필요 없다 (이미 바닥을 판별함)
                msgs = [x.replace(u"\\n\\n※ 하부 경사 단면이라면 [하부읽기] 를 먼저 하고 "
                                  u"다시 읽어주세요.\\n경사 꺾임점이 보로 오인될 수 있습니다.", u"")
                        for x in msgs]
                _sync()
                _now = _cv.get()
                _warn = u""
                if _now and _now != name:
                    _warn = u"\\n※ 입력칸 케이스는 '{0}' 입니다. 확인하세요.".format(_now)
                messagebox.showinfo(
                    u"단면읽기 - " + name,
                    u"판별: {0}\\n근거: {1}{2}\\n\\n{3}".format(
                        name, r["why"], _warn, u"\\n\\n".join(msgs)))
            return on_click

        if CASE_AUTO_READ:
            sec_read_btn.config(command=_make_auto_read(
                i, _sec_click, slope_read_btn, stair_read_btn, _ups_read_btn,
                sb_btn, _case_sync, _case_v))
            for _hb in (slope_read_btn, stair_read_btn, _ups_read_btn):
                try:                    # 바로 위 같은 이름 제목 글자도 숨긴다
                    _gi = _hb.grid_info()
                    for _hw in tab3.grid_slaves(row=int(_gi["row"]) - 1,
                                                column=int(_gi["column"])):
                        if _hw.cget("text") == _hb.cget("text"):
                            _hw.grid_remove()
                except Exception:
                    pass
                _hb.grid_remove()       # 기능은 단면읽기가 대신 (숨겨도 invoke 됨)

        # 역방향 배타: 계단실/하부경사를 켜면 상부경사를 끈다.
'''


F_OLD = u'''    tk.Label(_sb, text=u"투명도  Ctrl+Alt+Z / X  ·  원래대로 Ctrl+Alt+A", bg=CAD["status"],'''
F_NEW = u'''    tk.Label(_sb, text=(u"투명도  Alt + 휠  ·  원래대로 Alt + 휠 클릭" if OPH_WHEEL
                        else u"투명도  Ctrl+Alt+Z / X  ·  원래대로 Ctrl+Alt+A"), bg=CAD["status"],'''

G1_OLD = u'''                         u"[하부읽기] 로 바닥선을 읽어야 합니다 "'''
G1_NEW = u'''                         case_read_name("slope") + u" 로 바닥선을 읽어야 합니다 "'''
G2_OLD = u'''                return "bad", u"[하부읽기] 필요"'''
G2_NEW = u'''                return "bad", case_read_name("slope") + u" 필요"'''
G3_OLD = u'''        return {"ok": False, "msg": u"보폭 / 보높이를 입력하세요 ([상부읽기] 로 읽으면 자동)."}'''
G3_NEW = u'''        return {"ok": False, "msg": u"보폭 / 보높이를 입력하세요 ({0} 로 읽으면 자동).".format(
            case_read_name("up"))}'''
G4_OLD = u'''        print(u"[경사] 프로파일이 없습니다. [하부읽기] 로 바닥선을 읽어주세요.")'''
G4_NEW = u'''        print(u"[경사] 프로파일이 없습니다. {0} 로 바닥선을 읽어주세요.".format(
            case_read_name("slope")))'''

PATCHES = [
    (u"A 판별기 + 선 미리넣기", A_OLD, A_NEW),
    (u"B 공통 선택 함수 훅", B_OLD, B_NEW),
    (u"C 단면읽기 원래 동작 보관", C_OLD, C_NEW),
    (u"D 상부읽기 버튼 이름 붙이기", D_OLD, D_NEW),
    (u"E 케이스 표시 + 자동 판별 연결", E_OLD, E_NEW),
    (u"F 상태줄 투명도 안내 (Alt + 휠)", F_OLD, F_NEW),
    (u"G1 배치표 안내문", G1_OLD, G1_NEW),
    (u"G2 탭3 상태 안내문", G2_OLD, G2_NEW),
    (u"G3 상부경사+보 안내문", G3_OLD, G3_NEW),
    (u"G4 하부경사 안내문", G4_OLD, G4_NEW),
]


def selftest():
    print(u"[자체테스트]")
    ok = True
    import textwrap
    for name, _o, new in PATCHES:
        if name.startswith(u"A"):
            frag = new + u"    pass\n"
        elif name.startswith(u"B"):
            frag = u'def f():\n    """\n' + new + u"    pass\n"
        elif name.startswith(u"F"):
            frag = u"f(" + new.split(u"tk.Label(", 1)[1] + u" x=1)\n"
        elif name.startswith(u"G1"):
            frag = u"x = (\n" + new + u"\n)\n"
        elif name.startswith(u"G"):
            frag = u"def f():\n    if 1:\n" + new + u"\n"
        else:
            frag = u"def f():\n    for i in []:\n" + new + u"        pass\n"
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
        print(u"[중단] apply_case_1_core.py 까지 먼저 적용하세요.")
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
    print(u"[완료] 탭3 [단면읽기] 하나로 케이스를 판별해 읽습니다.")
    print(u"       (예전 방식: integrated.py 의 CASE_AUTO_READ = False)")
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
