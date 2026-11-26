# -*- coding: utf-8 -*-
"""
apply_case_3_picker.py
[케이스 정리 2단계 2차] 탭3 '케이스' 칸에서 케이스를 고른다 (패치 48)

대상 : integrated.py (같은 폴더)
선행 : 패치 1~47 적용본 (fix_stair_outline_dims)

[바뀌는 것]
  탭3 3행 '케이스' 표시칸 -> 고르는 칸(콤보상자). 고르면 section_case_flags() 대로
  계단실 / 하부경사 / 상부경사 / 데크(탭1) / 보유무 체크가 한 번에 맞춰진다.
  '계단실+보' 를 고르면 [계단실+보] 창을 연다 (창에서 적용해야 켜진다).
  단면읽기 자동 판별 결과도 지금처럼 이 칸에 표시된다.
  CASE_AUTO_READ = True 면 계단실 / 하부경사 / 상부경사 체크박스와 그 제목은 숨긴다
  (변수 / 입력칸 / 계산은 그대로). 보유무(탭3) / 데크(탭1) 체크는 남긴다.
  도면 / MGT / 엑셀 계산은 바뀌지 않는다.

안전 : 자체테스트 -> 앵커 전수 확인(각 1곳) -> 자동 백업 -> 치환 ->
       py_compile -> 실패 시 원복
사용 : python apply_case_3_picker.py   (또는 더블클릭)
"""
import os
import sys
import shutil
import datetime
import py_compile

TARGET = "integrated.py"
GUARD = "def _make_case_pick("
NEED = u"# 오프셋은 floor_levels 에 이미 들어 있다"
ENCODINGS = ("utf-8", "cp949")

# ── A: 콤보상자 색 (다크) ──
A_OLD = u"""    style.configure('TFrame', background=DK_BG2)
"""
A_NEW = u"""    style.configure('TFrame', background=DK_BG2)
    style.configure('TCombobox', fieldbackground=DK_BG3, background=DK_BG3,
                    foreground=DK_GREEN, arrowcolor=DK_FG)
    style.map('TCombobox', fieldbackground=[('readonly', DK_BG3)],
              foreground=[('readonly', DK_GREEN)])
"""

# ── B: 상부경사 체크박스를 이름으로 잡아 둔다 (숨기려고) ──
B_OLD = u"""        dark_check(tab3, variable=_ups["on"], command=_ups_toggle).grid(
            row=_r3, column=0, padx=3, pady=2)
"""
B_NEW = u"""        ups_cb = dark_check(tab3, variable=_ups["on"], command=_ups_toggle)
        ups_cb.grid(row=_r3, column=0, padx=3, pady=2)
"""

# ── C: 케이스 표시칸 -> 고르는 칸 ──
C_OLD = u"""        tk.Label(tab3, textvariable=_case_v, width=16, bg=DK_BG3, fg=DK_GREEN,
                 font=(u"맑은 고딕", 9, "bold"), relief=tk.FLAT, bd=1,
                 anchor="w").grid(row=_r3, column=9, columnspan=3, padx=3,
                                  pady=2, sticky="w")
"""
C_NEW = u"""        _case_cb = ttk.Combobox(tab3, textvariable=_case_v, width=14, state="readonly",
                                values=[_n for _k, _n in SECTION_CASES])
        _case_cb.grid(row=_r3, column=9, columnspan=3, padx=3, pady=2, sticky="w")
"""

# ── D: 고르면 체크(플래그)를 맞춘다 ──
D_OLD = u"""        _case_sync()

        def _make_case_poll("""
D_NEW = u"""        _case_sync()

        def _make_case_pick(_i, _cv, _has, _deck, _st, _sl, _up, _sbb, _ls, _sync):
            def pick(*a):
                _k = dict((_n, _c) for _c, _n in SECTION_CASES).get(_cv.get())
                if _k is None:
                    return
                if _k == "sb":           # 계단실+보는 창에서 읽고 적용해야 켜진다
                    _sbb.invoke()
                    _sync()
                    return
                sb_boxes[_i]["on"] = False
                f = section_case_flags(_k)
                # 끄는 것 먼저 (켜는 쪽 trace 가 다른 체크를 끄므로)
                for _v, _on in sorted(((_st, f["stair_mode"]), (_sl, f["slope_mode"]),
                                       (_up, f["upslope_mode"]), (_deck, f["is_deck"]),
                                       (_has, f["has_beam"])), key=lambda t: t[1]):
                    if bool(_v.get()) != _on:
                        _v.set(_on)
                _ls.set(_ls.get())       # 탭3 상태색 다시 판정
                _sync()
            return pick
        _case_cb.bind("<<ComboboxSelected>>", _make_case_pick(
            i, _case_v, has_v, bv, stair_v, slope_v, _ups["on"], sb_btn, ls_v, _case_sync))

        def _make_case_poll("""

# ── E: 케이스 칸으로 고르므로 모드 체크박스와 제목은 숨긴다 ──
E_OLD = u"""                _hb.grid_remove()       # 기능은 단면읽기가 대신 (숨겨도 invoke 됨)
"""
E_NEW = u"""                _hb.grid_remove()       # 기능은 단면읽기가 대신 (숨겨도 invoke 됨)
            # 케이스는 '케이스' 칸에서 고른다 (체크 변수는 그대로 쓴다)
            for _cb, _r, _c, _t in ((stair_cb, _rh2, 3, u"계단실"),
                                    (slope_cb, _rh2, 11, u"하부경사"),
                                    (ups_cb, _rh3, 0, u"상부경사")):
                for _hw in tab3.grid_slaves(row=_r, column=_c):
                    try:
                        if _hw.cget("text") == _t:
                            _hw.grid_remove()
                    except Exception:
                        pass
                _cb.grid_remove()
"""

PATCHES = [
    (u"A 콤보상자 색", A_OLD, A_NEW),
    (u"B 상부경사 체크 이름", B_OLD, B_NEW),
    (u"C 케이스 고르는 칸", C_OLD, C_NEW),
    (u"D 고르면 체크 맞춤", D_OLD, D_NEW),
    (u"E 모드 체크박스 숨김", E_OLD, E_NEW),
]


def selftest():
    print(u"[자체테스트]")
    ok = True
    for name, _o, new in PATCHES:
        if name.startswith(u"D"):
            frag = u"def f():\n    for i in []:\n" + new + u"x): pass\n"
        elif name.startswith(u"E"):
            frag = (u"def f():\n    if 1:\n            for _hb in []:\n" + new)
        elif name.startswith(u"A"):
            frag = u"def f():\n" + new
        else:
            frag = u"def f():\n    for i in []:\n" + new
        try:
            compile(frag, name, "exec")
            print(u"   O  {0} 문법".format(name))
        except SyntaxError as e:
            print(u"   X  {0} 문법: {1}".format(name, e)); ok = False

    # 동작: 고른 케이스 -> 플래그 -> 다시 판정하면 같은 케이스 (계단실+보 제외)
    cases = ["slab", "beam", "deck", "slope", "slope_beam", "slope_deck",
             "upslope", "upslope_beam", "stair"]
    for key in cases:
        f = _flags(key)
        db = dict(f)
        if _case(db) != key:
            print(u"   X  왕복 {0} -> {1}".format(key, _case(db))); ok = False
    if ok:
        print(u"   O  케이스 -> 플래그 -> 케이스 왕복 {0}개".format(len(cases)))
    print(u"\n   => {0}".format(u"통과" if ok else u"실패"))
    return ok


# selftest 용: integrated.py 의 section_case / section_case_flags 를 그대로 꺼내 쓴다
def _load_case_funcs():
    src, _enc = read_src(TARGET)
    ns = {}
    for name in ("def section_case(", "def section_case_flags("):
        a = src.index(name)
        b = src.index(u"\n\n\n", a)
        exec(src[a:b], ns)
    return ns["section_case"], ns["section_case_flags"]


def _case(db):
    return _CF[0](db)


def _flags(k):
    return _CF[1](k)


_CF = [None, None]


def read_src(path):
    for enc in ENCODINGS:
        try:
            with open(path, "r", encoding=enc) as f:
                return f.read(), enc
        except UnicodeDecodeError:
            continue
    raise IOError(u"인코딩을 판별하지 못했습니다: {0}".format(path))


def main():
    if not os.path.exists(TARGET):
        print(u"[중단] {0} 을 찾을 수 없습니다.".format(TARGET))
        return 1
    try:
        _CF[0], _CF[1] = _load_case_funcs()
    except Exception as e:
        print(u"[중단] section_case 를 찾지 못했습니다: {0}".format(e))
        return 1
    if not selftest():
        print(u"\n[중단] 자체테스트 실패 - 파일을 건드리지 않았습니다.")
        return 1
    print("")
    src, enc = read_src(TARGET)
    print(u"[대상] {0} ({1}, {2:,} chars)".format(TARGET, enc, len(src)))
    if GUARD in src:
        print(u"[건너뜀] 이미 적용되어 있습니다.")
        return 0
    if NEED not in src:
        print(u"[중단] fix_stair_outline_dims.py (패치 47) 까지 먼저 적용하세요.")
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
    print(u"[완료] 탭3 '케이스' 칸에서 케이스를 고릅니다.")
    print(u"       (체크박스 보이기: integrated.py 의 CASE_AUTO_READ = False)")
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
