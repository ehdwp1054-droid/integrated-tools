# -*- coding: utf-8 -*-
"""
apply_beam_side_spacing_input.py
[배치] 보 있는 단면: 보 좌 / 우 슬래브 X 간격을 직접 지정 (패치 68, 사용자 요청)

대상 : integrated.py (같은 폴더)
선행 : fix_slope_beam_height_read.py (패치 67)

[바뀌는 것]
  탭3 3행 끝에 [X간격 좌/우] 칸. 비우면 지금처럼 자동.
    "/914,609"   = 좌 자동, 우 914 + 609
    "1219,914/"  = 좌 1219 + 914, 우 자동
    "914,914/914,609" = 둘 다 지정
  간격은 보 쪽부터 바깥으로 (305 / 609 / 914 / 1219). 남는 길이 = 끝 여유.
  합이 구간 길이를 넘으면 그쪽은 자동 배치로 두고 알린다.
  끝 여유가 200 미만이거나 마지막 간격의 절반을 넘으면 탭3 상태 '주의' 로 알린다 (배치는 지정대로).
  적용: 일반 보 / 하부경사+보 / 상부경사+보 의 도면 / MGT / 엑셀 최대 수평재 / 미리보기 /
        탭3 상태 / [삼단면 자동계산]. 데크 / 계단실+보 는 지금 그대로.
  칸을 비우면 결과는 패치 전과 같다.

안전 : 자체테스트 -> 앵커 전수 확인(각 1곳) -> 자동 백업 -> 치환 ->
       py_compile -> 실패 시 원복
사용 : python apply_beam_side_spacing_input.py   (또는 더블클릭)
"""
import os
import sys
import shutil
import datetime
import py_compile

TARGET = "integrated.py"
GUARD = "def beam_sp_parse("
NEED = "# 보 하단 = 보 폭 구간 안의 수평선 (패치 67)"
ENCODINGS = ("utf-8", "cp949")

# ── A: 입력 해석 + calc_spacing_with_beam 인자 ──
A_OLD = u'''def calc_spacing_with_beam(ls, rs, beam_w, beam_gap, max_hl, beam_gap_r=None):
'''
A_NEW = u'''BEAM_SP_VARS = {}          # 단면 번호(0부터) -> 탭3 [X간격 좌/우] StringVar (입력창이 채운다)
_BEAM_SP_SAID = set()


def beam_sp_parse(raw):
    """
    탭3 [X간격 좌/우] -> (좌 목록 또는 None, 우 목록 또는 None) / 비었거나 잘못되면 None.
    "/914,609" = 좌 자동, 우 914 + 609 (보 쪽부터 바깥으로).
    """
    raw = u"{0}".format(raw or u"").strip()
    if not raw:
        return None
    try:
        if "/" not in raw:
            raise ValueError
        out = []
        for part in raw.split("/", 1):
            vals = [v for v in re.split(r"[,\\s]+", part.strip()) if v]
            if not vals:
                out.append(None)
                continue
            sp = [int(round(float(v))) for v in vals]
            if any(v not in SPACING for v in sp):
                raise ValueError
            out.append(sp)
    except Exception:
        if raw not in _BEAM_SP_SAID:
            _BEAM_SP_SAID.add(raw)
            print(u"[X간격 좌/우] '{0}' 을 읽지 못했습니다 (예: /914,609 = 우측 914+609). "
                  u"자동 배치로 둡니다.".format(raw))
        return None
    if out[0] is None and out[1] is None:
        return None
    return (out[0], out[1])


def beam_sp_user(db=None, idx=None):
    """단면 db 의 'sp_lr' (실행) 또는 탭3 칸(idx, 미리보기 / 상태) 의 지정 간격."""
    if db is not None:
        return beam_sp_parse(db.get("sp_lr"))
    _v = BEAM_SP_VARS.get(idx)
    return beam_sp_parse(_v.get() if _v is not None else u"")


def calc_spacing_with_beam(ls, rs, beam_w, beam_gap, max_hl, beam_gap_r=None, sp_user=None):
'''

# ── B: 지정 간격 적용 (자동 배치 결과를 덮어씀) ──
B_OLD = u'''    left_positions = []
'''
B_NEW = u'''    # 탭3 [X간격 좌/우] 지정 (패치 68). 합이 구간보다 길면 그쪽은 자동 그대로.
    if sp_user:
        for _k, _len in ((0, left_length), (1, right_length)):
            _u = sp_user[_k]
            if not _u:
                continue
            _g = _len - sum(_u)
            if _g < -0.5:
                _msg = u"[X간격 좌/우] {0} {1} 합 {2} 이 구간 {3:.0f} 보다 깁니다 - 자동 배치로 둡니다.".format(
                    u"좌" if _k == 0 else u"우", u"+".join(str(v) for v in _u), sum(_u), _len)
                if _msg not in _BEAM_SP_SAID:
                    _BEAM_SP_SAID.add(_msg)
                    print(_msg)
                continue
            if _k == 0:
                left_gap, left_spacings = max(_g, 0.0), list(_u)
            else:
                right_gap, right_spacings = max(_g, 0.0), list(_u)

    left_positions = []
'''

C1_OLD = u'''        beam_result = calc_spacing_with_beam(ls,rs,beam_w,beam_gap,hl,beam_gap_r=beam_gap_r)
'''
C1_NEW = u'''        beam_result = calc_spacing_with_beam(ls,rs,beam_w,beam_gap,hl,beam_gap_r=beam_gap_r,
                                             sp_user=(None if is_deck else beam_sp_user(db)))
'''

C2_OLD = u'''            br = calc_spacing_with_beam(ls, rs, beam_w, beam_gap, hl, beam_gap_r=beam_gap_r)
'''
C2_NEW = u'''            br = calc_spacing_with_beam(ls, rs, beam_w, beam_gap, hl, beam_gap_r=beam_gap_r,
                                        sp_user=(None if db.get("is_deck") else beam_sp_user(db)))
'''

C3_OLD = u'''    beam_result = calc_spacing_with_beam(ls, rs, beam_w, beam_gap, hl,
                                         beam_gap_r=beam_gap_r)
'''
C3_NEW = u'''    beam_result = calc_spacing_with_beam(ls, rs, beam_w, beam_gap, hl,
                                         beam_gap_r=beam_gap_r,
                                         sp_user=beam_sp_user(db))
'''

C4_OLD = u'''    br = calc_spacing_with_beam(ls, rs, bw, bg, hl, beam_gap_r=bgr)
    if br[0] is None:
        return {"ok": False, "msg": u"X 배치 실패 (LS {0:.0f} / RS {1:.0f} / 보폭 {2:.0f} / "
'''
C4_NEW = u'''    br = calc_spacing_with_beam(ls, rs, bw, bg, hl, beam_gap_r=bgr,
                                sp_user=beam_sp_user(db))
    if br[0] is None:
        return {"ok": False, "msg": u"X 배치 실패 (LS {0:.0f} / RS {1:.0f} / 보폭 {2:.0f} / "
'''

C5_OLD = u'''            br = calc_spacing_with_beam(ls, rs, beam_w, beam_gap, hl, beam_gap_r=_bgr)
'''
C5_NEW = u'''            br = calc_spacing_with_beam(ls, rs, beam_w, beam_gap, hl, beam_gap_r=_bgr,
                                        sp_user=(None if is_deck else beam_sp_user(idx=i)))
'''

C6_OLD = u'''                        _br2 = calc_spacing_with_beam(ls, _rs2, _bw2, _bg2, hl,
                                                      beam_gap_r=_bgr3)
'''
C6_NEW = u'''                        _br2 = calc_spacing_with_beam(ls, _rs2, _bw2, _bg2, hl,
                                                      beam_gap_r=_bgr3,
                                                      sp_user=beam_sp_user(idx=i))
'''

C7_OLD = u'''                            beam_gap_r=float(bgr_v.get().strip() or _bgv))
'''
C7_NEW = u'''                            beam_gap_r=float(bgr_v.get().strip() or _bgv),
                            sp_user=beam_sp_user(idx=i))
'''

C8_OLD = u'''                _br = calc_spacing_with_beam(ls, _rs4, _bw4, _bg4, hl,
                                             beam_gap_r=_bgr4)
                if _br[0] is None:
                    return "bad", u"X 배치 실패 (LS/RS/보폭/gap)"
                if not is_deck:
                    w += _sp_warn(list(_br[3] or []), u"X좌")
                    w += _sp_warn(list(_br[4] or []), u"X우")
'''
C8_NEW = u'''                _spu4 = None if is_deck else beam_sp_user(idx=i)
                _br = calc_spacing_with_beam(ls, _rs4, _bw4, _bg4, hl,
                                             beam_gap_r=_bgr4, sp_user=_spu4)
                if _br[0] is None:
                    return "bad", u"X 배치 실패 (LS/RS/보폭/gap)"
                if not is_deck:
                    w += _sp_warn(list(_br[3] or []), u"X좌")
                    w += _sp_warn(list(_br[4] or []), u"X우")
                if _spu4:
                    # 지정 간격: 안 들어갔거나 끝 여유가 규칙 밖이면 알린다
                    for _k4, _nm4, _sp4, _g4 in ((0, u"X좌", _br[3], _br[0]),
                                                 (1, u"X우", _br[4], _br[5])):
                        _u4 = _spu4[_k4]
                        if not _u4:
                            continue
                        if list(_sp4 or []) != list(_u4):
                            w.append(u"{0} 지정 간격이 길어 자동".format(_nm4))
                        elif not check_gap(_g4, _u4[-1]):
                            w.append(u"{0} 끝 여유 {1:.0f}".format(_nm4, _g4))
'''

C9_OLD = u'''                beam_result=calc_spacing_with_beam(ls,rs,beam_w,beam_gap,hl,beam_gap_r=_bgr2)
'''
C9_NEW = u'''                beam_result=calc_spacing_with_beam(ls,rs,beam_w,beam_gap,hl,beam_gap_r=_bgr2,
                                                   sp_user=(None if is_deck else beam_sp_user(idx=i)))
'''

C10_OLD = u'''                        "jack_user": jack_user, "is_deck": is_deck})
'''
C10_NEW = u'''                        "jack_user": jack_user, "is_deck": is_deck,
                        "sp_lr": (BEAM_SP_VARS[i].get() if i in BEAM_SP_VARS else u"")})
'''

# ── D: 탭3 칸 ──
D_OLD = u'''        dark_entry(tab3, textvariable=stlr_vars[i], width=9).grid(row=_r3, column=14, padx=3, pady=2)
'''
D_NEW = u'''        dark_entry(tab3, textvariable=stlr_vars[i], width=9).grid(row=_r3, column=14, padx=3, pady=2)
        # ── 보 좌 / 우 슬래브 X 간격 직접 지정 (보 쪽부터, 예 /914,609). 비우면 자동 ──
        BEAM_SP_VARS[i] = tk.StringVar(value=u"")
        dark_label(tab3, text=u"X간격 좌/우").grid(row=_rh3, column=15, padx=3, pady=2)
        dark_entry(tab3, textvariable=BEAM_SP_VARS[i], width=12).grid(row=_r3, column=15, padx=3, pady=2)
'''

# ── E: 실행 db ──
E_OLD = u'''                "st_lr":(stlr_vars[i].get().strip() if stlr_vars[i] else "")}
'''
E_NEW = u'''                "st_lr":(stlr_vars[i].get().strip() if stlr_vars[i] else ""),
                "sp_lr":(BEAM_SP_VARS[i].get().strip() if i in BEAM_SP_VARS else "")}
'''

# ── F: 칸이 바뀌면 탭3 상태 다시 ──
F_OLD = u'''        _uv = upslope_vars[_i] if _i < len(upslope_vars) else None
'''
F_NEW = u'''        if _i in BEAM_SP_VARS:
            try:
                BEAM_SP_VARS[_i].trace_add("write", _schedule_status)
            except Exception:
                pass
        _uv = upslope_vars[_i] if _i < len(upslope_vars) else None
'''

PATCHES = [
    (u"A 입력 해석 / 인자", A_OLD, A_NEW),
    (u"B 지정 간격 적용", B_OLD, B_NEW),
    (u"C1 도면 일반 보", C1_OLD, C1_NEW),
    (u"C2 엑셀 최대 수평재", C2_OLD, C2_NEW),
    (u"C3 하부경사+보", C3_OLD, C3_NEW),
    (u"C4 상부경사+보", C4_OLD, C4_NEW),
    (u"C5 미리보기", C5_OLD, C5_NEW),
    (u"C6 미리보기 경사", C6_OLD, C6_NEW),
    (u"C7 상태 경사", C7_OLD, C7_NEW),
    (u"C8 상태 배치", C8_OLD, C8_NEW),
    (u"C9 삼단면 자동계산", C9_OLD, C9_NEW),
    (u"C10 상태 상부경사+보", C10_OLD, C10_NEW),
    (u"D 탭3 칸", D_OLD, D_NEW),
    (u"E 실행 값", E_OLD, E_NEW),
    (u"F 상태 갱신", F_OLD, F_NEW),
]


def selftest():
    print(u"[자체테스트]")
    ok = True
    pad = lambda n, k: u"\n".join((u" " * k + l if l.strip() else l) for l in n.split(u"\n"))
    wrap = {
        u"A": lambda n: n + u"    pass\n",
        u"B": lambda n: u"def f(sp_user, left_length, right_length):\n" + n,
        u"C1": lambda n: u"def f():\n    if 1:\n" + n,
        u"C2": lambda n: u"def f():\n    if 1:\n        if 1:\n" + n,
        u"C3": lambda n: u"def f():\n" + n,
        u"C4": lambda n: u"def f():\n" + n + u"            u\"x\"}\n",
        u"C5": lambda n: u"def f():\n    if 1:\n        if 1:\n" + n,
        u"C6": lambda n: u"def f():\n    if 1:\n     if 1:\n      if 1:\n       if 1:\n" + n,
        u"C7": lambda n: u"def f():\n    if 1:\n     if 1:\n      if 1:\n       if 1:\n"
                         u"                        _br3 = calc_spacing_with_beam(\n" + n,
        u"C8": lambda n: u"def f():\n    if 1:\n        if 1:\n            if 1:\n" + n,
        u"C9": lambda n: u"def f():\n    if 1:\n        if 1:\n            if 1:\n" + n,
        u"C10": lambda n: u"def f():\n    if 1:\n        if 1:\n            if 1:\n"
                          u"                    return g({\n" + n,
        u"D": lambda n: u"def f():\n    if 1:\n" + n,
        u"E": lambda n: u"def f():\n    if 1:\n            x = {\n" + n,
        u"F": lambda n: u"def f():\n    for _i in []:\n" + n,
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
    import re as _re
    ns = {"re": _re, "SPACING": [305, 609, 914, 1219]}
    exec(A_NEW + u"    pass\n", ns)
    p = ns["beam_sp_parse"]
    cases = [(u"", None), (u"/914,609", (None, [914, 609])), (u"1219 914/", ([1219, 914], None)),
             (u"914,914/914,609", ([914, 914], [914, 609])), (u"914,609", None),
             (u"/900", None), (u"/", None)]
    for raw, want in cases:
        got = p(raw)
        if got != want:
            print(u"   X  해석 {0!r} -> {1}".format(raw, got)); ok = False
    ns2 = {}
    exec(u"def f(sp_user, left_length, right_length):\n"
         u"    left_gap, left_spacings = 383.0, [1219, 914]\n"
         u"    right_gap, right_spacings = 541.7, [1219]\n" + B_NEW
         + u"    return left_gap, left_spacings, right_gap, right_spacings\n",
         {"_BEAM_SP_SAID": set()}, ns2)
    f = ns2["f"]
    got = f((None, [914, 609]), 2516.0, 1760.732)
    if got[1] != [1219, 914] or got[3] != [914, 609] or abs(got[2] - 237.732) > 1e-6:
        print(u"   X  우측 914+609 {0}".format(got)); ok = False
    got = f((None, [1219, 1219]), 2516.0, 1760.732)
    if got[3] != [1219] or abs(got[2] - 541.7) > 1e-6:
        print(u"   X  길이 초과면 자동 {0}".format(got)); ok = False
    if ok:
        print(u"   O  해석 7건 / 우측 914+609 끝 여유 237.7 / 길이 초과면 자동")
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
        print(u"[중단] fix_slope_beam_height_read.py (패치 67) 까지 먼저 적용하세요.")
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
    print(u"[완료] 탭3 [X간격 좌/우] - 보 옆 슬래브 X 간격을 직접 정할 수 있습니다.")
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
