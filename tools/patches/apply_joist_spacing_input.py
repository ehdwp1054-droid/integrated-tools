# -*- coding: utf-8 -*-
"""
apply_joist_spacing_input.py
[장선 간격 입력] 탭3 에서 단면마다 슬래브 / 보 하부 장선 간격을 적는다 (패치 60)

대상 : integrated.py (같은 폴더)
선행 : apply_beam_form_deck.py (패치 59)

[바뀌는 것]
  탭3 3행 끝(12 / 13열) 에 [장선(슬래브)] [장선(보)] 입력칸. 기본값 180 / 120 (지금과 같음).
  비우거나 50~1000 밖이면 기본값.
  슬래브 장선(js50) 180 간격이 박혀 있던 6곳 -> SLAB_JOIST_SP
    (단면 외곽: 보 있음 / 데크 / 보 없음, 계단실 상부선, 상부경사, 상부경사+보)
  보 하부 장선은 BEAM_FORM_JOIST_SP (가운데형 / 반간격형 중 많은 쪽 규칙 그대로).
  draw_dongbari 가 단면마다 joist_sp_apply(db) 로 두 값을 정한다.
  기본값이면 도면 / MGT / 엑셀은 지금과 같다 (장선은 도면 블록만, MGT 와 무관).

안전 : 자체테스트 -> 앵커 전수 확인(각 1곳) -> 자동 백업 -> 치환 ->
       py_compile -> 실패 시 원복
사용 : python apply_joist_spacing_input.py   (또는 더블클릭)
"""
import os
import sys
import shutil
import datetime
import py_compile

TARGET = "integrated.py"
GUARD = "def joist_sp_apply("
NEED = "BEAM_FORM_DECK"
ENCODINGS = ("utf-8", "cp949")

# ── A: 기본값 + 단면별 적용 함수 ──
A_OLD = u'''BEAM_FORM_JOIST_SP  = 120.0   # 장선 간격
'''
A_NEW = u'''BEAM_FORM_JOIST_SP  = 120.0   # 장선 간격
SLAB_JOIST_SP       = 180.0   # 슬래브 장선(js50) 간격 기본값 (탭3 [장선(슬래브)] 로 단면별 변경)
_JOIST_SP_DEFAULT = {}


def joist_sp_apply(db):
    """
    탭3 [장선(슬래브)] / [장선(보)] 값을 이번 단면 그리기에 쓴다.
    비우거나 숫자가 아니거나 50~1000 밖이면 기본값(처음 값: 180 / 120).
    """
    global SLAB_JOIST_SP, BEAM_FORM_JOIST_SP
    if not _JOIST_SP_DEFAULT:
        _JOIST_SP_DEFAULT["slab"] = SLAB_JOIST_SP
        _JOIST_SP_DEFAULT["beam"] = BEAM_FORM_JOIST_SP

    def _v(key, dflt):
        raw = str(db.get(key) or "").strip()
        if not raw:
            return dflt
        try:
            v = float(raw)
        except Exception:
            v = -1.0
        if 50.0 <= v <= 1000.0:
            return v
        print(u"[장선] {0} 값 '{1}' 은 50~1000 이 아니라 기본값 {2:g} 으로 그립니다.".format(
            key, raw, dflt))
        return dflt
    SLAB_JOIST_SP = _v("js_slab", _JOIST_SP_DEFAULT["slab"])
    BEAM_FORM_JOIST_SP = _v("js_beam", _JOIST_SP_DEFAULT["beam"])
    return SLAB_JOIST_SP, BEAM_FORM_JOIST_SP
'''

# ── B~G: 슬래브 장선 180 -> SLAB_JOIST_SP ──
B_OLD = u'''                pos=cx+180
                while pos<=x2: positions.append(pos); pos+=180
                pos=cx-180
                while pos>=x1: positions.append(pos); pos-=180
'''
B_NEW = u'''                pos=cx+SLAB_JOIST_SP
                while pos<=x2: positions.append(pos); pos+=SLAB_JOIST_SP
                pos=cx-SLAB_JOIST_SP
                while pos>=x1: positions.append(pos); pos-=SLAB_JOIST_SP
'''
_CC = u'''                pos=center_x+180
                while pos<=ox+length: positions.append(pos); pos+=180
                pos=center_x-180
                while pos>=ox: positions.append(pos); pos-=180
'''
_CN = (_CC.replace(u"+180", u"+SLAB_JOIST_SP").replace(u"-180", u"-SLAB_JOIST_SP")
       .replace(u"+=180", u"+=SLAB_JOIST_SP").replace(u"-=180", u"-=SLAB_JOIST_SP"))
C_OLD = u"                js_y=base_y-62; center_x=ox+length/2.0; positions=[center_x]\n" + _CC
C_NEW = u"                js_y=base_y-62; center_x=ox+length/2.0; positions=[center_x]\n" + _CN
D_OLD = u"                js_y=oy+height-slab_t-62; center_x=ox+length/2.0; positions=[center_x]\n" + _CC
D_NEW = u"                js_y=oy+height-slab_t-62; center_x=ox+length/2.0; positions=[center_x]\n" + _CN

E_OLD = u'''    pos = center_x + 180
    while pos <= ox + length:
        positions.append(pos); pos += 180
    pos = center_x - 180
    while pos >= ox:
        positions.append(pos); pos -= 180
'''
E_NEW = u'''    pos = center_x + SLAB_JOIST_SP
    while pos <= ox + length:
        positions.append(pos); pos += SLAB_JOIST_SP
    pos = center_x - SLAB_JOIST_SP
    while pos >= ox:
        positions.append(pos); pos -= SLAB_JOIST_SP
'''
F_OLD = u'''    # 수평 투영 스텝은 180 * cos 가 된다.
    _step = 180.0 * _cos
'''
F_NEW = u'''    # 수평 투영 스텝은 180 * cos 가 된다. (180 = SLAB_JOIST_SP, 탭3 에서 변경)
    _step = SLAB_JOIST_SP * _cos
'''
G_OLD = u'''    # 장선 - 구간마다 가운데부터 경사면 180 간격
    ang = math.atan2(y1 - y0, length)
    _step = 180.0 * _cos
'''
G_NEW = u'''    # 장선 - 구간마다 가운데부터 경사면 180 간격 (SLAB_JOIST_SP)
    ang = math.atan2(y1 - y0, length)
    _step = SLAB_JOIST_SP * _cos
'''

# ── H: 단면마다 적용 ──
H_OLD = u'''    del _SECSTAIR_BRACES[:]     # 상세 표시 ssb 용 가새 기록
    wall_tie_geom_reset()
'''
H_NEW = u'''    del _SECSTAIR_BRACES[:]     # 상세 표시 ssb 용 가새 기록
    joist_sp_apply(db)          # 탭3 장선 간격 (슬래브 / 보 하부)
    wall_tie_geom_reset()
'''

# ── I: 입력 변수 목록 ──
I_OLD = u'''    tab3_status_scan = [None] * total_qty
'''
I_NEW = u'''    tab3_status_scan = [None] * total_qty
    joist_vars = [None] * total_qty     # 단면별 (슬래브 장선, 보 하부 장선) StringVar
'''

# ── J: 탭3 3행 끝 입력칸 ──
J_OLD = u'''        _case_cb.grid(row=_r3, column=9, columnspan=3, padx=3, pady=2, sticky="w")
'''
J_NEW = u'''        _case_cb.grid(row=_r3, column=9, columnspan=3, padx=3, pady=2, sticky="w")

        # ── 장선 간격 (슬래브 / 보 하부). 기본값 그대로 두면 지금과 같다 ──
        _jsv = (tk.StringVar(value="{0:g}".format(SLAB_JOIST_SP)),
                tk.StringVar(value="{0:g}".format(BEAM_FORM_JOIST_SP)))
        joist_vars[i] = _jsv
        dark_label(tab3, text=u"장선(슬래브)").grid(row=_rh3, column=12, padx=3, pady=2)
        dark_entry(tab3, textvariable=_jsv[0], width=7).grid(row=_r3, column=12, padx=3, pady=2)
        dark_label(tab3, text=u"장선(보)").grid(row=_rh3, column=13, padx=3, pady=2)
        dark_entry(tab3, textvariable=_jsv[1], width=7).grid(row=_r3, column=13, padx=3, pady=2)
'''

# ── K: 입력값 -> db ──
K_OLD = u'''                "upslope_high":(upslope_vars[i]["dir"].get().strip().upper() or "R")}
'''
K_NEW = u'''                "upslope_high":(upslope_vars[i]["dir"].get().strip().upper() or "R"),
                "js_slab":(joist_vars[i][0].get().strip() if joist_vars[i] else ""),
                "js_beam":(joist_vars[i][1].get().strip() if joist_vars[i] else "")}
'''

PATCHES = [
    (u"A 기본값 / 적용 함수", A_OLD, A_NEW),
    (u"B 단면(보) 장선", B_OLD, B_NEW),
    (u"C 단면(데크 B-B) 장선", C_OLD, C_NEW),
    (u"D 단면(보 없음) 장선", D_OLD, D_NEW),
    (u"E 계단실 상부선 장선", E_OLD, E_NEW),
    (u"F 상부경사 장선", F_OLD, F_NEW),
    (u"G 상부경사+보 장선", G_OLD, G_NEW),
    (u"H 단면마다 적용", H_OLD, H_NEW),
    (u"I 입력 변수", I_OLD, I_NEW),
    (u"J 탭3 입력칸", J_OLD, J_NEW),
    (u"K 입력값 -> db", K_OLD, K_NEW),
]


def selftest():
    print(u"[자체테스트]")
    ok = True
    wrap = {
        u"A": lambda n: n,
        u"B": lambda n: u"def f():\n    if 1:\n            if 1:\n" + n,
        u"C": lambda n: u"def f():\n    if 1:\n            if 1:\n" + n,
        u"D": lambda n: u"def f():\n    if 1:\n            if 1:\n" + n,
        u"E": lambda n: u"def f():\n" + n,
        u"F": lambda n: u"def f():\n" + n,
        u"G": lambda n: u"def f():\n" + n,
        u"H": lambda n: u"def f():\n" + n,
        u"I": lambda n: u"def f():\n" + n,
        u"J": lambda n: u"def f():\n    for i in []:\n" + n,
        u"K": lambda n: u"d = {\n" + n,
    }
    for name, _o, new in PATCHES:
        try:
            compile(wrap[name.split()[0]](new), name, "exec")
            print(u"   O  {0} 문법".format(name))
        except SyntaxError as e:
            print(u"   X  {0} 문법: {1}".format(name, e)); ok = False
    for name, old, new in PATCHES[1:7]:
        if u"180" in new.replace(u"180 간격", u"").replace(u"180 * cos", u"").replace(u"180 = ", u""):
            print(u"   X  {0} 에 180 이 남음".format(name)); ok = False
    if not ok:
        print(u"\n   => 실패")
        return False
    ns = {"BEAM_FORM_JOIST_SP": 120.0}
    exec(A_NEW.split(u"\n", 1)[1], ns)
    f = ns["joist_sp_apply"]
    for db, want in (({}, (180.0, 120.0)), ({"js_slab": "200", "js_beam": "150"}, (200.0, 150.0)),
                     ({"js_slab": "", "js_beam": " "}, (180.0, 120.0)),
                     ({"js_slab": "abc", "js_beam": "20"}, (180.0, 120.0)),
                     ({"js_slab": "300"}, (300.0, 120.0)), ({}, (180.0, 120.0))):
        got = f(db)
        if got != want:
            print(u"   X  적용 {0} -> {1} (기대 {2})".format(db, got, want)); ok = False
    if ok:
        print(u"   O  기본 180/120, 입력값, 빈칸, 잘못된 값, 단면마다 기본으로 복귀")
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
        print(u"[중단] apply_beam_form_deck.py (패치 59) 까지 먼저 적용하세요.")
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
    print(u"[완료] 탭3 3행 끝 [장선(슬래브)] [장선(보)] 칸으로 단면별 장선 간격을 정합니다.")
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
