# -*- coding: utf-8 -*-
r"""
apply_preview_upslope_beam.py
[미리보기] 상부경사+보 표시 (패치 76)

대상 : integrated.py (같은 폴더)
선행 : apply_upslope_polyline.py (패치 75)

[바뀌는 것]
  미리보기 표에서 상부경사+보 단면이 '보 있는 상부경사는 아직 지원하지 않습니다' 로만 나오던 것을
  도면 / 탭3 상태 색과 같은 계산(upslope_beam_layout)으로 X(좌) / X(보) / X(우) / Y 4줄로 보여준다.
    X(좌) : 수평재 구성 / 수직재 수 / 끝 여유 / 잭 공통 + 슬래브 쪽 P17 / 상부재 / 유헤드 범위 + 주의
    X(보) : 보 하부 수직재 수 / 보 쪽 P17 / 상부재 / 유헤드 + 보 상단 / 하단
    X(우) / Y : 수평재 구성 / 개수 / 끝 여유, Y 줄에 B-B 층고 체인
  꺾인 선(패치 75)이면 '꺾인 선 N구간', 직선이면 낙차 / 높은쪽. 배치가 안 되면 그 사유 한 줄.
  다른 단면의 미리보기는 그대로.

안전 : 자체테스트 -> 앵커 전수 확인(각 1곳) -> 자동 백업 -> 치환 ->
       py_compile -> 실패 시 원복
사용 : python apply_preview_upslope_beam.py   (또는 더블클릭)
"""
import os
import sys
import shutil
import datetime
import py_compile

TARGET = "integrated.py"
GUARD = "# 상부경사+보: 도면 / 탭3 상태 색과 같은 upslope_beam_layout (패치 76)"
NEED = "def upslope_read_prof("
ENCODINGS = ("utf-8", "cp949")

PATCHES = []


def P(name, a, b):
    PATCHES.append((name, a, b))


P(u"A 미리보기 상부경사+보", u"""            if has_beam:
                rows.append((lbl_n, u"상부경사", u"{0:,.0f}".format(ls),
                             u"보 있는 상부경사는 아직 지원하지 않습니다 "
                             u"— 도면이 생성되지 않습니다", u"-", u"-", u"-"))
                continue
""", u"""            if has_beam:
                # 상부경사+보: 도면 / 탭3 상태 색과 같은 upslope_beam_layout (패치 76)
                _Lp = upslope_beam_layout({
                    "ls": ls,
                    "rs": (0.0 if (_pv_one and not _pv_sides[1]) else (rs_v.get() or "0")),
                    "hl": hl, "ys": ys, "hy": hy, "h": h, "st": st,
                    "beam_w": bw_v.get(), "beam_h": bh_v.get(),
                    "beam_gap": (bg_v.get() or "305"),
                    "beam_gap_r": (bgr_v.get() or bg_v.get() or "305"),
                    "upslope_drop": _drop, "upslope_high": _high,
                    "upslope_prof": UPSLOPE_PROFS.get(i),
                    "jack_user": jack_user, "is_deck": is_deck,
                    "sp_lr": (BEAM_SP_VARS[i].get() if i in BEAM_SP_VARS else u"")})
                if not _Lp.get("ok"):
                    rows.append((lbl_n, u"상부경사+보", u"{0:,.0f}".format(ls),
                                 (_Lp.get("msg") or u"배치 실패").split(u"\\n")[0]
                                 + u" — 도면이 생성되지 않습니다", u"-", u"-", u"-"))
                    continue
                _cl = _Lp["cols"]

                def _grp_txt(_xs):
                    if not _xs:
                        return u"-"
                    _n = [_cl[_x]["n_p17"] for _x in _xs]
                    _u = sorted(set(int(_cl[_x]["upper"]) for _x in _xs), reverse=True)
                    _t = [_cl[_x]["top"] for _x in _xs]
                    return u"P17×{0} / 상부재 {1} / 유헤드 {2:.0f}~{3:.0f}".format(
                        (u"{0}".format(_n[0]) if min(_n) == max(_n)
                         else u"{0}~{1}".format(min(_n), max(_n))),
                        u"·".join(str(v) for v in _u), min(_t), max(_t))
                _xo_b = _Lp["x_ord"]
                _err_b = max(abs(_cl[_x]["err"]) for _x in _xo_b)
                _top_b = max(_cl[_x]["top"] for _x in _xo_b)
                _frm_b = max(_Lp["free"].values()) if _Lp["free"] else 0.0
                _flag = u""
                if _err_b > UPSLOPE_ERR_TOL:
                    _flag += u"  ⚠틈 최대 {0:.1f}".format(_err_b)
                if _top_b > UPSLOPE_TOP_WARN:
                    _flag += u"  ⚠유헤드 {0:.1f}".format(_top_b)
                if _frm_b > UPSLOPE_FREE_LIMIT:
                    _flag += u"  ⚠미지지 {0:,.0f}".format(_frm_b)
                _pf_note = (u"  ※꺾인 선 {0}구간".format(len(_Lp["prof"]) - 1)
                            if _Lp.get("prof") else
                            u"  ※낙차 {0:,.1f} / 높은쪽 {1}".format(_drop, _high))
                rows.append((lbl_n,
                    u"X(좌)",
                    u"{0:,.0f}".format(_Lp["ls"]),
                    u"{0}{1}".format(format_sp(_Lp["left_sp"]), _pf_note),
                    u"{0}".format(len(_Lp["left_c"])),
                    u"{0:,.1f} / {0:,.1f}".format(_Lp["left_gap"]),
                    u"잭{0} 공통 / 슬: {1}{2}".format(
                        _Lp["jack"], _grp_txt(_Lp["slab_x"]), _flag)))
                rows.append((u"",
                    u"X(보)",
                    u"{0:,.0f}".format(_Lp["bw"]),
                    u"보하부 gap={0:,.0f}  ※상부경사+보".format(_Lp["bg"]),
                    u"{0}".format(len(_Lp["beam_c"])),
                    u"-",
                    u"보: {0}  (보 상단 {1:,.0f} / 하단 {2:,.0f})".format(
                        _grp_txt(_Lp["beam_x"]), _Lp["beam_top"], _Lp["beam_bot"])))
                rows.append((u"",
                    u"X(우)",
                    u"{0:,.0f}".format(_Lp["rs"]),
                    u"{0}".format(format_sp(_Lp["right_sp"])),
                    u"{0}".format(len(_Lp["right_c"])),
                    u"{0:,.1f} / {0:,.1f}".format(_Lp["right_gap"]),
                    u""))
                rows.append((u"",
                    u"Y",
                    u"{0:,.0f}".format(ys),
                    u"{0}".format(format_sp(_Lp["bb_spacings"])),
                    u"{0}".format(len(_Lp["bb_coords"])),
                    u"{0:,.1f} / {0:,.1f}".format(_Lp["bb_gap"]),
                    u"B-B 층고 {0:,.0f} = 동바리 상단 {1:,.0f} + 형틀 {2:.0f} + 슬래브 {3:.0f}".format(
                        _Lp["h_bb"], _Lp["h_bb"] - UPSLOPE_FORM_H - _Lp["st"],
                        UPSLOPE_FORM_H, _Lp["st"])))
                continue
""")


def read_src(path):
    for enc in ENCODINGS:
        try:
            with open(path, "r", encoding=enc) as f:
                return f.read(), enc
        except UnicodeDecodeError:
            continue
    raise IOError(u"인코딩을 판별하지 못했습니다: {0}".format(path))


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
    need = [u"def upslope_beam_layout(", u"UPSLOPE_PROFS = {}", u"_pv_one = (",
            u"BEAM_SP_VARS = ", u"def format_sp(", u"UPSLOPE_ERR_TOL"]
    miss = [s for s in need if s not in src]
    print(u"   {0}  쓰는 이름 모두 있음{1}".format(u"O" if not miss else u"X",
                                            u"" if not miss else u" (없음: " + u", ".join(miss) + u")"))
    ok = ok and not miss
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
        print(u"[중단] apply_upslope_polyline.py (패치 75) 까지 먼저 적용하세요.")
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
    print(u"[완료] 미리보기에 상부경사+보 단면이 표시됩니다.")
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
