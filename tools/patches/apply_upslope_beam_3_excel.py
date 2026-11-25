# -*- coding: utf-8 -*-
"""
apply_upslope_beam_3_excel.py
[기능] 상부경사+보 3단계 - 엑셀 층고 / 탭3 상태색

대상 : integrated.py (같은 폴더)
선행 : apply_upslope_beam_2_draw.py 까지 적용본

[지금]
  - 엑셀 층고: 상부경사는 B-B 기준 층고(동바리 상단 + 187 + 슬래브)를 넣는데,
    보가 있으면 계산을 건너뛰어 탭1 층고(높은 쪽 끝 값)가 그대로 들어간다
  - 탭3 상태색: 상부경사 + 보는 무조건 빨강 '보 + 상부경사 미지원'

[바뀌는 것]
  - 엑셀 층고: 상부경사+보도 도면과 같은 upslope_beam_layout 으로
      슬래브 행 = B-B 층고 (슬래브 쪽 가장 높은 기둥 기준, 지금 상부경사와 같음)
      보 하부 행 = 보 중심의 슬래브 상단 (= 보 하단 + 보춤)
        -> 엑셀의 (층고 - 보춤) 이 도면의 보 하단과 같아진다
  - 탭3 상태색: 도면과 같은 계산으로 판정 (지금 상부경사와 같은 기준)
      빨강: 배치 실패(사유) / 틈 46 초과 / 유헤드 450 초과 / 미지지 1725 초과 / 데크
      노랑: 틈 1 초과 / 유헤드 400 초과 / X 좌·우·Y 에 305 또는 3종 혼용
      초록: 그 외
  (보폭 / 보높이 / 최대 수평재 / 슬X 등 개수는 일반 보 단면과 같은 배치라 그대로 맞다.
   보 있음은 [상부읽기] 가 탭1 보폭/보높이까지 채운다 - 1단계)

안전 : 자체테스트 -> 앵커 전수 확인(각 1곳) -> 자동 백업 -> 치환 ->
       py_compile -> 실패 시 원복
사용 : python apply_upslope_beam_3_excel.py   (또는 더블클릭)
"""
import os
import sys
import shutil
import datetime
import py_compile

TARGET = "integrated.py"
GUARD = "def upslope_beam_status("
NEED = "def upslope_beam_layout("
ENCODINGS = ("utf-8", "cp949")

A_OLD = u'''        if db.get("has_beam"):
            return None          # 보 있는 상부경사는 아직 도면도 건너뛴다
'''
A_NEW = u'''        if db.get("has_beam"):
            # 상부경사+보: 도면과 같은 배치 계산의 B-B 층고 (슬래브 쪽 가장 높은 기둥)
            _Lb = upslope_beam_layout(db)
            return _Lb["h_bb"] if _Lb.get("ok") else None
'''

B_OLD = u'''def draw_dongbari_upper_slope_beam(ms, ox, oy, db, mgt_path, dan_idx=None):
'''
B_NEW = u'''def upslope_beam_status(db):
    """탭3 상태색 (상부경사+보). 도면과 같은 upslope_beam_layout 으로 판정.
    반환: ('ok'|'warn'|'bad', 사유)"""
    L = upslope_beam_layout(db)
    if not L.get("ok"):
        return "bad", u"상부경사+보: " + (L.get("msg") or u"배치 실패").split(u"\\n")[0]
    cols = L["cols"]; xo = L["x_ord"]
    _err = max(abs(cols[x]["err"]) for x in xo)
    _top = max(cols[x]["top"] for x in xo)
    _frm = max(L["free"].values()) if L["free"] else 0.0
    if _err > UPSLOPE_GAP_MAX + 1e-6:
        return "bad", u"틈 {0:.0f} 과다".format(_err)
    if _top > UPSLOPE_TOP_MAX + 1e-6:
        return "bad", u"유헤드 {0:.0f} 범위밖".format(_top)
    if _frm > UPSLOPE_FREE_LIMIT + 1e-6:
        return "bad", u"미지지 {0:.0f} 과다".format(_frm)
    w = []
    if _err > UPSLOPE_ERR_TOL:
        w.append(u"틈 {0:.0f}".format(_err))
    if _top > UPSLOPE_TOP_WARN:
        w.append(u"유헤드 {0:.0f}".format(_top))
    for _sp, _tg in ((L["left_sp"], u"X좌"), (L["right_sp"], u"X우"),
                     (L["bb_spacings"], u"Y")):
        _sp = [int(round(v)) for v in (_sp or [])]
        if 305 in _sp:
            w.append(u"{0} 305".format(_tg))
        if len(set(_sp)) >= 3:
            w.append(u"{0} 3종".format(_tg))
    return ("warn" if w else "ok"), (u", ".join(w) if w else u"상부경사+보 정상")


def draw_dongbari_upper_slope_beam(ms, ox, oy, db, mgt_path, dan_idx=None):
'''

C_OLD = u'''            if has_beam:
                return "bad", u"보 + 상부경사 미지원"
'''
C_NEW = u'''            if has_beam:
                # 상부경사+보: 도면과 같은 계산(upslope_beam_layout)으로 판정
                try:
                    return upslope_beam_status({
                        "ls": ls, "rs": (rs_v.get() or "0"), "hl": hl, "ys": ys, "hy": hy,
                        "h": h, "st": st, "beam_w": bw_v.get(), "beam_h": bh_v.get(),
                        "beam_gap": (bg_v.get() or "305"),
                        "beam_gap_r": (bgr_v.get() or bg_v.get() or "305"),
                        "upslope_drop": _drop,
                        "upslope_high": (_up["dir"].get().strip().upper() or "R"),
                        "jack_user": jack_user, "is_deck": is_deck})
                except Exception as _e:
                    return "bad", u"상부경사+보 판정 오류: {0}".format(_e)
'''

D_OLD = u'''        if _cheungo:
            lines.append(u'ws.Range("BJ{0}").Value = "{1}"'.format(slab_row,_cheungo))
            lines.append(u'ws.Range("BJ{0}").Value = "{1}"'.format(bo_row,_cheungo))
'''
D_NEW = u'''        # 상부경사+보: 보 하부 행 층고는 '보 중심의 슬래브 상단' (= 보 하단 + 보춤).
        # 보는 경사 중간에 있어 B-B 층고(슬래브 최고 기둥 기준)를 그대로 쓰면
        # 엑셀이 계산하는 보 하부 동바리(층고 - 보춤)가 도면보다 길어진다.
        _cheungo_b = _cheungo
        if (dongbari_data and i < len(dongbari_data)
                and dongbari_data[i].get("upslope_mode")
                and dongbari_data[i].get("has_beam")
                and not dongbari_data[i].get("is_deck")):
            try:
                _Lx = upslope_beam_layout(dongbari_data[i])
                if _Lx.get("ok"):
                    _cheungo_b = u"{0:.0f}".format(_Lx["beam_top"])
                    print(u"[상부경사+보] {0}번 엑셀 보 하부 층고 {1} (보 하단 {2:.0f} + "
                          u"보춤 {3:.0f})".format(n, _cheungo_b, _Lx["beam_bot"], _Lx["bh"]))
            except Exception as _e:
                print(u"[상부경사+보] 보 하부 층고 계산 오류: {0}".format(_e))
        if _cheungo:
            lines.append(u'ws.Range("BJ{0}").Value = "{1}"'.format(slab_row,_cheungo))
            lines.append(u'ws.Range("BJ{0}").Value = "{1}"'.format(bo_row,_cheungo_b))
'''

PATCHES = [
    (u"A 엑셀 층고 (B-B 기준)", A_OLD, A_NEW),
    (u"B 상태 판정 함수", B_OLD, B_NEW),
    (u"C 탭3 상태색 연결", C_OLD, C_NEW),
    (u"D 엑셀 보 하부 층고", D_OLD, D_NEW),
]


def selftest():
    print(u"[자체테스트]")
    ok = True
    import textwrap
    try:
        compile(B_NEW + u"    pass\n", "<B>", "exec")
        print(u"   O  판정 함수 문법")
    except SyntaxError as e:
        print(u"   X  판정 함수 문법: {0}".format(e)); ok = False
    for nm, o, n in (PATCHES[0], PATCHES[2]):
        try:
            compile(u"def _f():\n  if 1:\n" + textwrap.indent(textwrap.dedent(n), u"    "),
                    "<x>", "exec")
        except SyntaxError as e:
            print(u"   X  {0} 문법: {1}".format(nm, e)); ok = False
    if ok:
        print(u"   O  연결 코드 문법")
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
        print(u"[중단] apply_upslope_beam_2_draw.py 까지 먼저 적용하세요.")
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
    print(u"[완료] 상부경사+보 엑셀 층고 / 탭3 상태색이 도면 계산을 따릅니다.")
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
