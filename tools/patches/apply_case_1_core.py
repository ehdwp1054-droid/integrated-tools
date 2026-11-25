# -*- coding: utf-8 -*-
"""
apply_case_1_core.py
[케이스 정리 1단계] 단면 케이스(모드) 판정을 함수 하나로 (패치 41)

대상 : integrated.py (같은 폴더)
선행 : fix_opacity_wheel.py 까지 적용본 (패치 1~40)

[왜]
  단면 모드는 체크박스 여러 개(계단실+보 / 계단실 / 하부경사 / 상부경사 / 데크 / 보)의
  조합으로 정해지고, 그 우선순위가 도면 분기, 검토화면 이름표, 벽연결재 판정에
  따로따로 적혀 있다. 다음 단계(탭3 '케이스' 칸 + 케이스별 읽기 버튼)를 하려면
  판정이 한 곳이어야 한다.

[바뀌는 것]  화면 / 결과는 그대로
  SECTION_CASES        케이스 10종 (키, 이름)
  section_case(db)     db -> 케이스 키. 지금 도면 분기와 같은 우선순위
  section_case_flags(c) 케이스 키 -> db 플래그 (다음 단계 '케이스 칸' 용)
  section_case_label(db) 검토화면 이름 (지금 이름과 같게)
  draw_dongbari / review_mode_label / 벽연결재 판정이 section_case 를 쓴다.

안전 : 자체테스트 -> 앵커 전수 확인(각 1곳) -> 자동 백업 -> 치환 ->
       py_compile -> 실패 시 원복
사용 : python apply_case_1_core.py   (또는 더블클릭)
"""
import os
import sys
import shutil
import datetime
import py_compile

TARGET = "integrated.py"
GUARD = "def section_case("
NEED = "OPH_WHEEL = "
ENCODINGS = ("utf-8", "cp949")

CORE = u'''# ============================================================
# 단면 케이스 (모드) 판정 - 한 곳에서만
# ============================================================
# (키, 이름). 우선순위는 section_case() 순서 = 도면 분기 순서.
SECTION_CASES = [
    ("slab", u"슬래브"),
    ("beam", u"보"),
    ("deck", u"데크"),
    ("slope", u"하부경사"),
    ("slope_beam", u"하부경사+보"),
    ("slope_deck", u"데크+하부경사"),
    ("upslope", u"상부경사"),
    ("upslope_beam", u"상부경사+보"),
    ("stair", u"계단실"),
    ("sb", u"계단실+보"),
]
SECTION_CASE_NAME = dict(SECTION_CASES)


def section_case(db):
    """
    단면 입력(db) -> 케이스 키. 우선순위:
      계단실+보 > 계단실 > 하부경사(데크 / 보 / 기본) > 상부경사(보 / 기본)
      > 데크 > 보 > 슬래브
    데크는 입력 단계에서 has_beam 이 True 로 들어온다. 상부경사 + 데크는
    '상부경사+보' 로 가고, 거기서 '아직 미지원' 으로 막힌다 (지금과 같음).
    """
    if db.get("sb_mode"):
        return "sb"
    if db.get("stair_mode"):
        return "stair"
    if db.get("slope_mode"):
        if db.get("has_beam"):
            return "slope_deck" if db.get("is_deck") else "slope_beam"
        return "slope"
    if db.get("upslope_mode"):
        return "upslope_beam" if db.get("has_beam") else "upslope"
    if db.get("is_deck"):
        return "deck"
    if db.get("has_beam"):
        return "beam"
    return "slab"


def section_case_flags(case):
    """케이스 키 -> db 플래그 (탭3 '케이스' 칸에서 쓸 예정)."""
    f = {"sb_mode": False, "stair_mode": False, "slope_mode": False,
         "upslope_mode": False, "is_deck": False, "has_beam": False}
    if case == "sb":
        f["sb_mode"] = True
    elif case == "stair":
        f["stair_mode"] = True
    elif case in ("slope", "slope_beam", "slope_deck"):
        f["slope_mode"] = True
    elif case in ("upslope", "upslope_beam"):
        f["upslope_mode"] = True
    if case in ("beam", "deck", "slope_beam", "slope_deck", "upslope_beam"):
        f["has_beam"] = True
    if case in ("deck", "slope_deck"):
        f["is_deck"] = True
    return f


def section_case_label(db):
    """검토화면 이름. 상부경사는 보가 있어도 지금처럼 '상부경사' 로 둔다."""
    c = section_case(db)
    if c == "upslope_beam":
        return u"상부경사"
    return SECTION_CASE_NAME[c]


'''

A_OLD = u'''def wall_tie_unsupported_notice(db, dan_idx=None):
    # MGT/도면이 벽연결재를 아직 못 넣는 모드에서 켜져 있으면 알린다.
    if not wall_tie_conf(db):
        return False
    if db.get("sb_mode"):
        _m = u"계단실+보"
    elif db.get("stair_mode"):
        _m = u"계단실"
    elif db.get("slope_mode"):
        _m = u"하부경사"
    elif db.get("upslope_mode"):
        _m = u"상부경사"
    else:
        return False
'''
A_NEW = CORE + u'''def wall_tie_unsupported_notice(db, dan_idx=None):
    # MGT/도면이 벽연결재를 아직 못 넣는 모드에서 켜져 있으면 알린다.
    if not wall_tie_conf(db):
        return False
    _m = {"sb": u"계단실+보", "stair": u"계단실",
          "slope": u"하부경사", "slope_beam": u"하부경사", "slope_deck": u"하부경사",
          "upslope": u"상부경사", "upslope_beam": u"상부경사"}.get(section_case(db))
    if _m is None:
        return False
'''

B_OLD = u'''    if not wall_tie_conf(db):
        return False
    for _k in ("sb_mode", "stair_mode", "slope_mode", "upslope_mode"):
        if db.get(_k):
            return False
    return True
'''
B_NEW = u'''    if not wall_tie_conf(db):
        return False
    return section_case(db) in ("slab", "beam", "deck")
'''

C_OLD = u'''    # 계단실 + 상부 보 모드 분기 (계단실보다 먼저 — 계단실은 보를 모른다)
    if db.get("sb_mode"):
        return draw_dongbari_stair_beam(ms, ox, oy, db, mgt_path, dan_idx=dan_idx)
    # 계단실 모드 분기
    if db.get("stair_mode"):
        return draw_dongbari_stair(ms, ox, oy, db, mgt_path, dan_idx=dan_idx)
    # 하부 경사 모드 분기
    if db.get("slope_mode"):
        return draw_dongbari_slope(ms, ox, oy, db, mgt_path, dan_idx=dan_idx)
    # 상부 경사 모드 분기 (하부 평탄 / 상부만 경사)
    if db.get("upslope_mode"):
        return draw_dongbari_upper_slope(ms, ox, oy, db, mgt_path, dan_idx=dan_idx)
'''
C_NEW = u'''    # 케이스 분기 (우선순위는 section_case 한 곳에서). 경사 함수 안에서
    # 보 / 데크로 한 번 더 나뉜다.
    _case = section_case(db)
    if _case == "sb":
        return draw_dongbari_stair_beam(ms, ox, oy, db, mgt_path, dan_idx=dan_idx)
    if _case == "stair":
        return draw_dongbari_stair(ms, ox, oy, db, mgt_path, dan_idx=dan_idx)
    if _case in ("slope", "slope_beam", "slope_deck"):
        return draw_dongbari_slope(ms, ox, oy, db, mgt_path, dan_idx=dan_idx)
    if _case in ("upslope", "upslope_beam"):
        return draw_dongbari_upper_slope(ms, ox, oy, db, mgt_path, dan_idx=dan_idx)
'''

D_OLD = u'''def review_mode_label(db):
    if db.get("sb_mode"):
        return u"계단실+보"
    if db.get("stair_mode"):
        return u"계단실"
    if db.get("slope_mode"):
        if db.get("is_deck"):
            return u"데크+하부경사"
        return u"하부경사+보" if db.get("has_beam") else u"하부경사"
    if db.get("upslope_mode"):
        return u"상부경사"
    if db.get("is_deck"):
        return u"데크"
    if db.get("has_beam"):
        return u"보"
    return u"슬래브"
'''
D_NEW = u'''def review_mode_label(db):
    return section_case_label(db)
'''

PATCHES = [
    (u"A 케이스 함수 + 벽연결재 미지원 알림", A_OLD, A_NEW),
    (u"B 벽연결재 적용 판정", B_OLD, B_NEW),
    (u"C 도면 분기", C_OLD, C_NEW),
    (u"D 검토화면 이름표", D_OLD, D_NEW),
]

FLAGS = ("sb_mode", "stair_mode", "slope_mode", "upslope_mode", "is_deck", "has_beam")


def _old_label(db):
    ns = {}
    exec(D_OLD, ns)
    return ns["review_mode_label"](db)


def selftest():
    print(u"[자체테스트]")
    ok = True
    ns = {}
    exec(CORE, ns)
    sc = ns["section_case"]; scf = ns["section_case_flags"]; scl = ns["section_case_label"]
    import itertools
    bad_lbl = 0; bad_rt = 0; seen = set()
    for bits in itertools.product((False, True), repeat=len(FLAGS)):
        db = dict(zip(FLAGS, bits))
        if db["is_deck"] and not db["has_beam"]:
            continue            # 입력 단계에서 데크면 has_beam=True 로 강제 -> 생길 수 없는 조합
        c = sc(db); seen.add(c)
        if scl(db) != _old_label(db):
            bad_lbl += 1
        # 케이스 -> 플래그 -> 케이스 가 같은 케이스로 돌아오는지
        if sc(scf(c)) != c:
            bad_rt += 1
    print(u"   {0}  플래그 48조합(데크면 보 있음): 검토화면 이름 다름 {1}".format(u"O" if not bad_lbl else u"X", bad_lbl))
    print(u"   {0}  케이스 -> 플래그 -> 케이스 왕복 다름 {1}".format(u"O" if not bad_rt else u"X", bad_rt))
    print(u"   {0}  나오는 케이스 {1}종 / 정의 {2}종".format(
        u"O" if len(seen) == len(ns["SECTION_CASES"]) else u"X", len(seen), len(ns["SECTION_CASES"])))
    ok = not bad_lbl and not bad_rt and len(seen) == len(ns["SECTION_CASES"])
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
        print(u"[중단] fix_opacity_wheel.py 까지 먼저 적용하세요.")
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
    print(u"[완료] 케이스 판정이 section_case() 한 곳으로 모였습니다 (화면 / 결과 변화 없음).")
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
