# -*- coding: utf-8 -*-
r"""
apply_stair_wall_gap.py
[배치] 끝 여유 0 금지 + 좁은 중간 슬래브도 4.2m 규칙 (패치 79)

대상 : integrated.py (같은 폴더)
선행 : apply_bb_floor_slope.py (패치 78)

[바뀌는 것]
  1) calc_spacing_one_dir: 길이가 부재 합과 딱 맞아 끝 여유 0 인 해(끝 수직재가 벽 / 슬래브 끝 위)는
     다른 해가 하나도 없을 때만 쓴다. (예: 3960 = 1219+914+609x3 -> 예전 여유 0, 지금 1219+1219+914 + 여유 608)
     계단실 높은 쪽 끝, 보 옆 슬래브 끝, 왕복 계단 중간 슬래브 연장 모두 이 함수.
  2) 왕복 계단 중간 슬래브(위 계단 맨 위 바닥이 벽에 닿음)는 폭과 관계없이 인식 (예전 600 이상만).
     -> 280 같은 좁은 위층 바닥도 4.2m 규칙: 이내면 계단실만 (계단 시작 + T/2 부터).
  일반 배치 무작위 300건 / 보 120건 / 상부경사 200건은 그대로.

안전 : 자체테스트 -> 앵커 전수 확인(각 1곳) -> 자동 백업 -> 치환 ->
       py_compile -> 실패 시 원복
사용 : python apply_stair_wall_gap.py   (또는 더블클릭)
"""
import os
import sys
import shutil
import datetime
import py_compile

TARGET = "integrated.py"
GUARD = "_z = 1 if gap < 200.0 - 1e-6 else 0"
NEED = "def build_bb_floor_profile("
ENCODINGS = ("utf-8", "cp949")

PATCHES = []


def P(name, a, b):
    PATCHES.append((name, a, b))


P(u"A 끝 여유 0 은 마지막 후보", u"""        if not sp: return (0, 0, 0, gap, 0, 0)
        s = sorted(sp, reverse=True)""", u"""        # 끝 여유 0 (길이가 부재 합과 딱 맞음) = 끝 수직재가 벽 / 슬래브 끝 위. 다른 해가 없을 때만 (패치 79)
        _z = 1 if gap < 200.0 - 1e-6 else 0
        if not sp: return (_z, 0, 0, 0, gap, 0, 0)
        s = sorted(sp, reverse=True)""")
P(u"A2 정렬키", u"""        return (sp.count(305), _var, -s[0], gap, round(std, 1), -sum(sp))""",
  u"""        return (_z, sp.count(305), _var, -s[0], gap, round(std, 1), -sum(sp))""")
P(u"B 중간 슬래브 최소 폭", u"""STAIR_PAIR_ZONE_MIN = 600.0""", u"""STAIR_PAIR_ZONE_MIN = 1.0    # 위 계단 맨 위 바닥이 벽에 닿으면 폭과 관계없이 중간 슬래브 (패치 79, 예전 600)""")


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
    ns = {"SPACING": [305, 609, 914, 1219]}
    code = ""
    for h in ("def check_gap(", "def calc_spacing_one_dir("):
        code += _grab(out, h) + "\n"
    exec(compile(code, "selftest", "exec"), ns)
    r = ns["calc_spacing_one_dir"](3960, 1219)
    ok1 = r is not None and r[0] >= 200
    print(u"   {0}  3960 / 1219: 끝 여유 {1} (예전 0)".format(u"O" if ok1 else u"X", r))
    r2 = ns["calc_spacing_one_dir"](3000, 1219)
    ok2 = r2 is not None and r2[0] >= 200
    print(u"   {0}  3000 / 1219: {1}".format(u"O" if ok2 else u"X", r2))
    ok3 = "STAIR_PAIR_ZONE_MIN = 1.0" in out
    print(u"   {0}  중간 슬래브 최소 폭 1".format(u"O" if ok3 else u"X"))
    return ok1 and ok2 and ok3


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
        print(u"[중단] apply_bb_floor_slope.py (패치 78) 까지 먼저 적용하세요.")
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
    print(u"[완료] 끝 수직재가 벽 위에 서지 않고, 좁은 중간 슬래브도 4.2m 규칙을 따릅니다.")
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
