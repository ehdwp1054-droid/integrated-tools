# -*- coding: utf-8 -*-
"""
fix_stair_two_landings.py
[계단실] 계단참이 두 줄(한 단 차이)로 그려진 왕복 계단을 계단 1개로 읽던 것 (패치 64)

대상 : integrated.py (같은 폴더)
선행 : fix_stair_mid_slab_autoread.py (패치 63)

[문제]
  왕복 계단을 한 번에 선택하면 find_stair_flights 가 두 계단을 찾는데, 두 계단이
  '같은 계단참 선' 을 써야만 왕복 계단으로 인정했다.
  아래 계단이 도착하는 참과 위 계단이 출발하는 참을 한 단 차이 두 줄로 그린 도면
  (예: -145117.4 / -144934.1, 단높이 182.6) 은 계단 1개로 판정 -> A-A 만 읽히고
  B-B 는 '리턴 계단 가정' (패치 46: A-A 를 뒤집어 A-A 참 높이에서 시작) 으로 그려진다.
  -> B-B 가 실제 위 계단보다 한 단 낮고, 1250 참이 반대쪽(위 끝)에 그려진다.

[바뀌는 것]
  두 계단의 참(가장 긴 디딤판) 이 같은 선이 아니어도, X 가 절반 이상 겹치고
  높이 차이가 단높이 이내면 같은 계단참으로 보고 왕복 계단 2개로 읽는다
  (예 = 아래 계단 A-A / 위 계단 B-B, 패치 53 과 같음).
  같은 선을 쓰는 왕복 계단 / 계단 1개 / 다른 케이스는 바뀌지 않는다.

안전 : 자체테스트 -> 앵커 전수 확인(각 1곳) -> 자동 백업 -> 치환 ->
       py_compile -> 실패 시 원복
사용 : python fix_stair_two_landings.py   (또는 더블클릭)
"""
import os
import sys
import shutil
import datetime
import py_compile

TARGET = "integrated.py"
GUARD = "# 계단참을 두 줄(한 단 차이)로 그린 도면"
NEED = "def stair_mid_slab_lines("
ENCODINGS = ("utf-8", "cp949")

A_OLD = u'''    tr2 = ch2["lines"][:ch2["N"] + 1]
    if land not in tr2:
        return [ch]
'''
A_NEW = u'''    tr2 = ch2["lines"][:ch2["N"] + 1]
    if land not in tr2:
        # 계단참을 두 줄(한 단 차이)로 그린 도면: 위 계단 참이 아래 계단 참과
        # X 가 절반 이상 겹치고 높이 차이가 단높이 이내면 같은 계단참으로 본다
        land2 = max(tr2, key=lambda l: abs(l[1][0] - l[0][0]))
        _a1 = min(land[0][0], land[1][0]); _b1 = max(land[0][0], land[1][0])
        _a2 = min(land2[0][0], land2[1][0]); _b2 = max(land2[0][0], land2[1][0])
        _ov = min(_b1, _b2) - max(_a1, _a2)
        _dy = abs((land2[0][1] + land2[1][1]) - (land[0][1] + land[1][1])) / 2.0
        if (_ov < 0.5 * min(_b1 - _a1, _b2 - _a2)
                or _dy > max(ch["R"], ch2["R"]) + 2.0 * tol):
            return [ch]
'''

PATCHES = [
    (u"A 참 두 줄 허용", A_OLD, A_NEW),
]


def selftest():
    print(u"[자체테스트]")
    ok = True
    try:
        compile(u"def f(ch, ch2, land, tol):\n" + A_NEW + u"    return 1\n", "A", "exec")
        print(u"   O  A 문법")
    except SyntaxError as e:
        print(u"   X  A 문법: {0}".format(e))
        print(u"\n   => 실패")
        return False
    ns = {}
    exec(u"def f(ch, ch2, land, tol):\n" + A_NEW + u"    return 2\n", ns)
    f = ns["f"]

    def chain(N, R, lines):
        return {"N": N, "R": R, "lines": lines}
    land = ((855804.15, -145117.39), (857054.15, -145117.39))
    up = [((853464.15, -143290.61), (853724.15, -143290.61)),
          ((853724.15, -143473.22), (853984.15, -143473.22)),
          ((853984.15, -143655.83), (854244.15, -143655.83)),
          ((855804.15, -144934.09), (857054.15, -144934.09))]
    ch = chain(9, 182.6, [land]); ch2 = chain(3, 182.6, up)
    if f(ch, ch2, land, 1.0) != 2:
        print(u"   X  한 단 차이 두 줄 참 -> 왕복 계단이어야 함"); ok = False
    far = up[:3] + [((855804.15, -144500.0), (857054.15, -144500.0))]
    if f(ch, chain(3, 182.6, far), land, 1.0) != [ch]:
        print(u"   X  높이 차이가 단높이보다 크면 계단 1개여야 함"); ok = False
    off = up[:3] + [((850000.0, -144934.09), (851250.0, -144934.09))]
    if f(ch, chain(3, 182.6, off), land, 1.0) != [ch]:
        print(u"   X  X 가 안 겹치면 계단 1개여야 함"); ok = False
    if ok:
        print(u"   O  한 단 차이 참 = 왕복 / 높이 차 큼 / X 안 겹침 = 계단 1개")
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
        print(u"[중단] fix_stair_mid_slab_autoread.py (패치 63) 까지 먼저 적용하세요.")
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
    print(u"[완료] 계단참이 한 단 차이 두 줄로 그려진 왕복 계단도 A-A / B-B 둘 다 읽습니다.")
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
