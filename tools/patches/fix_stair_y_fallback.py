# -*- coding: utf-8 -*-
"""
fix_stair_y_fallback.py
계단실 Y(C-C) 배치 마지막 수단이 305 를 20개 넘게 까는 문제 (패치 45)

대상 : integrated.py (같은 폴더)
선행 : fix_case_stair_ab.py 까지 적용본 (패치 1~44)

[증상]  YS 7401 / HY 914 -> 21 @ 305 = 6,405 (양끝 498)
[원인]  609 / 914 / 305 는 거의 305 의 배수(1 : 2 : 3)라 한쪽 합이 3,046 아니면 3,351 이 된다.
        끝 여유 조건(200 이상, 바깥 간격 절반 이하)을 맞추는 조합이 없는 YS 띠가 생기고,
        패치 39 의 마지막 수단은 '305 만으로 촘촘하게' 였다 (305 는 상한 검사가 없어 통과).
        그런데 그 끝 여유 498 은 914 x 3 + 305 (여유 501) 와 사실상 같다 -> 부재만 21개 vs 7개.
[고치는 것]
  조건을 맞추는 조합이 하나도 없을 때만 (지금 정상 배치되는 YS 는 결과 그대로):
    끝 여유가 가장 작은 조합(200 이상)을 찾고, 그보다 10mm 안쪽으로 큰 조합까지는
    같은 수준으로 보아 부재가 가장 적은 조합을 쓴다.
    후보 = 큰 간격 n개 + 바깥쪽 작은 간격(305 포함) 0 ~ 3개, 좌우 대칭.
  305 촘촘 배치도 후보에 들어 있으므로 끝 여유가 예전보다 커지는 일은 없다.

안전 : 자체테스트 -> 앵커 전수 확인(각 1곳) -> 자동 백업 -> 치환 ->
       py_compile -> 실패 시 원복
사용 : python fix_stair_y_fallback.py   (또는 더블클릭)
"""
import os
import sys
import shutil
import datetime
import py_compile

TARGET = "integrated.py"
GUARD = u"# 마지막 수단: 조건을 맞추는 조합이 없는 YS"
NEED = u"예 = A-A (앞)"
ENCODINGS = ("utf-8", "cp949")

A_OLD = u'''    # 마지막 수단: 305 만으로 촘촘하게 (큰 간격 조합으로 여유 조건을 못 맞추는 좁은 YS)
    if 305 not in sp_candidates:
        max_n = int(half // 305)
        for n in range(max_n, -1, -1):
            gap = half - n * 305
            if _stair_y_gap_ok(gap, 305):
                side = [305] * n
                return gap, side + [center] + side[::-1]
    return None
'''
A_NEW = u'''    # 마지막 수단: 조건을 맞추는 조합이 없는 YS (609 / 914 / 305 가 거의 305 배수라 생기는 띠).
    #   끝 여유가 가장 작은 조합(200 이상) + 10mm 안쪽 조합 중 부재가 가장 적은 것.
    #   (예전: 305 만으로 촘촘하게 -> YS 7401 / HY 914 에서 21 @ 305. 그 여유 498 은
    #    914 x 3 + 305 (여유 501) 와 같으므로 부재가 적은 쪽을 쓴다.)
    pool = list(sp_candidates) + ([305] if 305 not in sp_candidates else [])
    cands = []
    for main in pool:
        for n in range(int(half // main), -1, -1):
            for sub in [None] + [c for c in pool if c < main]:
                for k in ([0] if sub is None else (1, 2, 3)):
                    if n == 0 and k == 0:
                        continue
                    gap = half - n * main - (k * sub if sub else 0)
                    if gap >= 200:
                        cands.append((gap, n + k, ([sub] * k if sub else []) + [main] * n))
    if cands:
        g0 = min(c[0] for c in cands)
        # 가장 작은 여유 + 10mm 안이면 같은 수준으로 보고, 부재가 적은 것 -> 여유가 작은 것
        pick = min([c for c in cands if c[0] <= g0 + 10.0], key=lambda c: (c[1], c[0]))
        side = pick[2]
        return pick[0], side + [center] + side[::-1]
    return None
'''

PATCHES = [(u"A 계단실 Y 마지막 수단", A_OLD, A_NEW)]


def selftest():
    print(u"[자체테스트]")
    ok = True

    def check_gap(gap, last_h):
        if gap < 200: return False
        if last_h == 305: return True
        if gap > last_h / 2.0: return False
        return True

    def _stair_y_gap_ok(gap, sp):
        if gap < 200: return False
        if int(sp) == 609: return gap <= 400.0 + 1e-6
        return check_gap(gap, sp)
    ns = {"_stair_y_gap_ok": _stair_y_gap_ok}
    head = (u"def f(half, sp_candidates, center):\n"
            u"    for mi, main in enumerate(sp_candidates):\n        pass\n")
    exec(compile(head + A_NEW, "fb", "exec"), ns)
    r = ns["f"]((7401 - 305) / 2.0, [914, 609], 305)
    side = r[1][:len(r[1]) // 2]
    good = len(r[1]) <= 9 and r[0] <= 498.0 + 10.0
    print(u"   {0}  YS 7401 / HY 914 -> 여유 {1:.0f}, 부재 {2}개 {3}".format(
        u"O" if good else u"X", r[0], len(r[1]), r[1]))
    ok = ok and good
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
        print(u"[중단] fix_case_stair_ab.py 까지 먼저 적용하세요.")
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
    print(u"[완료] 계단실 Y 마지막 수단: 끝 여유 최소 -> 부재 최소 (305 촘촘 배치 대신)")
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
