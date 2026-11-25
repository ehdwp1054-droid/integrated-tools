# -*- coding: utf-8 -*-
"""
fix_stair_y_mix.py
[정리 2단계] 계단실 Y 배치가 YS 대부분에서 실패하던 문제 (점검 보고서 H1)

대상 : integrated.py (같은 폴더)
선행 : cleanup_stage1.py 까지 적용본 (패치 1~38)

[증상]
  계단실 Y(B-B) 배치는 중심 305 + 'HY 이하 가장 큰 간격 하나'만 좌우 대칭 반복한다.
  양끝 여유 조건(200 이상, 간격 절반 이하)을 맞추는 YS 가 좁아서
  YS 1,500 ~ 9,000 중 67 ~ 73% 에서 배치가 안 된다 (예: HY 1219 일 때 1,530 ~ 3,140 전부).
  실패하면 도면 함수가 로그만 남기고 그 단면을 조용히 건너뛴다 (알림 없음).
  계단실+보도 같은 함수를 써서 같은 문제 (YS 2200 등).

[고치는 것]
  1) 지금 규칙으로 되는 YS 는 결과가 완전히 같다 (먼저 지금 규칙으로 찾는다).
  2) 안 되면 일반 배치(calc_spacing)와 같은 순서로 더 찾는다. 항상 중심 기준 좌우 대칭.
       큰 간격 n개 + 양끝 쪽에 작은 간격 1 ~ 3개 (바깥 -> 중심: 작은 간격, 큰 간격 ...)
       작은 간격은 HY 이하의 더 작은 간격, 그리고 305 (일반 X 배치처럼 채움용)
       -> 그래도 안 되면 다음 크기 간격으로 같은 방식
       -> 마지막으로 305 만으로 촘촘하게
     양끝 여유 판정은 지금과 같은 _stair_y_gap_ok (큰 간격 기준, 609 는 400 까지).
  3) 그래도 배치가 안 되면 계단실 도면이 '조용히 건너뛰기' 대신 사유를 알린다.

안전 : 자체테스트 -> 앵커 전수 확인(각 1곳) -> 자동 백업 -> 치환 ->
       py_compile -> 실패 시 원복
사용 : python fix_stair_y_mix.py   (또는 더블클릭)
"""
import os
import sys
import shutil
import datetime
import py_compile

TARGET = "integrated.py"
GUARD = "def _stair_y_mixed("
NEED = "def _log_exc("
ENCODINGS = ("utf-8", "cp949")

A_OLD = u'''    max_n = int(half // sp)
    for n in range(max_n, -1, -1):
        gap = half - n * sp
        if _stair_y_gap_ok(gap, sp):
            spacings = [sp] * n + [center] + [sp] * n
            return gap, spacings
    return None


'''
A_NEW = u'''    max_n = int(half // sp)
    for n in range(max_n, -1, -1):
        gap = half - n * sp
        if _stair_y_gap_ok(gap, sp):
            spacings = [sp] * n + [center] + [sp] * n
            return gap, spacings
    # 가장 큰 간격만으로 안 되면 섞어서 (일반 배치 calc_spacing 과 같은 순서, 좌우 대칭)
    return _stair_y_mixed(half, sp_candidates, center)


def _stair_y_mixed(half, sp_candidates, center):
    """
    계단실 Y 대칭 배치 확장 탐색. half = (YS - center) / 2 (한쪽 길이).
    큰 간격(main) n개 + 바깥쪽에 작은 간격(sub: 더 작은 간격 또는 305) k개(1 ~ 3) 를
    한쪽에 두고 반대쪽은 거울.
      한쪽(바깥 -> 중심) = [sub]*k + [main]*n
    main 을 큰 것부터, main 마다 '순수 main' -> 'main + sub' 순.
    양끝 여유는 _stair_y_gap_ok(gap, main). 못 찾으면 None.
    """
    for mi, main in enumerate(sp_candidates):
        max_n = int(half // main)
        if mi > 0:
            for n in range(max_n, -1, -1):
                gap = half - n * main
                if _stair_y_gap_ok(gap, main):
                    side = [main] * n
                    return gap, side + [center] + side[::-1]
        # 작은 간격 후보: HY 이하의 더 작은 간격 + 305 (일반 X 배치처럼 채움용)
        for sub in [c for c in sp_candidates if c < main] + ([305] if main > 305 else []):
            for n in range(max_n, 0, -1):
                for k in range(1, 4):
                    gap = half - n * main - k * sub
                    if gap < 0:
                        break
                    if _stair_y_gap_ok(gap, main):
                        side = [sub] * k + [main] * n
                        return gap, side + [center] + side[::-1]
    # 마지막 수단: 305 만으로 촘촘하게 (큰 간격 조합으로 여유 조건을 못 맞추는 좁은 YS)
    if 305 not in sp_candidates:
        max_n = int(half // 305)
        for n in range(max_n, -1, -1):
            gap = half - n * 305
            if _stair_y_gap_ok(gap, 305):
                side = [305] * n
                return gap, side + [center] + side[::-1]
    return None


'''

B_OLD = u'''    if None in [aa_coords, bb_coords]:
        dlog("STAIR_ABORT", reason="coords_none",
'''
B_NEW = u'''    if None in [aa_coords, bb_coords]:
        # 조용히 건너뛰지 않고 사유를 알린다
        _why = []
        if aa_coords is None:
            _why.append(u"X(계단 방향) 배치 실패 - LS {0:.0f} / HL {1:.0f}".format(ls, hl))
        if bb_coords is None:
            _why.append(u"Y(폭 방향) 배치 실패 - YS {0:.0f} / HY {1:.0f} / 중간재 {2}".format(
                ys, hy, stair_center))
        print(u"[계단실] {0}번 단면 도면 건너뜀: {1}".format(dan_idx or u"?", u", ".join(_why)))
        try:
            messagebox.showwarning(
                u"도면 생성 건너뜀",
                u"{0}번 계단실 단면: 수평재 배치를 찾지 못해 도면 / MGT 를 만들지 않았습니다.\\n\\n"
                u"{1}\\n\\nYS / HY 또는 중간재 값을 확인하세요.".format(
                    dan_idx or u"?", u"\\n".join(_why)))
        except Exception:
            pass
        dlog("STAIR_ABORT", reason="coords_none",
'''

PATCHES = [
    (u"A 계단실 Y 배치 확장 탐색", A_OLD, A_NEW),
    (u"B 배치 실패 알림", B_OLD, B_NEW),
]


def selftest():
    print(u"[자체테스트]")
    ok = True
    ns = {"STAIR_Y_609_GAP_MAX": 400.0}

    def check_gap(gap, last_h):          # 원본 check_gap 과 같은 규칙
        if gap < 200: return False
        if last_h == 305: return True
        if gap > last_h / 2.0: return False
        return True

    def _stair_y_gap_ok(gap, sp):
        if gap < 200:
            return False
        if int(sp) == 609:
            return gap <= 400.0 + 1e-6
        return check_gap(gap, sp)
    ns["check_gap"] = check_gap; ns["_stair_y_gap_ok"] = _stair_y_gap_ok
    src = u"def calc_spacing_stair_y(ys, max_hy, center=305):\n" \
          u"    ys = float(ys); max_hy = int(max_hy); center = int(center)\n" \
          u"    sp_candidates = [c for c in (1219, 914, 609) if c <= max_hy]\n" \
          u"    if not sp_candidates:\n        return None\n" \
          u"    sp = sp_candidates[0]\n    half = (ys - float(center)) / 2.0\n" \
          u"    if half < 0:\n        return None\n" + A_NEW
    exec(compile(src, "<A>", "exec"), ns)
    f = ns["calc_spacing_stair_y"]
    r = f(2200, 1219)
    if not r:
        print(u"   X  YS 2200 / HY 1219 실패"); ok = False
    else:
        g, sp = r
        print(u"   O  YS 2200 / HY 1219 -> 여유 {0:.1f} / {1}".format(g, sp))
        if abs(2 * g + sum(sp) - 2200) > 1e-6 or sp != sp[::-1]:
            print(u"   X  합계 / 대칭 오류"); ok = False
    bad = 0
    for hy in (1219, 914, 609):
        for ys in range(1500, 9001, 10):
            r = f(ys, hy)
            if r is None:
                bad += 1
                continue
            g, sp = r
            if abs(2 * g + sum(sp) - ys) > 1e-6 or sp != sp[::-1] or g < 200:
                print(u"   X  {0}/{1} 합계·대칭·여유 오류".format(ys, hy)); ok = False
                break
    if bad:
        print(u"   X  YS 1500~9000 x HY 3종: 실패 {0} / 2253".format(bad)); ok = False
    else:
        print(u"   O  YS 1500~9000 x HY 3종: 2253건 모두 배치 (합계 / 대칭 / 여유 확인)")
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
        print(u"[중단] cleanup_stage1.py 까지 먼저 적용하세요.")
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
    print(u"[완료] 계단실 Y 배치가 큰 간격 + 작은 간격 대칭 조합까지 찾습니다.")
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
