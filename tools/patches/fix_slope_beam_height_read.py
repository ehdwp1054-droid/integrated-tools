# -*- coding: utf-8 -*-
"""
fix_slope_beam_height_read.py
[단면읽기] 경사+보 단면에서 보 높이가 216 처럼 작게 읽히던 것 (패치 67)

대상 : integrated.py (같은 폴더)
선행 : apply_excel_copy_to_mgt.py (패치 66)

[문제]
  하부경사(+보) 단면읽기는 build_section_geometry 의 예전 방식(끝점 고유 Y 를 위에서부터
  센다) 을 쓴다: 1번째 = 슬래브 상단, 2번째 = 슬래브 하단, 3번째 = 보 하단.
  보 옆면 선이 슬래브 하단까지 다 안 닿고 몇 mm 아래에서 시작하면 (예: -274633.847,
  슬래브 하단 -274628.243 보다 5.6 아래) 그 끝점이 3번째 Y 가 되어
  보 높이 = 210 + 5.6 = 215.6 (실제 1900) 으로 읽혔다.

[바뀌는 것]
  보가 있으면 보 하단 = 보 폭 구간(보 좌면 ~ 우면) 안에 있는 수평선 중 슬래브 하단보다
  낮은 것 (가장 높은 것 = 보 바닥선) 의 Y. 그런 선이 없으면 예전 계산 그대로.
  슬래브 두께 / 층고 / 보 폭 / 좌우 길이는 바뀌지 않는다.
  보 바닥선이 3번째 Y 와 같은 정상 도면은 결과가 같다.

안전 : 자체테스트 -> 앵커 전수 확인(각 1곳) -> 자동 백업 -> 치환 ->
       py_compile -> 실패 시 원복
사용 : python fix_slope_beam_height_read.py   (또는 더블클릭)
"""
import os
import sys
import shutil
import datetime
import py_compile

TARGET = "integrated.py"
GUARD = "# 보 하단 = 보 폭 구간 안의 수평선 (패치 67)"
NEED = "def excel_copy_to_mgt("
ENCODINGS = ("utf-8", "cp949")

A_OLD = u'''        beam_h = (y_gaps[0] + y_gaps[1]) if len(y_gaps) > 1 else 0.0
    else:
        ls = x_gaps[0]
        beam_w = 0.0; rs = 0.0; beam_h = 0.0
'''
A_NEW = u'''        beam_h = (y_gaps[0] + y_gaps[1]) if len(y_gaps) > 1 else 0.0
        # 보 하단 = 보 폭 구간 안의 수평선 (패치 67). 끝점 Y 로만 세면 보 옆면 선이
        # 슬래브 하단에 몇 mm 못 미칠 때 그 끝점이 보 하단으로 잡힌다 (보 높이 216 등).
        _bx0 = xs[1]; _bx1 = xs[2]
        _sb = ys_desc[0] - st
        _bb = []
        for (_x1, _y1), (_x2, _y2) in line_pairs:
            if abs(_y2 - _y1) > tol or abs(_x2 - _x1) <= tol:
                continue
            if min(_x1, _x2) < _bx0 - tol or max(_x1, _x2) > _bx1 + tol:
                continue
            _ym = (_y1 + _y2) / 2.0
            if _ym < _sb - tol:
                _bb.append(_ym)
        if _bb:
            beam_h = ys_desc[0] - max(_bb)
    else:
        ls = x_gaps[0]
        beam_w = 0.0; rs = 0.0; beam_h = 0.0
'''

PATCHES = [
    (u"A 보 하단 수평선", A_OLD, A_NEW),
]


def selftest():
    print(u"[자체테스트]")
    ok = True
    pre = u"def f(line_pairs, xs, ys_desc, y_gaps, st, tol=1.0):\n    if 1:\n"
    try:
        compile(pre + A_NEW + u"    return beam_h\n", "A", "exec")
        print(u"   O  A 문법")
    except SyntaxError as e:
        print(u"   X  A 문법: {0}".format(e))
        print(u"\n   => 실패")
        return False
    ns = {}
    exec(pre + A_NEW + u"    return beam_h\n", ns)
    f = ns["f"]
    xs = [0.0, 2930.0, 3930.0, 6375.93]
    top = 0.0
    lp = [((0.0, 0.0), (6375.93, 0.0)), ((0.0, -210.0), (2930.0, -210.0)),
          ((2930.0, -215.604), (2930.0, -1900.0)), ((2930.0, -1900.0), (3930.0, -1900.0)),
          ((3930.0, -1900.0), (3930.0, -210.0)), ((3930.0, -210.0), (6375.93, -210.0)),
          ((0.0, -7426.6), (6375.93, -8304.03))]
    ys_desc = [0.0, -210.0, -215.604, -1900.0, -7426.6, -8304.03]
    y_gaps = [ys_desc[k] - ys_desc[k + 1] for k in range(len(ys_desc) - 1)]
    got = f(lp, xs, ys_desc, y_gaps, 210.0)
    if abs(got - 1900.0) > 1e-6:
        print(u"   X  끝점 5.6 어긋남: 보 높이 {0}".format(got)); ok = False
    lp2 = [l for l in lp if l != ((2930.0, -1900.0), (3930.0, -1900.0))]
    got2 = f(lp2, xs, ys_desc, y_gaps, 210.0)
    if abs(got2 - 215.604) > 1e-6:
        print(u"   X  보 바닥선 없으면 예전 계산: {0}".format(got2)); ok = False
    if ok:
        print(u"   O  보 높이 1900 (예전 215.6) / 바닥선 없으면 예전 그대로")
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
        print(u"[중단] apply_excel_copy_to_mgt.py (패치 66) 까지 먼저 적용하세요.")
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
    print(u"[완료] 경사+보 단면읽기: 보 높이를 보 하단 수평선에서 읽습니다.")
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
