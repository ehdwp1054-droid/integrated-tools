# -*- coding: utf-8 -*-
r"""
apply_bb_floor_mgt_brace.py
[MGT] B-B 바닥 피트 - 피트끼리 칸의 맨 아래 Y 가새 빠짐 수정 (패치 82)

대상 : integrated.py (같은 폴더)
선행 : apply_bb_floor_preview.py (패치 81)

[원인]
  generate_mgt_slope_beam(floor_y) 의 Y 수평재(conn_y)가 하부 가변 링크(yext)를 기둥 단위로 모아 비교했다.
  피트 기둥 두 개가 각자 반대편 높은 이웃에게서 같은 높이의 링크를 받으면,
  피트-피트 사이에도 그 높이에 가짜 Y 수평재가 생겨 맨 아래 칸이 1725 -> 1077 + 648 로 쪼개짐
  -> 1077 은 가새 높이(BRACE_V)가 아니라 그 칸 가새가 빠짐. 도면(draw_section_stair)은 정상.
[바뀌는 것]
  가변 링크는 바닥이 다른 바로 그 두 기둥 사이에만 건다 (도면과 같음).
  예: 직각 피트 YS 6400 - 가새 132 -> 140, 가짜 수평재 8개 없어짐, 부재 수 1070 그대로.
  B-B 바닥(floor_y)을 안 쓰는 MGT 는 그대로.

안전 : 자체테스트 -> 앵커 전수 확인(각 1곳) -> 자동 백업 -> 치환 ->
       py_compile -> 실패 시 원복
사용 : python apply_bb_floor_mgt_brace.py   (또는 더블클릭)
"""
import os
import sys
import shutil
import datetime
import py_compile

TARGET = "integrated.py"
GUARD = "패치 82: 하부 가변 링크(yext)는 바닥이 다른 바로 그 이웃 사이에만"
NEED = "def bb_floor_preview("
ENCODINGS = ("utf-8", "cp949")

PATCHES = []


def P(name, a, b):
    PATCHES.append((name, a, b))


P(u"A: generate_mgt_slope_beam conn_y - 가변 링크는 바닥이 다른 그 두 기둥 사이만",
u'''    def conn_y(xi, yi):
        a = _zy(col[(xi, yi)])
        rb = set(round(v, 3) for v in _zy(col[(xi, yi + 1)]))
        return sorted(set(v for v in a if round(v, 3) in rb))
''',
u'''    def _zyb(c):
        return [v for v in c["zset"]
                if round(v, 6) in c["zbase"] and v < c["ztop"] - 1e-6]

    def conn_y(xi, yi):
        # 패치 82: 하부 가변 링크(yext)는 바닥이 다른 바로 그 이웃 사이에만 건다 (도면 draw_section_stair 와 같음).
        # 예전: 양쪽 기둥이 각자 다른 이웃에게서 받은 yext 가 같은 높이면 피트-피트 사이에도 가짜 Y 수평재
        # -> 그 칸 맨 아래 가새 높이가 BRACE_V 에서 벗어나 가새 빠짐.
        ca = col[(xi, yi)]; cb = col[(xi, yi + 1)]
        rb = set(round(v, 3) for v in _zyb(cb))
        out = dict((round(v, 3), v) for v in _zyb(ca) if round(v, 3) in rb)
        if abs(ca["fr"] - cb["fr"]) > 1e-6:
            _yc = max(ca["jacktop"], cb["jacktop"])
            if _yc < min(ca["ztop"], cb["ztop"]) - 1e-6:
                out.setdefault(round(_yc, 3), _yc)
        return [out[k] for k in sorted(out)]
''')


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
    i0 = out.index("    def _zyb(c):")
    i1 = out.index("        return [out[k] for k in sorted(out)]\n", i0) + len("        return [out[k] for k in sorted(out)]\n")
    code = "\n".join(ln[4:] for ln in out[i0:i1].split("\n"))
    # 높은 기둥(0) - 피트(1) - 피트(2) - 높은 기둥(3), 같은 base 5475, 피트 1000
    def mk(fr, jt, zs, yext):
        return {"fr": fr, "jacktop": jt, "ztop": 6000.0, "zset": set(zs),
                "zbase": set(round(v, 6) for v in zs), "yext": set(yext)}
    hi = [1377.0, 2025.0, 3750.0, 5475.0, 6000.0]
    pt = [300.0, 2025.0, 3750.0, 5475.0, 6000.0]
    col = {(0, 0): mk(1000.0, 1377.0, hi, []), (0, 1): mk(0.0, 300.0, pt, [1377.0]),
           (0, 2): mk(0.0, 300.0, pt, [1377.0]), (0, 3): mk(1000.0, 1377.0, hi, [])}
    ns = {"col": col}
    exec(compile(code, "selftest", "exec"), ns)
    r01 = ns["conn_y"](0, 0); r12 = ns["conn_y"](0, 1)
    ok1 = r12 == [300.0, 2025.0, 3750.0, 5475.0]
    print(u"   {0}  피트-피트 Y 수평재 {1} (가짜 1377 없음)".format(u"O" if ok1 else u"X", r12))
    ok2 = 1377.0 in r01 and 300.0 not in r01
    print(u"   {0}  높은-피트 가변 링크 {1}".format(u"O" if ok2 else u"X", r01))
    return ok1 and ok2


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
        print(u"[중단] apply_bb_floor_preview.py (패치 81) 까지 먼저 적용하세요.")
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
    print(u"[완료] B-B 바닥 피트 MGT 의 Y 가새가 도면과 같아집니다.")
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
