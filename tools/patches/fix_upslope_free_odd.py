# -*- coding: utf-8 -*-
"""
fix_upslope_free_odd.py
[수정] 상부경사(보 없음) 미지지 과다 경고 - 도면의 '어긋남 한 단' 수평재를 빼고 세던 문제

대상 : integrated.py (같은 폴더)
선행 : fix_ui_cad_cursor.py 까지 적용본

[증상]
  상부경사는 옆 기둥과 상부재 상단(jjo)이 어긋나는 칸에 '낮은 쪽 상부재 상단 높이에
  수평재 한 단'을 도면 / MGT 에 넣는다 (UPSLOPE_LINK_ODD, 높은 쪽 기둥은 상부재 몸통에 클램프).
  그런데 미지지 길이 계산(upslope_free_lengths)은 이 한 단을 빼고 세서,
  낙차가 크면 실제보다 길게 나와 실행 때 '미지지 과다' 확인 창 / 탭3 빨강이 뜬다.
    예) LS 7000 / 낙차 1200 : 지금 최대 미지지 2090 (경고)  ->  실제 도면 기준 583

[고치는 것]
  upslope_free_lengths 가 도면과 같은 조건으로 그 한 단을 넣고 센다.
    (두 기둥 jjo 가 다르고, 낮은 쪽 jjo 가 이미 걸린 최상단 수평재보다 높으면 그 높이에 한 단)
  이 함수를 쓰는 곳 모두 같이 맞춰진다:
    상부경사 실행 때 확인 창 / 탭3 상태색 / 엑셀 요약표 / 상부경사+보 (이미 반영돼 있어 결과 같음)
  도면 / MGT / 엑셀 값은 바뀌지 않는다 (판정만).

안전 : 자체테스트 -> 앵커 전수 확인(각 1곳) -> 자동 백업 -> 치환 ->
       py_compile -> 실패 시 원복
사용 : python fix_upslope_free_odd.py   (또는 더블클릭)
"""
import os
import sys
import shutil
import datetime
import py_compile

TARGET = "integrated.py"
GUARD = "# 도면과 같은 '어긋남 한 단' 포함"
NEED = "def cad_cursor_file("
ENCODINGS = ("utf-8", "cp949")

A_OLD = u'''def upslope_free_lengths(x_ordered, cols, spans):
    """
    기둥별 실제 미지지 길이 = 유헤드 상단 - (그 기둥이 참여하는 최상단 수평재 레벨).
    양옆 스팬 중 더 높은 곳에서 잡히면 그만큼 짧아진다.
    """
    out = {}
    for k, x in enumerate(x_ordered):
'''
A_NEW = u'''def upslope_free_lengths(x_ordered, cols, spans):
    """
    기둥별 실제 미지지 길이 = 유헤드 상단 - (그 기둥이 참여하는 최상단 수평재 레벨).
    양옆 스팬 중 더 높은 곳에서 잡히면 그만큼 짧아진다.
    """
    # 도면과 같은 '어긋남 한 단' 포함 (UPSLOPE_LINK_ODD):
    # 두 기둥 상부재 상단(jjo)이 다르면 낮은 쪽 jjo 높이에 수평재 한 단이 걸린다
    # (draw_section_upslope / generate_mgt_upslope 와 같은 조건). 이미 들어 있으면 그대로.
    _sp = []
    for k in range(len(spans)):
        lv = list(spans[k] or [])
        try:
            if UPSLOPE_LINK_ODD and k + 1 < len(x_ordered):
                a = cols[x_ordered[k]]; b = cols[x_ordered[k + 1]]
                if abs(a["jjo"] - b["jjo"]) > 1e-6:
                    lo = min(a["jjo"], b["jjo"])
                    if not lv or lo > max(lv) + 1e-6:
                        lv.append(lo)
        except Exception:
            pass
        _sp.append(lv)
    spans = _sp
    out = {}
    for k, x in enumerate(x_ordered):
'''

PATCHES = [
    (u"A 미지지 계산에 '어긋남 한 단' 포함", A_OLD, A_NEW),
]


def selftest():
    print(u"[자체테스트]")
    ok = True
    src = A_NEW + u'''        tops = []
        if k > 0 and spans[k - 1]:
            tops.append(max(spans[k - 1]))
        if k < len(spans) and spans[k]:
            tops.append(max(spans[k]))
        hi = max(tops) if tops else cols[x]["p17top"]
        out[x] = cols[x]["head"] - hi
    return out
'''
    ns = {"UPSLOPE_LINK_ODD": True}
    exec(compile(src, "<A>", "exec"), ns)
    f = ns["upslope_free_lengths"]
    # 두 기둥: 왼쪽 P17 2개 + 상부재(jjo 4100), 오른쪽 P17 2개 + 더 긴 상부재(jjo 4950)
    cols = {0.0: {"jjo": 4100.0, "head": 4400.0, "p17top": 3640.0},
            1219.0: {"jjo": 4950.0, "head": 5300.0, "p17top": 3640.0}}
    spans = [[190.0, 1915.0, 3640.0]]
    fr = f([0.0, 1219.0], cols, spans)
    if abs(fr[1219.0] - (5300.0 - 4100.0)) > 1e-6:
        print(u"   X  높은 쪽 미지지 {0} (기대 1200)".format(fr[1219.0])); ok = False
    else:
        print(u"   O  어긋난 칸: 높은 쪽 미지지 1660 -> 1200 (낮은 쪽 jjo 에 한 단)")
    fr2 = f([0.0, 1219.0], cols, [[190.0, 1915.0, 3640.0, 4100.0]])
    if fr2 != fr:
        print(u"   X  이미 들어 있으면 같아야 함"); ok = False
    else:
        print(u"   O  이미 한 단이 들어 있으면(상부경사+보) 결과 같음")
    ns["UPSLOPE_LINK_ODD"] = False
    fr3 = f([0.0, 1219.0], cols, spans)
    if abs(fr3[1219.0] - (5300.0 - 3640.0)) > 1e-6:
        print(u"   X  UPSLOPE_LINK_ODD=False 면 예전대로여야 함"); ok = False
    else:
        print(u"   O  UPSLOPE_LINK_ODD = False 면 예전 계산 그대로")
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
        print(u"[중단] fix_ui_cad_cursor.py 까지 먼저 적용하세요.")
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
    print(u"[완료] 상부경사 미지지 판정이 도면의 '어긋남 한 단' 수평재까지 셉니다.")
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
