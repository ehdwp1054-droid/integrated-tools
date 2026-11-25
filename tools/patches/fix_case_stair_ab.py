# -*- coding: utf-8 -*-
"""
fix_case_stair_ab.py
[케이스 2단계 보완] 계단 단면을 A-A(앞) / B-B(뒤) 구분해서 읽기 (패치 44)

대상 : integrated.py (같은 폴더)
선행 : fix_case_stair_detect.py 까지 적용본 (패치 1~43)

[증상]  단면읽기 자동 판별이 계단이면 무조건 A-A 로 읽었다.
        B-B(뒤) 단면을 골라도 A-A 를 덮어쓰고 B-B 는 미읽음
        -> 도면은 B-B 를 'A-A 반대 방향' 으로 가정해 그림 (앞뒤 구분 없음).
[고치는 것]
  계단으로 판별되면 매번 묻는다:  예 = A-A (앞) / 아니오 = B-B (뒤) / 취소
  B-B 도 A-A 와 같은 정리된 계단 선(선 기울기 정리 + 디딤판 사슬)으로 읽는다.
  결과 창에 '읽은 단면: A-A (앞)' 처럼 표시.
  [B-B읽기] 버튼도 단면읽기가 대신하므로 화면에서 숨긴다 (CASE_AUTO_READ=False 면 그대로).

안전 : 자체테스트 -> 앵커 전수 확인(각 1곳) -> 자동 백업 -> 치환 ->
       py_compile -> 실패 시 원복
사용 : python fix_case_stair_ab.py   (또는 더블클릭)
"""
import os
import sys
import shutil
import datetime
import py_compile

TARGET = "integrated.py"
GUARD = u"예 = A-A (앞)"
NEED = "def find_stair_chain("
ENCODINGS = ("utf-8", "cp949")

A_OLD = u'''        def _make_auto_read(_i, _sec, _slope_btn, _aa_btn, _ups_btn, _sb_btn, _sync, _cv,
                            _stv=None):
'''
A_NEW = u'''        def _make_auto_read(_i, _sec, _slope_btn, _aa_btn, _ups_btn, _sb_btn, _sync, _cv,
                            _stv=None, _bb_btn=None):
'''

B_OLD = u'''                elif c == "stair":
                    steps = [(_aa_btn.invoke, r.get("stair_lines") or lp)]
'''
B_NEW = u'''                elif c == "stair":
                    # 앞(A-A) / 뒤(B-B) 는 선 모양으로 알 수 없으므로 매번 묻는다
                    _ans = messagebox.askyesnocancel(
                        u"계단 단면 - A-A / B-B",
                        u"계단 단면입니다.\\n{0}\\n\\n어느 단면으로 읽을까요?\\n\\n"
                        u"예 = A-A (앞)\\n아니오 = B-B (뒤)\\n취소 = 읽지 않음".format(r["why"]))
                    if _ans is None:
                        return
                    if _ans or _bb_btn is None:
                        steps = [(_aa_btn.invoke, r.get("stair_lines") or lp)]
                        r["why"] = r["why"] + u"\\n읽은 단면: A-A (앞)"
                    else:
                        steps = [(_bb_btn.invoke, r.get("stair_lines") or lp)]
                        r["why"] = r["why"] + u"\\n읽은 단면: B-B (뒤)"
'''

C_OLD = u'''                sb_btn, _case_sync, _case_v, stair_v))'''
C_NEW = u'''                sb_btn, _case_sync, _case_v, stair_v, stair_bb_off_btn))'''

D_OLD = u'''            for _hb in (slope_read_btn, stair_read_btn, _ups_read_btn):'''
D_NEW = u'''            for _hb in (slope_read_btn, stair_read_btn, _ups_read_btn, stair_bb_off_btn):'''

PATCHES = [
    (u"A 자동 판별에 B-B 버튼 받기", A_OLD, A_NEW),
    (u"B 계단이면 A-A / B-B 묻기", B_OLD, B_NEW),
    (u"C B-B 버튼 연결", C_OLD, C_NEW),
    (u"D B-B읽기 버튼 숨김", D_OLD, D_NEW),
]


def selftest():
    print(u"[자체테스트]")
    ok = True
    for name, _o, new in PATCHES:
        if name.startswith(u"A"):
            frag = u"def g():\n" + new + u"            pass\n"
        elif name.startswith(u"B"):
            frag = u"def g():\n    if 1:\n                if 0:\n                    pass\n" + new
        elif name.startswith(u"C"):
            frag = u"f(g(1,\n" + new + u"\n"
        else:
            frag = u"if 1:\n    if 1:\n" + new + u"\n                pass\n"
        try:
            compile(frag, name, "exec")
            print(u"   O  {0} 문법".format(name))
        except SyntaxError as e:
            print(u"   X  {0} 문법: {1}".format(name, e)); ok = False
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
        print(u"[중단] fix_case_stair_detect.py 까지 먼저 적용하세요.")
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
    print(u"[완료] 계단 단면은 단면읽기 때 A-A (앞) / B-B (뒤) 를 묻습니다.")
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
