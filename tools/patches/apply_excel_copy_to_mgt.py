# -*- coding: utf-8 -*-
"""
apply_excel_copy_to_mgt.py
[실행] 엑셀 기입이 끝난 파일을 MGT 폴더에 같은 이름으로 복사 (패치 66, 사용자 요청)

대상 : integrated.py (같은 폴더)
선행 : apply_stair_cc_default_high.py (패치 65)

[바뀌는 것]
  run_all: 엑셀(run_vba) 이 저장 / 닫기까지 끝나면 그 파일을 MGT 폴더
  (프로그램 폴더 / MGT, danmyun_N.txt 가 생기는 곳) 에 같은 파일명으로 복사한다.
  실행할 때마다 덮어쓴다 (MGT 와 같은 실행의 결과가 늘 같이 있게).
  재실행(한 단면) 도 엑셀은 전 단면을 다시 기입하므로 같이 복사한다.
  완료 창에 "엑셀 사본 : MGT\파일명" 한 줄을 붙인다.
  복사가 실패해도 (사본이 엑셀에 열려 있음 등) 경고만 남기고 도면 / MGT 는 그대로 진행.
  원본 엑셀 / 기입 내용 / 도면 / MGT 는 바뀌지 않는다.

안전 : 자체테스트 -> 앵커 전수 확인(각 1곳) -> 자동 백업 -> 치환 ->
       py_compile -> 실패 시 원복
사용 : python apply_excel_copy_to_mgt.py   (또는 더블클릭)
"""
import os
import sys
import shutil
import datetime
import py_compile

TARGET = "integrated.py"
GUARD = "def excel_copy_to_mgt("
NEED = "# C-C 절단 위치: 기본 H (패치 65)"
ENCODINGS = ("utf-8", "cp949")

# ── A: 복사 함수 (run_all 앞) ──
A_OLD = u'''def run_all(inp, excel_path, total_qty, display_qty, parent=None, only=None):
'''
A_NEW = u'''def excel_copy_to_mgt(excel_path, mgt_dir):
    """
    기입이 끝난 엑셀을 MGT 폴더에 같은 파일명으로 복사한다 (덮어씀).
    반환: 복사한 경로, 실패하면 None (경고만 남기고 실행은 계속).
    """
    try:
        if not os.path.isdir(mgt_dir):
            os.makedirs(mgt_dir)
        dst = os.path.join(mgt_dir, os.path.basename(excel_path))
        if os.path.normcase(os.path.abspath(dst)) == os.path.normcase(os.path.abspath(excel_path)):
            return dst                  # 엑셀이 이미 MGT 폴더에 있음
        shutil.copy2(excel_path, dst)
        print(u"[엑셀 사본] {0}".format(dst))
        return dst
    except Exception as e:
        print(u"[엑셀 사본 실패] {0} (사본이 엑셀에 열려 있으면 닫고 다시 실행하세요)".format(e))
        return None


def run_all(inp, excel_path, total_qty, display_qty, parent=None, only=None):
'''

# ── B: 엑셀 기입 직후 복사 ──
B_OLD = u'''    print(u"\\n[ZWCAD] 도면 생성 중...")
'''
B_NEW = u'''    # 기입이 끝난 엑셀을 MGT 와 같은 폴더에 같은 이름으로 남긴다 (패치 66)
    _xl_copy = excel_copy_to_mgt(excel_path, os.path.join(os.getcwd(), "MGT"))
    _xl_note = (u"\\n· 엑셀 사본 : MGT\\\\{0}".format(os.path.basename(_xl_copy))
                if _xl_copy else u"\\n· 엑셀 사본 : 실패 (콘솔 로그 참고)")

    print(u"\\n[ZWCAD] 도면 생성 중...")
'''

# ── C: 재실행 완료 창 ──
C_OLD = u'''                    u"옛 도형은 직접 지워주세요.".format(
                        _only, _x_begin, RERUN_OY), parent=parent)
'''
C_NEW = u'''                    u"옛 도형은 직접 지워주세요.".format(
                        _only, _x_begin, RERUN_OY) + _xl_note, parent=parent)
'''

# ── D: 전체 완료 창 ──
D_OLD = u'''                            u"Excel 기입 + 도면 생성 완료!\\n단면 {0}개".format(display_qty),
'''
D_NEW = u'''                            u"Excel 기입 + 도면 생성 완료!\\n단면 {0}개".format(display_qty)
                            + _xl_note,
'''

PATCHES = [
    (u"A 복사 함수", A_OLD, A_NEW),
    (u"B 기입 직후 복사", B_OLD, B_NEW),
    (u"C 재실행 완료 창", C_OLD, C_NEW),
    (u"D 전체 완료 창", D_OLD, D_NEW),
]


def selftest():
    print(u"[자체테스트]")
    ok = True
    wrap = {
        u"A": lambda n: n + u"    pass\n",
        u"B": lambda n: u"def f(excel_path, os):\n" + n,
        u"C": lambda n: u"def f():\n    if 1:\n        if 1:\n            if 1:\n"
                        u"                messagebox.showinfo(u\"\",\n" + n,
        u"D": lambda n: u"def f():\n    if 1:\n        messagebox.showinfo(u\"\",\n" + n
                        + u"                            parent=parent)\n",
    }
    for name, _o, new in PATCHES:
        try:
            compile(wrap[name.split()[0]](new), name, "exec")
            print(u"   O  {0} 문법".format(name))
        except SyntaxError as e:
            print(u"   X  {0} 문법: {1}".format(name, e)); ok = False
    if not ok:
        print(u"\n   => 실패")
        return False
    import tempfile
    ns = {"os": os, "shutil": shutil}
    exec(A_NEW + u"    pass\n", ns)
    cp = ns["excel_copy_to_mgt"]
    d = tempfile.mkdtemp()
    try:
        src = os.path.join(d, u"검토서.xlsm")
        with open(src, "wb") as f:
            f.write(b"v1")
        mgt = os.path.join(d, "MGT")
        dst = cp(src, mgt)
        if dst != os.path.join(mgt, u"검토서.xlsm") or open(dst, "rb").read() != b"v1":
            print(u"   X  복사 {0}".format(dst)); ok = False
        with open(src, "wb") as f:
            f.write(b"v2")
        if cp(src, mgt) != dst or open(dst, "rb").read() != b"v2":
            print(u"   X  덮어쓰기"); ok = False
        if cp(os.path.join(d, u"없음.xlsm"), mgt) is not None:
            print(u"   X  원본 없으면 None 이어야 함"); ok = False
        if cp(dst, mgt) != dst or open(dst, "rb").read() != b"v2":
            print(u"   X  MGT 폴더 안 원본"); ok = False
    finally:
        shutil.rmtree(d, ignore_errors=True)
    if ok:
        print(u"   O  MGT 폴더 생성 + 같은 이름 복사 / 덮어쓰기 / 실패 시 None / 같은 파일")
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
        print(u"[중단] apply_stair_cc_default_high.py (패치 65) 까지 먼저 적용하세요.")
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
    print(u"[완료] 실행 뒤 기입된 엑셀을 MGT 폴더에 같은 이름으로 복사합니다.")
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
