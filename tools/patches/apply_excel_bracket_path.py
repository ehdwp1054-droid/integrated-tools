# -*- coding: utf-8 -*-
r"""
apply_excel_bracket_path.py
[엑셀] 경로에 [ ] 가 있으면 '파일 열기 실패' 나던 문제 (패치 70)

대상 : integrated.py (같은 폴더)
선행 : apply_wall_tie_color6.py (패치 69)

[원인]
  파일 선택창은 C:/Users/... 처럼 '/' 경로를 돌려준다. Excel(Workbooks.Open)은 '/' 경로에
  '[' 가 섞이면 인터넷 주소로 보고 C:\//Users/...%5b...%5d... 로 바꿔 찾다가 실패한다.
  파일 이름 자체에도 [ ] 가 있으면 Excel 은 그 이름을 외부참조 기호로도 쓴다.

[바뀌는 것]
  1. 엑셀 경로를 항상 Windows 형식(C:\Users\...)으로 바꿔서 연다 (os.path.normpath).
  2. 경로(폴더 / 파일 이름)에 [ 또는 ] 가 있으면:
     %TEMP%\dongbari_xl\dongbari_work.xlsm 으로 복사 -> 거기서 기입 / 매크로 / 저장 ->
     끝나면 원래 파일에 덮어쓴다. 실패하면 원본은 그대로 (백업도 그대로).
     덮어쓰기 실패(원본이 엑셀에 열려 있음 등)면 오류 창 + 임시 결과 파일 위치 안내.
  [ ] 가 없는 경로는 1번만 달라진다 (같은 파일을 연다). 기입 내용 / 매크로 순서는 그대로.

안전 : 자체테스트 -> 앵커 전수 확인(각 1곳) -> 자동 백업 -> 치환 ->
       py_compile -> 실패 시 원복
사용 : python apply_excel_bracket_path.py   (또는 더블클릭)
"""
import os
import sys
import shutil
import datetime
import py_compile
import tempfile

TARGET = "integrated.py"
GUARD = "def excel_work_copy("
NEED = "WALL_TIE_COLOR  = 6          # 도면 색(ACI) (패치 69)"
ENCODINGS = ("utf-8", "cp949")

A_OLD = u"""def run_vba(excel_path,"""
A_NEW = u"""# ── 경로에 [ ] 가 있는 엑셀 (패치 70) ──
# Excel 은 '/' 경로에 '[' 가 섞이면 인터넷 주소로 보고 %5b 로 바꿔 찾다가 실패한다.
# 경로는 항상 Windows 형식으로, [ ] 가 있으면 괄호 없는 임시 사본에서 기입한 뒤 되돌려 쓴다.
EXCEL_WORK_DIR = u"dongbari_xl"
EXCEL_WORK_STEM = u"dongbari_work"


def excel_path_unsafe(path):
    return (u"[" in path) or (u"]" in path)


def excel_work_copy(excel_path):
    \"\"\"반환 (원래 경로, 엑셀이 열 경로). 사본을 못 만들면 (원래 경로, None).\"\"\"
    real = os.path.normpath(os.path.abspath(excel_path))
    if not excel_path_unsafe(real):
        return real, real
    try:
        d = os.path.join(os.environ.get("TEMP", r"C:\\Temp"), EXCEL_WORK_DIR)
        if not os.path.isdir(d):
            os.makedirs(d)
        work = os.path.join(d, EXCEL_WORK_STEM + os.path.splitext(real)[1])
        for nm in (os.path.basename(work), u"~$" + os.path.basename(work)):
            fp = os.path.join(d, nm)
            if os.path.exists(fp):
                try:
                    os.remove(fp)
                except Exception:
                    pass
        shutil.copy2(real, work)
        print(u"[엑셀] 경로에 [ ] 가 있어 임시 사본에서 기입합니다: {0}".format(work))
        return real, work
    except Exception as e:
        print(u"[엑셀] 임시 사본 만들기 실패: {0}".format(e))
        return real, None


def excel_work_return(real, work):
    \"\"\"임시 사본을 원래 파일에 덮어쓴다. 반환 (성공, 오류 문구).\"\"\"
    if work is None or work == real:
        return True, u""
    try:
        shutil.copy2(work, real)
        print(u"[엑셀] 결과를 원래 파일에 덮어썼습니다: {0}".format(real))
        return True, u""
    except Exception as e:
        return False, u"{0}".format(e)


def run_vba(excel_path,"""

B_OLD = u"""    backup_excel_file(excel_path, keep=5)
"""
B_NEW = u"""    backup_excel_file(excel_path, keep=5)
    # 경로 Windows 형식 + [ ] 면 임시 사본 (패치 70)
    _xl_real, _xl_work = excel_work_copy(excel_path)
    if _xl_work is None:
        messagebox.showerror(u"VBA 실행 오류",
                             u"경로에 [ ] 가 있어 임시 사본을 만들려 했지만 실패했습니다.\\n"
                             u"콘솔 로그를 확인하세요.")
        return False
"""

C_OLD = u"""Workbooks.Open("{0}")'.format(excel_path))"""
C_NEW = u"""Workbooks.Open("{0}")'.format(_xl_work))"""

D_OLD = u"""    # 정상 종료여도 혹시 남아 있으면 정리한다 (Quit 직후 잠깐 남는 경우가 있다)
    kill_new_excel(before)
    return True
"""
D_NEW = u"""    # 정상 종료여도 혹시 남아 있으면 정리한다 (Quit 직후 잠깐 남는 경우가 있다)
    kill_new_excel(before)
    # 임시 사본에서 기입했으면 원래 파일에 덮어쓴다 (패치 70)
    _ok_ret, _ret_err = excel_work_return(_xl_real, _xl_work)
    if not _ok_ret:
        _m = (u"엑셀 기입은 끝났지만 원래 파일에 덮어쓰지 못했습니다.\\n"
              u"(원래 파일이 엑셀에 열려 있으면 닫고 다시 실행하세요)\\n\\n"
              u"원래 파일: {0}\\n결과 파일: {1}\\n\\n{2}").format(_xl_real, _xl_work, _ret_err)
        print(u"[VBA 오류]: " + _m)
        messagebox.showerror(u"VBA 실행 오류", _m)
        return False
    return True
"""

PATCHES = [
    (u"A 임시 사본 함수", A_OLD, A_NEW),
    (u"B run_vba 시작", B_OLD, B_NEW),
    (u"C Workbooks.Open 경로", C_OLD, C_NEW),
    (u"D 끝나면 되돌려 쓰기", D_OLD, D_NEW),
]


def selftest():
    print(u"[자체테스트]")
    try:
        compile(A_NEW + u" a, b):\n    pass\n", "A", "exec")
        compile(u"def f(excel_path, before, lines):\n" + B_NEW
                + u"    lines.append(u'  Set wb = objExcel." + C_NEW + u"\n"
                + D_NEW, "BCD", "exec")
        print(u"   O  A / B / C / D 문법")
    except SyntaxError as e:
        print(u"   X  문법: {0}".format(e))
        print(u"\n   => 실패")
        return False
    ok = True
    ns = {"os": os, "shutil": shutil}
    exec(A_NEW + u" a):\n    pass\n", ns)
    tmp = tempfile.mkdtemp()
    old_temp = os.environ.get("TEMP")
    os.environ["TEMP"] = os.path.join(tmp, "T")
    try:
        os.makedirs(os.environ["TEMP"])
        fd = os.path.join(tmp, u"[교산 A1블럭] 민간참여")
        os.makedirs(fd)
        src = os.path.join(fd, u"해석([교산 A1블럭]).xlsm")
        with open(src, "wb") as f:
            f.write(b"OLD")
        real, work = ns["excel_work_copy"](src.replace(os.sep, "/"))
        if real != os.path.normpath(src) or work is None or ns["excel_path_unsafe"](work):
            print(u"   X  사본 경로 {0}".format(work)); ok = False
        else:
            print(u"   O  [ ] 경로 -> 괄호 없는 임시 사본")
            with open(work, "wb") as f:
                f.write(b"NEW")
            r = ns["excel_work_return"](real, work)
            with open(src, "rb") as f:
                got = f.read()
            if not r[0] or got != b"NEW":
                print(u"   X  되돌려 쓰기 {0}".format(r)); ok = False
            else:
                print(u"   O  기입 결과가 원래 파일에 덮어써짐")
        plain = os.path.join(tmp, u"일반", u"a.xlsm")
        r2 = ns["excel_work_copy"](plain.replace(os.sep, "/"))
        if r2 != (os.path.normpath(plain), os.path.normpath(plain)):
            print(u"   X  일반 경로 {0}".format(r2)); ok = False
        else:
            print(u"   O  [ ] 없는 경로 -> 사본 없이 그 파일 (Windows 형식 경로)")
    finally:
        if old_temp is None:
            os.environ.pop("TEMP", None)
        else:
            os.environ["TEMP"] = old_temp
        shutil.rmtree(tmp, ignore_errors=True)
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
        print(u"[중단] apply_wall_tie_color6.py (패치 69) 까지 먼저 적용하세요.")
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
    print(u"[완료] 경로에 [ ] 가 있는 엑셀도 엽니다 (임시 사본에서 기입 후 원래 파일에 덮어씀).")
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
