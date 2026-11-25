# -*- coding: utf-8 -*-
"""
apply_hide_console.py
[기능] 동바리 프로그램 실행 때 검은 CMD 창 안 뜨게

대상 : integrated.py (같은 폴더)
선행 : apply_opacity_hotkey.py 까지 적용본

[바뀌는 것]
  1) 프로그램이 켜지자마자 CMD(콘솔) 창을 숨긴다 (CONSOLE_HIDE = True)
     - 화면에 찍히던 내용(print, 오류)은 logs/console_시각.txt 에 그대로 남는다
     - 나중에 UI 명령창이 같은 내용을 받아 보여줄 수 있게 CONSOLE_LISTENERS 를 둔다
     - 숨기기 싫으면 CONSOLE_HIDE = False, 또는 환경변수 DONGBARI_CONSOLE=1
  2) 엑셀 실행(cscript) / 엑셀 프로세스 확인(tasklist, taskkill) 때
     검은 창이 번쩍 뜨지 않게 CREATE_NO_WINDOW
  ※ 더블클릭하면 시작 순간 0.x초 콘솔이 보였다 사라진다. 그것도 없애려면
     파일 이름을 integrated.pyw 로 바꾸거나 pythonw 로 실행 (이 패치로 그 경우도
     출력이 로그 파일에 남고, 엑셀 실행 때 창이 안 뜬다)

안전 : 자체테스트 -> 앵커 전수 확인(각 1곳) -> 자동 백업 -> 치환 ->
       py_compile -> 실패 시 원복
사용 : python apply_hide_console.py   (또는 더블클릭)
"""
import os
import sys
import shutil
import datetime
import py_compile

TARGET = "integrated.py"
GUARD = "def console_hide_and_tee("
NEED = "class OpacityHotkey("
ENCODINGS = ("utf-8", "cp949")

A_OLD = u'''def main():
    import traceback
'''
A_NEW = r'''# ============================================================
# CMD(콘솔) 창 숨김 + 출력은 로그 파일 / UI 명령창으로
# ============================================================
CONSOLE_HIDE = True           # False 면 예전처럼 CMD 창 보임
CONSOLE_LISTENERS = []        # UI 명령창 등: fn(text) 를 넣으면 출력이 전달된다
_CONSOLE_LOG = [None]
_NO_WINDOW = 0x08000000 if os.name == "nt" else 0     # subprocess: 창 안 띄움


class _ConsoleTee(object):
    """print / 오류 출력을 원래 콘솔(있으면) + 로그 파일 + 리스너로 나눠 보낸다."""

    def __init__(self, orig, fobj):
        self.orig = orig
        self.f = fobj

    def write(self, s):
        if not s:
            return 0
        if self.orig is not None:
            try:
                self.orig.write(s)
            except Exception:
                pass
        if self.f is not None:
            try:
                self.f.write(s)
                self.f.flush()
            except Exception:
                pass
        for fn in list(CONSOLE_LISTENERS):
            try:
                fn(s)
            except Exception:
                pass
        return len(s)

    def flush(self):
        for o in (self.orig, self.f):
            try:
                if o is not None:
                    o.flush()
            except Exception:
                pass

    def isatty(self):
        return False

    @property
    def encoding(self):
        return "utf-8"


def console_hide_and_tee():
    """프로그램 시작 때 1회. 콘솔 숨김 + 출력 복제. 실패해도 프로그램은 그대로."""
    import sys as _sys
    if _CONSOLE_LOG[0] is not None:
        return
    try:
        d = os.path.join(os.getcwd(), "logs")
        if not os.path.exists(d):
            os.makedirs(d)
        ts = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
        _CONSOLE_LOG[0] = os.path.join(d, "console_{0}.txt".format(ts))
        f = io.open(_CONSOLE_LOG[0], "w", encoding="utf-8")
        _sys.stdout = _ConsoleTee(_sys.stdout, f)
        _sys.stderr = _ConsoleTee(_sys.stderr, f)
    except Exception:
        pass
    if not CONSOLE_HIDE or os.environ.get("DONGBARI_CONSOLE") == "1" or os.name != "nt":
        return
    try:
        import ctypes
        h = ctypes.windll.kernel32.GetConsoleWindow()
        if h:
            ctypes.windll.user32.ShowWindow(h, 0)        # SW_HIDE
            print(u"[콘솔] CMD 창 숨김 - 출력은 {0}".format(_CONSOLE_LOG[0]))
    except Exception as e:
        print(u"[콘솔] 숨기기 실패: {0}".format(e))


def main():
    import traceback
'''

B_OLD = u'''    root = tk.Tk()
    root.withdraw()  # 메인 창 숨김
'''
B_NEW = u'''    console_hide_and_tee()          # CMD 창 숨김 (출력은 logs/console_*.txt)
    root = tk.Tk()
    root.withdraw()  # 메인 창 숨김
'''

C_OLD = u'''        r = subprocess.run(["tasklist", "/FI", "IMAGENAME eq EXCEL.EXE",
                            "/FO", "CSV", "/NH"],
                           capture_output=True, text=True)
'''
C_NEW = u'''        r = subprocess.run(["tasklist", "/FI", "IMAGENAME eq EXCEL.EXE",
                            "/FO", "CSV", "/NH"],
                           capture_output=True, text=True,
                           creationflags=_NO_WINDOW)
'''

D_OLD = u'''            subprocess.run(["taskkill", "/PID", str(pid), "/F"],
                           capture_output=True, text=True)
'''
D_NEW = u'''            subprocess.run(["taskkill", "/PID", str(pid), "/F"],
                           capture_output=True, text=True,
                           creationflags=_NO_WINDOW)
'''

E_OLD = u'''        result = subprocess.run(["cscript","//NoLogo",vbs_path],
                                capture_output=True, text=True, timeout=VBS_TIMEOUT)
'''
E_NEW = u'''        result = subprocess.run(["cscript","//NoLogo",vbs_path],
                                capture_output=True, text=True, timeout=VBS_TIMEOUT,
                                creationflags=_NO_WINDOW)
'''

PATCHES = [
    (u"A 콘솔 숨김 / 출력 복제 함수", A_OLD, A_NEW),
    (u"B 프로그램 시작 때 숨김", B_OLD, B_NEW),
    (u"C tasklist 창 안 띄움", C_OLD, C_NEW),
    (u"D taskkill 창 안 띄움", D_OLD, D_NEW),
    (u"E cscript(엑셀) 창 안 띄움", E_OLD, E_NEW),
]


def selftest():
    print(u"[자체테스트]")
    ok = True
    import io as _io
    import datetime as _dt
    ns = {"os": os, "io": _io, "datetime": _dt}
    src = A_NEW.split(u"def main():")[0]
    try:
        exec(compile(src, "<A>", "exec"), ns)
        print(u"   O  기능 코드 문법")
    except SyntaxError as e:
        print(u"   X  기능 코드 문법: {0}".format(e))
        return False
    got = []
    ns["CONSOLE_LISTENERS"].append(got.append)
    buf = _io.StringIO()
    t = ns["_ConsoleTee"](None, buf)            # pythonw 처럼 원래 출력 없음
    t.write(u"한글 출력\n")
    if buf.getvalue() != u"한글 출력\n" or got != [u"한글 출력\n"]:
        print(u"   X  출력 복제: {0} / {1}".format(buf.getvalue(), got)); ok = False
    else:
        print(u"   O  출력이 로그 파일 + 리스너로 (원래 콘솔이 없어도)")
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
        print(u"[중단] apply_opacity_hotkey.py 까지 먼저 적용하세요.")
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
    print(u"[완료] 다음 실행부터 CMD 창이 숨겨집니다 (출력은 logs/console_*.txt).")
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
