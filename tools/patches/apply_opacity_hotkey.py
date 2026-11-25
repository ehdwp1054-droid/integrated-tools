# -*- coding: utf-8 -*-
"""
apply_opacity_hotkey.py
[기능] 동바리 프로그램에 단축키 창 투명도 조절 기본 탑재

대상 : integrated.py (같은 폴더)
선행 : fix_plan_read_panels.py 까지 적용본

[바뀌는 것]
  프로그램을 켜면 단축키가 같이 등록된다 (지금 앞에 있는 창에 적용, 어떤 프로그램이든).
    Ctrl+Alt+Z      더 흐리게 (-10%, 최소 10%)
    Ctrl+Alt+X      더 선명하게 (+10%)
    Ctrl+Alt+1~9    10% ~ 90% 로 바로
    Ctrl+Alt+A      원래대로 (100%)
    Ctrl+Alt+Q      투명도 조절 끄기 (바꾼 창 전부 원래대로, 프로그램은 계속)
  - 투명도 변경은 단축키 스레드에서 바로 처리 -> ZWCAD 작도 / 엑셀 실행 중에도 동작
  - 화면 아래쪽에 '투명도 60%' 가 잠깐 뜬다 (포커스 안 가져감, 작도 중에는 끝나고 표시)
  - 프로그램이 끝나면 바꾼 창 전부 원래대로
  - 끄고 싶으면 OPACITY_HOTKEY_ON = False
  - 단축키를 다른 프로그램이 쓰고 있으면 콘솔에 '등록 실패' 만 알리고 프로그램은 그대로

안전 : 자체테스트 -> 앵커 전수 확인(각 1곳) -> 자동 백업 -> 치환 ->
       py_compile -> 실패 시 원복
사용 : python apply_opacity_hotkey.py   (또는 더블클릭)
"""
import os
import sys
import shutil
import datetime
import py_compile

TARGET = "integrated.py"
GUARD = "class OpacityHotkey("
NEED = "def build_plan_panels("
ENCODINGS = ("utf-8", "cp949")

A_OLD = u'''def main():
    import traceback
'''
A_NEW = r'''# ============================================================
# 단축키 창 투명도 조절 (Ctrl+Alt+Z / X / 1~9 / A, 끄기 Ctrl+Alt+Q)
#   - 투명도 변경은 단축키 스레드에서 바로 처리 (ZWCAD 작도 중에도 동작)
#   - 화면 표시('투명도 60%')만 tkinter 로 넘김. 표시창은 포커스를 뺏지 않는다
#   - 끌 때 / 프로그램 종료 때 바꾼 창 전부 원래대로
# ============================================================
OPACITY_HOTKEY_ON = True     # False 면 동바리 프로그램에서 켜지 않음
OPH_STEP = 10                # 한 번에 바뀌는 양 (%)
OPH_MIN_PCT = 10             # 이보다 더 흐려지지 않음
OPH_OSD_MS = 700             # 화면 표시 시간 (ms)

_OPH_MOD_ALT, _OPH_MOD_CTRL, _OPH_MOD_NOREPEAT = 0x0001, 0x0002, 0x4000
_OPH_CA = _OPH_MOD_CTRL | _OPH_MOD_ALT
# (id, 수정키, 가상키, 동작, 설명)
OPH_HOTKEYS = [
    (0x7A01, _OPH_CA, ord("Z"), ("step", -OPH_STEP), u"Ctrl+Alt+Z  더 흐리게"),
    (0x7A02, _OPH_CA, ord("X"), ("step", +OPH_STEP), u"Ctrl+Alt+X  더 선명하게"),
    (0x7A03, _OPH_CA, ord("A"), ("set", 100), u"Ctrl+Alt+A  원래대로"),
    (0x7A04, _OPH_CA, ord("Q"), ("quit", 0), u"Ctrl+Alt+Q  투명도 조절 끄기"),
] + [(0x7A10 + _n, _OPH_CA, ord(str(_n)), ("set", _n * 10),
      u"Ctrl+Alt+{0}  {0}0%".format(_n)) for _n in range(1, 10)]


class _OphWin(object):
    """Win32 호출 모음 (윈도우가 아니면 ok=False)."""

    def __init__(self):
        import ctypes
        import ctypes.wintypes as wt
        self.ok = False
        try:
            self.u = ctypes.WinDLL("user32", use_last_error=True)
            self.k = ctypes.WinDLL("kernel32", use_last_error=True)
        except Exception:
            return
        self.c = ctypes; self.wt = wt
        u = self.u
        lp = ctypes.c_ssize_t
        if ctypes.sizeof(ctypes.c_void_p) == 8:
            self.getwl = u.GetWindowLongPtrW; self.setwl = u.SetWindowLongPtrW
        else:
            self.getwl = u.GetWindowLongW; self.setwl = u.SetWindowLongW
        self.getwl.restype = lp; self.getwl.argtypes = [wt.HWND, ctypes.c_int]
        self.setwl.restype = lp; self.setwl.argtypes = [wt.HWND, ctypes.c_int, lp]
        u.GetForegroundWindow.restype = wt.HWND
        u.GetAncestor.restype = wt.HWND
        u.GetAncestor.argtypes = [wt.HWND, wt.UINT]
        u.IsWindow.argtypes = [wt.HWND]
        u.SetLayeredWindowAttributes.argtypes = [wt.HWND, wt.COLORREF, wt.BYTE, wt.DWORD]
        u.GetLayeredWindowAttributes.argtypes = [wt.HWND, ctypes.POINTER(wt.COLORREF),
                                                 ctypes.POINTER(wt.BYTE),
                                                 ctypes.POINTER(wt.DWORD)]
        u.RegisterHotKey.argtypes = [wt.HWND, ctypes.c_int, wt.UINT, wt.UINT]
        u.UnregisterHotKey.argtypes = [wt.HWND, ctypes.c_int]
        u.GetClassNameW.argtypes = [wt.HWND, wt.LPWSTR, ctypes.c_int]
        u.PostThreadMessageW.argtypes = [wt.DWORD, wt.UINT, wt.WPARAM, wt.LPARAM]
        u.ShowWindow.argtypes = [wt.HWND, ctypes.c_int]
        u.SetWindowPos.argtypes = [wt.HWND, wt.HWND, ctypes.c_int, ctypes.c_int,
                                   ctypes.c_int, ctypes.c_int, wt.UINT]
        self.ok = True

    def class_name(self, hwnd):
        buf = self.c.create_unicode_buffer(256)
        self.u.GetClassNameW(hwnd, buf, 256)
        return buf.value

    def layered_alpha(self, hwnd):
        a = self.wt.BYTE(); f = self.wt.DWORD()
        if self.u.GetLayeredWindowAttributes(hwnd, None, self.c.byref(a),
                                             self.c.byref(f)) and (f.value & 0x2):
            return a.value
        return None


class OpacityHotkey(object):
    """
    단축키로 '지금 앞에 있는 창' 의 투명도를 바꾼다.
    start(root) : 단축키 등록 + 표시창 준비 (root 는 tkinter 루트)
    stop()      : 단축키 해제 + 바꾼 창 전부 원래대로
    """
    GWL_EXSTYLE = -20
    WS_EX_LAYERED = 0x00080000
    WS_EX_TOOLWINDOW = 0x00000080
    WS_EX_NOACTIVATE = 0x08000000
    WS_EX_TOPMOST = 0x00000008
    SKIP = {"Progman", "WorkerW", "Shell_TrayWnd", "Shell_SecondaryTrayWnd",
            "DV2ControlHost", "TaskListThumbnailWnd"}

    def __init__(self):
        self.w = _OphWin()
        self.orig = {}          # hwnd -> (원래 exstyle, 원래 alpha 또는 None)
        self.pct = {}           # hwnd -> 지금 %
        self.tid = None
        self.failed = []
        self.osd_hwnd = None
        self.running = False
        import queue
        self.q = queue.Queue()  # 표시할 글

    # ── 투명도 ──
    def target(self):
        u = self.w.u
        h = u.GetForegroundWindow()
        if not h:
            return None
        r = u.GetAncestor(h, 2) or h
        if r == self.osd_hwnd or self.w.class_name(r) in self.SKIP:
            return None
        return r

    def current(self, h):
        if h in self.pct:
            return self.pct[h]
        if self.w.getwl(h, self.GWL_EXSTYLE) & self.WS_EX_LAYERED:
            a = self.w.layered_alpha(h)
            if a is not None:
                return int(round(a * 100.0 / 255))
        return 100

    def apply(self, h, pct):
        u = self.w.u
        if not u.IsWindow(h):
            return None
        pct = max(OPH_MIN_PCT, min(100, int(pct)))
        ex = self.w.getwl(h, self.GWL_EXSTYLE)
        if h not in self.orig:
            self.orig[h] = (ex, self.w.layered_alpha(h) if ex & self.WS_EX_LAYERED else None)
        if pct >= 100:
            self.restore(h)
            return 100
        if not ex & self.WS_EX_LAYERED:
            self.w.setwl(h, self.GWL_EXSTYLE, ex | self.WS_EX_LAYERED)
        if not u.SetLayeredWindowAttributes(h, 0, int(round(pct * 255 / 100.0)), 0x2):
            return None
        self.pct[h] = pct
        return pct

    def restore(self, h):
        ex, alpha = self.orig.pop(h, (None, None))
        self.pct.pop(h, None)
        if ex is None or not self.w.u.IsWindow(h):
            return
        if alpha is not None:
            self.w.u.SetLayeredWindowAttributes(h, 0, alpha, 0x2)
        else:
            self.w.u.SetLayeredWindowAttributes(h, 0, 255, 0x2)
            self.w.setwl(h, self.GWL_EXSTYLE, ex)

    def restore_all(self):
        for h in list(self.orig):
            try:
                self.restore(h)
            except Exception:
                pass

    # ── 단축키 스레드 (변경은 여기서 바로 - 메인 화면이 멈춰 있어도 동작) ──
    def _thread(self, ready):
        u = self.w.u
        for hid, mod, vk, _a, desc in OPH_HOTKEYS:
            if not u.RegisterHotKey(None, hid, mod | _OPH_MOD_NOREPEAT, vk):
                if not u.RegisterHotKey(None, hid, mod, vk):
                    self.failed.append(desc)
        self.tid = self.w.k.GetCurrentThreadId()
        ready.set()
        acts = dict((x[0], x[3]) for x in OPH_HOTKEYS)
        msg = self.w.wt.MSG()
        while u.GetMessageW(self.w.c.byref(msg), None, 0, 0) > 0:
            if msg.message != 0x0312:       # WM_HOTKEY
                continue
            kind, val = acts.get(int(msg.wParam), (None, None))
            try:
                if kind == "quit":
                    self.restore_all()
                    self.q.put(u"투명도 조절 꺼짐 - 원래대로")
                    break
                h = self.target()
                if h is None:
                    continue
                r = (self.apply(h, self.current(h) + val) if kind == "step"
                     else self.apply(h, val))
                self.q.put(u"이 창은 바꿀 수 없습니다 (관리자 권한 창?)" if r is None
                           else u"투명도 {0}%".format(r))
            except Exception as e:
                self.q.put(u"투명도 오류: {0}".format(e))
        for hid, _m, _v, _a, _d in OPH_HOTKEYS:
            u.UnregisterHotKey(None, hid)
        self.running = False

    def start(self, root):
        if not self.w.ok:
            return False
        import threading
        ready = threading.Event()
        th = threading.Thread(target=self._thread, args=(ready,))
        th.daemon = True
        th.start()
        ready.wait(2.0)
        self.running = True
        self._make_osd(root)
        self.q.put(u"단축키 일부 등록 실패: " + u", ".join(d.split()[0] for d in self.failed)
                   if self.failed else u"투명도 조절 켜짐  (Ctrl+Alt+Z / X, 끄기 Ctrl+Alt+Q)")
        return True

    def stop(self):
        if self.tid and self.running:
            self.w.u.PostThreadMessageW(self.tid, 0x0012, 0, 0)   # WM_QUIT
        self.restore_all()

    # ── 표시창 (포커스 안 뺏음) ──
    def _make_osd(self, root):
        import tkinter as _tk
        self.root = root
        osd = _tk.Toplevel(root)
        osd.overrideredirect(True)
        try:
            osd.attributes("-topmost", True)
            osd.attributes("-alpha", 0.85)
        except Exception:
            pass
        self.lab = _tk.Label(osd, text=u" ", font=(u"맑은 고딕", 16, "bold"),
                             fg="#ffffff", bg="#222222", padx=18, pady=8)
        self.lab.pack()
        # 화면 밖에 실제로 한 번 띄워 창(글자 포함)을 만든 뒤, 포커스 안 받는 속성을 주고 숨긴다
        osd.geometry("+-4000+-4000")
        osd.update()
        self.osd = osd
        try:
            self.osd_hwnd = int(osd.wm_frame(), 16)
        except Exception:
            self.osd_hwnd = osd.winfo_id()
        hw = self.osd_hwnd
        ex = self.w.getwl(hw, self.GWL_EXSTYLE)
        self.w.setwl(hw, self.GWL_EXSTYLE,
                     ex | self.WS_EX_NOACTIVATE | self.WS_EX_TOOLWINDOW | self.WS_EX_TOPMOST)
        self.w.u.ShowWindow(hw, 0)          # SW_HIDE
        self._hide_job = None
        root.after(30, self._poll)

    def _show(self, text):
        u = self.w.u
        self.lab.config(text=text)
        self.osd.update_idletasks()
        w = self.osd.winfo_reqwidth(); h = self.osd.winfo_reqheight()
        sw = self.osd.winfo_screenwidth(); sh = self.osd.winfo_screenheight()
        x = (sw - w) // 2; y = int(sh * 0.8) - h // 2
        hw = self.osd_hwnd
        # 포커스 없이 보이기: HWND_TOPMOST(-1), SWP_NOACTIVATE 0x10 | SWP_SHOWWINDOW 0x40
        u.SetWindowPos(hw, -1, x, y, w, h, 0x10 | 0x40)
        u.ShowWindow(hw, 4)                 # SW_SHOWNOACTIVATE
        if self._hide_job:
            self.root.after_cancel(self._hide_job)
        self._hide_job = self.root.after(OPH_OSD_MS, lambda: u.ShowWindow(hw, 0))

    def _poll(self):
        import queue
        try:
            while True:
                t = self.q.get_nowait()
                try:
                    self._show(t)
                except Exception:
                    pass
                print(u"[투명도] " + t)
        except queue.Empty:
            pass
        try:
            self.root.after(50, self._poll)
        except Exception:
            pass


_OPH = None


def opacity_hotkey_start(root):
    """프로그램 시작 때 호출. 실패해도 프로그램은 그대로 돈다."""
    global _OPH
    if not OPACITY_HOTKEY_ON or _OPH is not None:
        return _OPH
    try:
        _OPH = OpacityHotkey()
        if _OPH.start(root):
            import atexit
            atexit.register(_OPH.restore_all)
            print(u"[투명도] 단축키: Ctrl+Alt+Z 흐리게 / X 선명하게 / 1~9 10~90% / "
                  u"A 원래대로 / Q 끄기")
            if _OPH.failed:
                print(u"[투명도] 등록 실패(다른 프로그램이 사용 중): " + u", ".join(_OPH.failed))
        else:
            _OPH = None
    except Exception as e:
        print(u"[투명도] 시작 실패 - 기능 없이 진행: {0}".format(e))
        _OPH = None
    return _OPH


def opacity_hotkey_stop():
    """프로그램 끝날 때 호출. 바꾼 창 전부 원래대로."""
    global _OPH
    if _OPH is not None:
        try:
            _OPH.stop()
        except Exception:
            pass
    _OPH = None



def main():
    import traceback
'''

B_OLD = u'''    root = tk.Tk()
    root.withdraw()  # 메인 창 숨김

    log_init()
'''
B_NEW = u'''    root = tk.Tk()
    root.withdraw()  # 메인 창 숨김

    log_init()
    opacity_hotkey_start(root)      # 단축키 창 투명도 조절 (Ctrl+Alt+Z / X ...)
'''

C_OLD = u'''    finally:
        root.destroy()


if __name__=="__main__":
    main()
'''
C_NEW = u'''    finally:
        opacity_hotkey_stop()       # 바꾼 창 전부 원래대로
        root.destroy()


if __name__=="__main__":
    main()
'''

PATCHES = [
    (u"A 투명도 조절 기능", A_OLD, A_NEW),
    (u"B 프로그램 시작 때 켜기", B_OLD, B_NEW),
    (u"C 프로그램 끝날 때 원래대로", C_OLD, C_NEW),
]


def selftest():
    print(u"[자체테스트]")
    ok = True
    try:
        compile(A_NEW + u"    pass\n", "<A>", "exec")
        print(u"   O  기능 코드 문법")
    except SyntaxError as e:
        print(u"   X  기능 코드 문법: {0}".format(e)); ok = False
    ns = {}
    exec(compile(A_NEW.split(u"def main():")[0], "<A>", "exec"), ns)
    keys = [(h[1], h[2]) for h in ns["OPH_HOTKEYS"]]
    if len(set(keys)) != len(keys) or len(keys) != 13:
        print(u"   X  단축키 중복/개수 {0}".format(len(keys))); ok = False
    else:
        print(u"   O  단축키 13개 (Z / X / A / Q / 1~9), 중복 없음")
    if ns["opacity_hotkey_start"] is None:
        ok = False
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
        print(u"[중단] fix_plan_read_panels.py 까지 먼저 적용하세요.")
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
    print(u"[완료] 동바리 프로그램을 켜면 단축키 투명도 조절이 같이 켜집니다.")
    print(u"       Ctrl+Alt+Z 흐리게 / X 선명하게 / 1~9 / A 원래대로 / Q 끄기")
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
