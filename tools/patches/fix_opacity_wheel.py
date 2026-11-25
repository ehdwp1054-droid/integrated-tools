# -*- coding: utf-8 -*-
"""
fix_opacity_wheel.py
투명도 조절을 Alt + 마우스 휠로 (패치 40)

대상 : integrated.py (같은 폴더)
선행 : fix_stair_y_mix.py 까지 적용본 (패치 1~39)

[바뀌는 것]
  Alt 누른 채 휠 위로   -> 마우스 아래 창 더 선명하게 (+10%)
  Alt 누른 채 휠 아래로 -> 마우스 아래 창 더 흐리게   (-10%)
  Alt 누른 채 휠 클릭   -> 마우스 아래 창 원래대로
  기존 Ctrl+Alt+Z / X / 1~9 / A / Q 는 그대로 동작 (지금 앞에 있는 창 기준)

[방식]
  단축키 스레드에 저수준 마우스 훅(WH_MOUSE_LL)을 건다.
  훅 안에서는 '어느 창, 위/아래/클릭' 만 같은 스레드로 메시지로 넘기고 바로 돌아온다
  (훅이 느리면 윈도우가 마우스 전체를 버벅이게 하므로).
  실제 투명도 변경은 단축키 스레드 메시지 루프에서 한다. 화면 표시(OSD)는 지금처럼
  큐 -> tkinter after 로만 넘긴다 (Tk 는 메인 스레드에서만 만짐).
  Alt 를 놓을 때 대상 프로그램 메뉴가 열리지 않게 빈 키(0xE8)를 한 번 눌러 둔다.
  Alt + 휠 은 대상 프로그램으로 보내지 않는다 (먹는다).
  OPH_WHEEL = False 로 끌 수 있다.

안전 : 자체테스트 -> 앵커 전수 확인(각 1곳) -> 자동 백업 -> 치환 ->
       py_compile -> 실패 시 원복
사용 : python fix_opacity_wheel.py   (또는 더블클릭)
"""
import os
import sys
import shutil
import datetime
import py_compile

TARGET = "integrated.py"
GUARD = "OPH_WHEEL = "
NEED = "def _stair_y_mixed("
ENCODINGS = ("utf-8", "cp949")

A_OLD = u'''OPH_OSD_MS = 700             # 화면 표시 시간 (ms)
'''
A_NEW = u'''OPH_OSD_MS = 700             # 화면 표시 시간 (ms)
OPH_WHEEL = True             # Alt + 마우스 휠 로 조절 (마우스 아래 창). False 면 끔
_OPH_WM_WHEEL = 0x8051       # 훅 -> 단축키 스레드 메시지 (WM_APP + 0x51)
'''

B_OLD = u'''        self.tid = self.w.k.GetCurrentThreadId()
        ready.set()
        acts = dict((x[0], x[3]) for x in OPH_HOTKEYS)
        msg = self.w.wt.MSG()
        while u.GetMessageW(self.w.c.byref(msg), None, 0, 0) > 0:
            if msg.message != 0x0312:       # WM_HOTKEY
                continue
'''
B_NEW = u'''        self.tid = self.w.k.GetCurrentThreadId()
        self.hook = None
        if OPH_WHEEL:
            try:
                self._wheel_hook_on()
            except Exception as e:
                self.failed.append(u"Alt+휠 ({0})".format(e))
        ready.set()
        acts = dict((x[0], x[3]) for x in OPH_HOTKEYS)
        msg = self.w.wt.MSG()
        while u.GetMessageW(self.w.c.byref(msg), None, 0, 0) > 0:
            if msg.message == _OPH_WM_WHEEL:
                try:
                    self._wheel_do(int(msg.wParam), msg.lParam)
                except Exception as e:
                    self.q.put(u"투명도 오류: {0}".format(e))
                continue
            if msg.message != 0x0312:       # WM_HOTKEY
                continue
'''

C_OLD = u'''        for hid, _m, _v, _a, _d in OPH_HOTKEYS:
            u.UnregisterHotKey(None, hid)
        self.running = False
'''
C_NEW = u'''        for hid, _m, _v, _a, _d in OPH_HOTKEYS:
            u.UnregisterHotKey(None, hid)
        self._wheel_hook_off()
        self.running = False

    # ── Alt + 마우스 휠 (저수준 마우스 훅, 단축키 스레드에서 건다) ──
    def _wheel_hook_on(self):
        c = self.w.c; wt = self.w.wt; u = self.w.u; k = self.w.k

        class _MSLL(c.Structure):
            _fields_ = [("pt", wt.POINT), ("mouseData", wt.DWORD), ("flags", wt.DWORD),
                        ("time", wt.DWORD), ("extra", c.c_size_t)]
        HOOKPROC = c.WINFUNCTYPE(c.c_ssize_t, c.c_int, wt.WPARAM, wt.LPARAM)
        u.SetWindowsHookExW.restype = c.c_void_p
        u.SetWindowsHookExW.argtypes = [c.c_int, HOOKPROC, c.c_void_p, wt.DWORD]
        u.CallNextHookEx.restype = c.c_ssize_t
        u.CallNextHookEx.argtypes = [c.c_void_p, c.c_int, wt.WPARAM, wt.LPARAM]
        u.UnhookWindowsHookEx.argtypes = [c.c_void_p]
        u.GetAsyncKeyState.restype = c.c_short
        u.GetAsyncKeyState.argtypes = [c.c_int]
        u.WindowFromPoint.restype = wt.HWND
        u.WindowFromPoint.argtypes = [wt.POINT]
        u.keybd_event.argtypes = [wt.BYTE, wt.BYTE, wt.DWORD, c.c_size_t]
        k.GetModuleHandleW.restype = c.c_void_p
        k.GetModuleHandleW.argtypes = [c.c_wchar_p]
        tid = self.tid
        self._mdown = False
        ptr = c.POINTER(_MSLL)

        def _proc(n, wp, lp):
            # 여기서는 무거운 일 금지: 어느 창 / 무슨 동작 만 넘기고 바로 돌아온다
            try:
                if n == 0:
                    if wp == 0x0208 and self._mdown:            # 휠 클릭 뗌 (짝 맞추기)
                        self._mdown = False
                        return 1
                    if u.GetAsyncKeyState(0x12) & 0x8000:       # Alt 누름
                        ms = c.cast(lp, ptr).contents
                        if not ms.flags & 0x1:                  # 다른 프로그램이 흉내낸 입력 제외
                            if wp == 0x020A:                    # WM_MOUSEWHEEL
                                d = c.c_short((ms.mouseData >> 16) & 0xFFFF).value
                                hw = u.WindowFromPoint(ms.pt) or 0
                                u.PostThreadMessageW(tid, _OPH_WM_WHEEL, 1 if d > 0 else 2, hw)
                                return 1
                            if wp == 0x0207:                    # 휠 클릭
                                self._mdown = True
                                hw = u.WindowFromPoint(ms.pt) or 0
                                u.PostThreadMessageW(tid, _OPH_WM_WHEEL, 3, hw)
                                return 1
            except Exception:
                pass
            return u.CallNextHookEx(None, n, wp, lp)

        self._hookproc = HOOKPROC(_proc)    # 참조 유지 (안 하면 GC 로 튕김)
        h = u.SetWindowsHookExW(14, self._hookproc, k.GetModuleHandleW(None), 0)
        if not h:
            raise OSError(u"마우스 훅 등록 실패")
        self.hook = h

    def _wheel_hook_off(self):
        if getattr(self, "hook", None):
            try:
                self.w.u.UnhookWindowsHookEx(self.hook)
            except Exception:
                pass
            self.hook = None

    def _wheel_do(self, kind, hwnd):
        """kind 1=선명하게 2=흐리게 3=원래대로, hwnd=마우스 아래 창."""
        u = self.w.u
        # Alt 를 뗄 때 대상 프로그램의 메뉴가 열리지 않게 빈 키를 한 번 눌러 둔다
        try:
            u.keybd_event(0xE8, 0, 0, 0); u.keybd_event(0xE8, 0, 0x2, 0)
        except Exception:
            pass
        if not hwnd:
            return
        h = u.GetAncestor(hwnd, 2) or hwnd
        if h == self.osd_hwnd or self.w.class_name(h) in self.SKIP:
            return
        if kind == 3:
            r = self.apply(h, 100)
        else:
            r = self.apply(h, self.current(h) + (OPH_STEP if kind == 1 else -OPH_STEP))
        self.q.put(u"이 창은 바꿀 수 없습니다 (관리자 권한 창?)" if r is None
                   else u"투명도 {0}%".format(r))
'''

D_OLD = u'''                   if self.failed else u"투명도 조절 켜짐  (Ctrl+Alt+Z / X, 끄기 Ctrl+Alt+Q)")'''
D_NEW = u'''                   if self.failed else (u"투명도 조절 켜짐  (Alt + 휠, 휠 클릭 = 원래대로)" if OPH_WHEEL
                                        else u"투명도 조절 켜짐  (Ctrl+Alt+Z / X, 끄기 Ctrl+Alt+Q)"))'''

E_OLD = u'''            print(u"[투명도] 단축키: Ctrl+Alt+Z 흐리게 / X 선명하게 / 1~9 10~90% / "'''
E_NEW = u'''            if OPH_WHEEL:
                print(u"[투명도] Alt + 휠 위 / 아래: 마우스 아래 창 선명하게 / 흐리게, "
                      u"Alt + 휠 클릭: 원래대로")
            print(u"[투명도] 단축키: Ctrl+Alt+Z 흐리게 / X 선명하게 / 1~9 10~90% / "'''

PATCHES = [
    (u"A 설정값", A_OLD, A_NEW),
    (u"B 메시지 루프", B_OLD, B_NEW),
    (u"C 훅 함수", C_OLD, C_NEW),
    (u"D 시작 표시", D_OLD, D_NEW),
    (u"E 안내 출력", E_OLD, E_NEW),
]


def selftest():
    """바뀐 조각이 문법상 맞는지, _wheel_do 가 올바르게 움직이는지 가짜 창으로 확인."""
    print(u"[자체테스트]")
    ok = True
    import textwrap
    for name, _o, new in PATCHES:
        frag = textwrap.dedent(new)
        try:
            if name.startswith(u"B"):
                frag = u"def f(self, ready):\n    u=None\n" + textwrap.indent(textwrap.dedent(new), u"    ") \
                       + u"        pass\n"
            elif name.startswith(u"D"):
                frag = u"x = (1\n" + new + u"\n"
            elif name.startswith(u"E"):
                frag = u"if 1:\n" + new + u"u\"\")\n"
            elif name.startswith(u"C"):
                frag = u"class K(object):\n    def f(self):\n" + new
            compile(frag, name, "exec")
            print(u"   O  {0} 문법".format(name))
        except SyntaxError as e:
            print(u"   X  {0} 문법: {1}".format(name, e)); ok = False

    # _wheel_do 동작 (가짜 user32)
    ns = {"OPH_STEP": 10, "OPH_MIN_PCT": 10}
    body = C_NEW.split(u"    def _wheel_do(")[1]
    src = u"class H(object):\n    SKIP = {'Shell_TrayWnd'}\n    def _wheel_do(" + body
    exec(compile(src, "wd", "exec"), ns)

    class U(object):
        def __init__(s): s.keys = []
        def keybd_event(s, *a): s.keys.append(a)
        def GetAncestor(s, h, f): return h + 1000

    class W(object):
        def __init__(s): s.u = U()
        def class_name(s, h): return "Shell_TrayWnd" if h == 1005 else "AfxFrame"

    import queue as _q
    hh = ns["H"](); hh.w = W(); hh.osd_hwnd = 9999; hh.q = _q.Queue(); hh.pct = {}
    hh.current = lambda h: hh.pct.get(h, 100)

    def _apply(h, p):
        p = max(10, min(100, int(p))); hh.pct[h] = p; return p
    hh.apply = _apply
    hh._wheel_do(2, 7); hh._wheel_do(2, 7); hh._wheel_do(1, 7)
    r1 = hh.pct.get(1007)
    hh._wheel_do(3, 7); r2 = hh.pct.get(1007)
    hh._wheel_do(2, 5)                     # 작업표시줄 -> 무시
    good = (r1 == 90 and r2 == 100 and 1005 not in hh.pct and len(hh.w.u.keys) == 10)
    print(u"   {0}  흐리게 2번 + 선명 1번 = {1}%, 휠 클릭 = {2}%, 작업표시줄 무시, 메뉴 막기 키 {3}회".format(
        u"O" if good else u"X", r1, r2, len(hh.w.u.keys) // 2))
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
        print(u"[중단] fix_stair_y_mix.py 까지 먼저 적용하세요.")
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
    print(u"[완료] Alt + 휠 위 / 아래 = 마우스 아래 창 선명 / 흐리게, Alt + 휠 클릭 = 원래대로")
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
