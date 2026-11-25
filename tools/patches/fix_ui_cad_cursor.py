# -*- coding: utf-8 -*-
"""
fix_ui_cad_cursor.py
[UI 3단계 수정] 십자선을 화면 끝까지 그리던 방식 -> 작은 CAD 커서로

대상 : integrated.py (같은 폴더)
선행 : apply_ui_3_modelspace.py 까지 적용본

[증상]
  십자선을 화면 끝까지 1px 프레임으로 덧그려서, 글자 / 입력칸 근처에서 선이 깨지거나
  늦게 따라온다.

[고치는 것]
  덧그리는 선을 없애고, 마우스 커서 자체를 CAD 모양으로 바꾼다.
    작은 십자선(팔 12px) + 픽박스(9x9) + 가운데 한 점 비움, 흰 선에 검은 테두리
    -> 검은 모형공간 / 밝은 칸 어디서나 보이고, 깨지거나 늦게 따라오지 않는다
  커서 파일(.cur)은 실행 때 임시 폴더에 만들어 쓴다 (dongbari_cad_cursor.cur).
  크기 조절: CAD_CURSOR_ARM (팔 길이, 최대 15) / CAD_CURSOR_BOX (픽박스 반 크기)
  끄기: CAD_MS_CROSSHAIR = False (보통 화살표)
  스크롤바 위에서는 보통 화살표. 모형공간 바탕 / 격자 / UCS 는 그대로.

안전 : 자체테스트 -> 앵커 전수 확인(각 1곳) -> 자동 백업 -> 치환 ->
       py_compile -> 실패 시 원복
사용 : python fix_ui_cad_cursor.py   (또는 더블클릭)
"""
import os
import sys
import shutil
import datetime
import py_compile

TARGET = "integrated.py"
GUARD = "def cad_cursor_file("
NEED = "def cad_modelspace("
ENCODINGS = ("utf-8", "cp949")

A_OLD = r'''class _CadCrosshair(object):
    """
    탭 영역 위의 CAD 십자선. 1px 프레임으로 그리고, 마우스 주변(CAD_MS_GAP)은 비워서
    클릭이 아래 위젯으로 가게 한다. 시스템 마우스는 숨긴다(cursor='none').
    """

    def __init__(self, dialog, notebook, pages):
        self.d = dialog; self.nb = notebook; self.pages = list(pages)
        self.parts = {}
        self.cur_none = "none"
        self.shown = None
        for p in self.pages:
            fr = [tk.Frame(p, bg=CAD_MS["cross"], bd=0, highlightthickness=0) for _ in range(8)]
            for f in fr:
                f._cad_cross = True
            self.parts[str(p)] = fr
            self._set_cursor(p)
        dialog.bind_all("<Motion>", self.motion, add="+")
        dialog.bind_all("<Leave>", self.motion, add="+")
        notebook.bind("<<NotebookTabChanged>>", lambda e: self.hide(), add="+")

    def _set_cursor(self, w):
        for c in w.winfo_children():
            self._set_cursor(c)
        if w.winfo_class() == "Scrollbar":
            return
        try:
            w.config(cursor=self.cur_none)
        except Exception:
            try:
                self.cur_none = "crosshair"
                w.config(cursor=self.cur_none)
            except Exception:
                pass

    def hide(self):
        for fr in self.parts.values():
            for f in fr:
                try:
                    f.place_forget()
                except Exception:
                    pass
        self.shown = None

    def motion(self, e=None):
        try:
            if not CAD_MS_CROSSHAIR or not self.d.winfo_exists():
                return
            page = self.nb.nametowidget(self.nb.select())
            fr = self.parts.get(str(page))
            if fr is None:
                return self.hide()
            px, py = self.d.winfo_pointerxy()
            x0 = page.winfo_rootx(); y0 = page.winfo_rooty()
            W = page.winfo_width(); H = page.winfo_height()
            if not (x0 <= px < x0 + W and y0 <= py < y0 + H):
                return self.hide()
            under = self.d.winfo_containing(px, py)
            if under is None or under.winfo_toplevel() is not self.d.winfo_toplevel() \
                    or under.winfo_class() == "Scrollbar":
                return self.hide()
            if self.shown is not None and self.shown != str(page):
                self.hide()
            x = px - x0; y = py - y0; g = CAD_MS_GAP; b = CAD_MS_PICK
            geo = [(0, y, max(0, x - g), 1), (x + g, y, max(0, W - x - g), 1),
                   (x, 0, 1, max(0, y - g)), (x, y + g, 1, max(0, H - y - g)),
                   (x - b, y - b, 2 * b + 1, 1), (x - b, y + b, 2 * b + 1, 1),
                   (x - b, y - b, 1, 2 * b + 1), (x + b, y - b, 1, 2 * b + 1)]
            for f, (gx, gy, gw, gh) in zip(fr, geo):
                if gw <= 0 or gh <= 0:
                    f.place_forget()
                else:
                    f.place(x=gx, y=gy, width=gw, height=gh)
                    f.lift()
            self.shown = str(page)
        except Exception:
            pass


'''
A_NEW = r'''CAD_CURSOR_ARM = 12        # 십자선 팔 길이 (px, 최대 15)
CAD_CURSOR_BOX = 4         # 픽박스 반 크기 (px)


def cad_cursor_file():
    """
    CAD 커서(작은 십자선 + 픽박스) .cur 파일을 임시 폴더에 만들고 Tk 커서 이름을 돌려준다.
    흰 선에 검은 테두리 - 검은 바탕 / 밝은 칸 어디서나 보인다. 윈도우가 아니면 'crosshair'.
    """
    if os.name != "nt":
        return "crosshair"
    import struct, tempfile
    N = 32; c = 15; A = max(4, min(15, int(CAD_CURSOR_ARM))); B = max(2, min(8, int(CAD_CURSOR_BOX)))
    white = set()
    for d in range(-A, A + 1):
        white.add((c + d, c)); white.add((c, c + d))
    for d in range(-B, B + 1):
        white.add((c + d, c - B)); white.add((c + d, c + B))
        white.add((c - B, c + d)); white.add((c + B, c + d))
    white.discard((c, c))                       # 가운데 한 점은 비워 둠 (정확히 찍는 점)
    black = set()
    for (x, y) in white:
        for dx in (-1, 0, 1):
            for dy in (-1, 0, 1):
                p = (x + dx, y + dy)
                if p not in white and 0 <= p[0] < N and 0 <= p[1] < N:
                    black.add(p)
    xor = bytearray(); andm = bytearray()
    for row in range(N - 1, -1, -1):            # 아래에서 위로
        xb = 0; ab = 0
        for col in range(N):
            bit = 1 << (31 - col)
            if (col, row) in white:
                xb |= bit
            elif (col, row) in black:
                pass
            else:
                ab |= bit                       # 투명
        xor += struct.pack(">I", xb); andm += struct.pack(">I", ab)
    bih = struct.pack("<IiiHHIIiiII", 40, N, N * 2, 1, 1, 0, len(xor) + len(andm), 0, 0, 2, 0)
    pal = struct.pack("<BBBBBBBB", 0, 0, 0, 0, 255, 255, 255, 0)
    img = bih + pal + bytes(xor) + bytes(andm)
    data = struct.pack("<HHH", 0, 2, 1) + struct.pack("<BBBBHHII", N, N, 0, 0, c, c, len(img), 22) + img
    path = os.path.join(tempfile.gettempdir(), "dongbari_cad_cursor.cur")
    with open(path, "wb") as f:
        f.write(data)
    path = path.replace("\\", "/")
    if " " in path:
        return "crosshair"                      # Tk 커서 이름은 공백 경로를 못 받는다
    return "@" + path


class _CadCrosshair(object):
    """
    탭 영역의 마우스를 CAD 커서(작은 십자선 + 픽박스)로. 커서 파일 하나라 덧그리는 선이 없다.
    스크롤바는 보통 화살표.
    """

    def __init__(self, dialog, notebook, pages):
        self.d = dialog
        self.shown = None
        try:
            self.cur = cad_cursor_file()
        except Exception as e:
            print(u"[UI] CAD 커서 만들기 실패 - 기본 십자: {0}".format(e))
            self.cur = "crosshair"
        for p in pages:
            self._set_cursor(p)
        self.shown = self.cur

    def _set_cursor(self, w):
        for c in w.winfo_children():
            self._set_cursor(c)
        if w.winfo_class() == "Scrollbar":
            return
        try:
            w.config(cursor=self.cur)
        except Exception:
            try:
                self.cur = "crosshair"
                w.config(cursor=self.cur)
            except Exception:
                pass

    def hide(self):
        pass


'''

PATCHES = [
    (u"A 십자선 -> CAD 커서 파일", A_OLD, A_NEW),
]


def selftest():
    print(u"[자체테스트]")
    ok = True
    import io as _io
    ns = {"os": os, "print": print}
    exec(compile(A_NEW.split(u"class _CadCrosshair")[0], "<A>", "exec"), ns)
    _real = os.name
    try:
        os.name = "nt"                  # 커서 파일 만들기만 시험 (어느 OS 에서든)
        cur = ns["cad_cursor_file"]()
    finally:
        os.name = _real
    path = cur[1:] if cur.startswith("@") else None
    try:
        data = open(path, "rb").read() if path else b""
        import struct
        r, t, n = struct.unpack("<HHH", data[:6])
        w, h, _c, _r, hx, hy, size, off = struct.unpack("<BBBBHHII", data[6:22])
        good = (t == 2 and n == 1 and w == 32 and h == 32 and (hx, hy) == (15, 15)
                and off == 22 and len(data) == 22 + size)
        print(u"   {0}  커서 파일 형식 (32x32, 중심 15,15, {1} bytes)".format(
            u"O" if good else u"X", len(data)))
        ok &= good
    except Exception as e:
        print(u"   X  커서 파일: {0}".format(e)); ok = False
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
        print(u"[중단] apply_ui_3_modelspace.py 까지 먼저 적용하세요.")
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
    print(u"[완료] 마우스가 CAD 커서(작은 십자선 + 픽박스)로 바뀝니다.")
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
