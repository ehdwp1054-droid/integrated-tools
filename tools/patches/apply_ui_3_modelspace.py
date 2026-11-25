# -*- coding: utf-8 -*-
"""
apply_ui_3_modelspace.py
[UI 3단계] 입력 탭을 ZWCAD 모형공간처럼 + CAD 십자선 마우스

대상 : integrated.py (같은 폴더)
선행 : apply_ui_2_review.py 까지 적용본

[바뀌는 것]
  - 단면정보 / 삼단면정보 / 동바리정보 탭 바탕을 ZWCAD 모형공간으로
      검은 바탕 + 격자(가는 선 50px, 5칸마다 푸른 회색 굵은 선) + 왼쪽 아래 UCS 아이콘(X / Y)
      글자 / 체크칸 바탕은 검정, 입력칸은 아주 어두운 칸 + 회색 테두리 (누르면 파란 테두리)
      동바리정보 상태색(초록 / 노랑 / 빨강)은 검정 위에서 보이는 어두운 색으로
  - 마우스: 탭 안에서는 CAD 십자선 (화면 끝까지 가는 가로 / 세로 선 + 가운데 픽박스)
      * 선은 마우스 바로 주변에서 끊겨 있어 클릭은 그대로 아래 입력칸 / 버튼에 간다
      * 스크롤바 / 메뉴 / 툴바 / 명령창 위에서는 보통 화살표
      * 끄려면 CAD_MS_CROSSHAIR = False
  계산 / 입력값 / 실행 흐름은 바뀌지 않는다.

안전 : 자체테스트 -> 앵커 전수 확인(각 1곳) -> 자동 백업 -> 치환 ->
       py_compile -> 실패 시 원복
사용 : python apply_ui_3_modelspace.py   (또는 더블클릭)
"""
import os
import sys
import shutil
import datetime
import py_compile

TARGET = "integrated.py"
GUARD = "def cad_modelspace("
NEED = "UI 2단계: 명령창 / 상태바"
ENCODINGS = ("utf-8", "cp949")

A_OLD = u'''def make_scrollable(parent, max_h=520, max_w=1500):
'''
A_NEW = r'''# ============================================================
# UI 3단계: 입력 탭 = ZWCAD 모형공간 (검은 바탕 + 격자 + UCS) + CAD 십자선
# ============================================================
CAD_MS = {"bg": "#000000", "grid": "#15171c", "grid5": "#2a3141",
          "field": "#0c0e11", "fieldbd": "#3a3f4a", "cross": "#ffffff", "ucs": "#ffffff",
          "trough": "#15171c"}
CAD_MS_STEP = 50            # 격자 간격 (px)
CAD_MS_CROSSHAIR = True     # False 면 십자선 없이 보통 마우스
CAD_MS_GAP = 9              # 십자선이 마우스 주변에서 끊기는 반지름 (클릭이 아래로 가게)
CAD_MS_PICK = 5             # 픽박스 반 크기


def _cad_ms_recolor(w, old_bg):
    """탭 안 위젯 바탕을 모형공간 색으로 (상태색 등 다른 색은 그대로)."""
    for c in w.winfo_children():
        _cad_ms_recolor(c, old_bg)
    cls = w.winfo_class()
    try:
        bg = str(w.cget("bg")).lower()
    except Exception:
        bg = None
    try:
        if cls in ("Frame", "Label", "Checkbutton", "Radiobutton", "Canvas") and bg in old_bg:
            w.config(bg=CAD_MS["bg"])
            if cls in ("Checkbutton", "Radiobutton"):
                w.config(activebackground=CAD_MS["bg"], selectcolor=CAD_MS["field"])
        elif cls == "Entry":
            w.config(bg=CAD_MS["field"], highlightbackground=CAD_MS["fieldbd"],
                     disabledbackground=CAD_MS["field"], readonlybackground=CAD_MS["field"])
        elif cls == "Scrollbar":
            w.config(bg=CAD["btn"], troughcolor=CAD_MS["trough"], activebackground=CAD["hover"])
    except Exception:
        pass


def _cad_ms_canvas(cv):
    """캔버스 하나를 모형공간으로: 격자는 내용 뒤, UCS 는 보이는 화면 왼쪽 아래."""
    cv.config(bg=CAD_MS["bg"])
    st = [None]

    def draw_grid():
        try:
            bb = cv.bbox("ms_content") or cv.bbox("all") or (0, 0, 0, 0)
            w = max(cv.winfo_width(), bb[2]) + CAD_MS_STEP * 2
            h = max(cv.winfo_height(), bb[3]) + CAD_MS_STEP * 2
            key = (w // CAD_MS_STEP, h // CAD_MS_STEP)
            if st[0] == key:
                return
            st[0] = key
            cv.delete("ms_grid")
            n = 0
            x = 0
            while x <= w:
                cv.create_line(x, 0, x, h, fill=(CAD_MS["grid5"] if n % 5 == 0 else CAD_MS["grid"]),
                               tags="ms_grid")
                x += CAD_MS_STEP; n += 1
            n = 0
            y = 0
            while y <= h:
                cv.create_line(0, y, w, y, fill=(CAD_MS["grid5"] if n % 5 == 0 else CAD_MS["grid"]),
                               tags="ms_grid")
                y += CAD_MS_STEP; n += 1
            cv.tag_lower("ms_grid")
        except Exception:
            pass

    def draw_ucs():
        try:
            cv.delete("ms_ucs")
            ox = cv.canvasx(0) + 22
            oy = cv.canvasy(cv.winfo_height()) - 22
            c = CAD_MS["ucs"]
            cv.create_rectangle(ox - 6, oy - 6, ox + 6, oy + 6, outline=c, tags="ms_ucs")
            cv.create_line(ox + 6, oy, ox + 70, oy, fill=c, tags="ms_ucs")
            cv.create_line(ox + 58, oy - 5, ox + 70, oy, ox + 58, oy + 5, fill=c, tags="ms_ucs")
            cv.create_line(ox, oy - 6, ox, oy - 70, fill=c, tags="ms_ucs")
            cv.create_line(ox - 5, oy - 58, ox, oy - 70, ox + 5, oy - 58, fill=c, tags="ms_ucs")
            cv.create_text(ox + 82, oy, text="X", fill=c, font=("Arial", 11), tags="ms_ucs")
            cv.create_text(ox, oy - 82, text="Y", fill=c, font=("Arial", 11), tags="ms_ucs")
            cv.tag_raise("ms_ucs", "ms_grid")
        except Exception:
            pass
    last = [None]

    def tick():
        try:
            if not cv.winfo_exists():
                return
            k = (cv.canvasx(0), cv.canvasy(0), cv.winfo_width(), cv.winfo_height())
            if k != last[0]:
                last[0] = k
                draw_grid(); draw_ucs()
            cv.after(150, tick)
        except Exception:
            pass
    for it in cv.find_all():
        try:
            if cv.type(it) == "window":
                cv.addtag_withtag("ms_content", it)
        except Exception:
            pass
    tick()


class _CadCrosshair(object):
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


def cad_modelspace(dialog, notebook, pages):
    """입력 탭들을 모형공간 모양으로 + 십자선. 실패해도 창은 그대로 쓴다."""
    old = set([str(c).lower() for c in (DK_BG, DK_BG2, DK_BG3, DK_HEAD, "#2d2d2d", "#1e1e1e",
                                          "#252526", "#3a3a3a")])
    for p in pages:
        try:
            cvs = []

            def _find(w):
                for c in w.winfo_children():
                    if c.winfo_class() == "Canvas" and getattr(c, "_cad_inner", None) is not None:
                        cvs.append(c)
                    else:
                        _find(c)
            _find(p)
            if not cvs:
                bgc = tk.Canvas(p, bg=CAD_MS["bg"], highlightthickness=0, bd=0)
                bgc.place(x=0, y=0, relwidth=1, relheight=1)
                tk.Misc.lower(bgc)      # 캔버스 도형 lower 가 아니라 창 순서
                cvs.append(bgc)
            _cad_ms_recolor(p, old)
            for cv in cvs:
                _cad_ms_canvas(cv)
        except Exception as e:
            print(u"[UI] 모형공간 꾸미기 실패: {0}".format(e))
    try:
        if CAD_MS_CROSSHAIR:
            dialog._cad_cross = _CadCrosshair(dialog, notebook, pages)
    except Exception as e:
        print(u"[UI] 십자선 실패: {0}".format(e))


def make_scrollable(parent, max_h=520, max_w=1500):
'''

B_OLD = u'''    cv.create_window((0, 0), window=inner, anchor="nw")
    cv.configure(yscrollcommand=vsb.set)
'''
B_NEW = u'''    cv.create_window((0, 0), window=inner, anchor="nw")
    cv._cad_inner = inner          # UI 3단계: 모형공간 캔버스 표시
    cv.configure(yscrollcommand=vsb.set)
'''

C_OLD = u'''    TAB3_ST_BG = {"bad": "#7a2222", "warn": "#7a6a22",
                  "ok": "#1f6b43", "none": DK_BG2}
'''
C_NEW = u'''    # UI 3단계: 검은 모형공간 위에서 보이는 어두운 상태색
    TAB3_ST_BG = {"bad": "#3d1212", "warn": "#33290b",
                  "ok": "#0d2a18", "none": CAD_MS["bg"]}
'''

D_OLD = u'''    # UI 1단계: 메뉴 / 툴바 / 명령창 연결
'''
D_NEW = u'''    # UI 3단계: 입력 탭을 모형공간처럼 + CAD 십자선
    try:
        cad_modelspace(dialog, notebook, [tab1_page, tab2, tab3_page])
    except Exception as _e:
        print(u"[UI] 모형공간 적용 실패: {0}".format(_e))
    # UI 1단계: 메뉴 / 툴바 / 명령창 연결
'''

PATCHES = [
    (u"A 모형공간 / 십자선 기능", A_OLD, A_NEW),
    (u"B 스크롤 캔버스 표시", B_OLD, B_NEW),
    (u"C 동바리정보 상태색", C_OLD, C_NEW),
    (u"D 입력창에 적용", D_OLD, D_NEW),
]


def selftest():
    print(u"[자체테스트]")
    ok = True
    import textwrap
    try:
        compile(A_NEW + u"    pass\n", "<A>", "exec")
        print(u"   O  모형공간 / 십자선 코드 문법")
    except SyntaxError as e:
        print(u"   X  문법: {0}".format(e)); ok = False
    for nm, o, n in PATCHES[1:]:
        try:
            compile(u"def _f():\n" + textwrap.indent(textwrap.dedent(n), u"    ") + u"\n    pass\n",
                    "<x>", "exec")
        except SyntaxError as e:
            print(u"   X  {0} 문법: {1}".format(nm, e)); ok = False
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
        print(u"[중단] apply_ui_2_review.py 까지 먼저 적용하세요.")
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
    print(u"[완료] 입력 탭이 ZWCAD 모형공간(검은 바탕 / 격자 / UCS / 십자선)으로 바뀝니다.")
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
