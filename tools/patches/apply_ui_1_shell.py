# -*- coding: utf-8 -*-
"""
apply_ui_1_shell.py
[UI 1단계] 통합 입력창을 ZWCAD 화면 구성으로 (메뉴바 / 툴바 / 명령창 / 상태바)

대상 : integrated.py (같은 폴더)
선행 : apply_hide_console.py 까지 적용본 (명령창이 CONSOLE_LISTENERS 를 씀)

[바뀌는 것]
  - 색 테마를 ZWCAD 2018 다크 색으로 (모든 창 공통: DK_* 색, dark_button 은 차분한 회색 바탕 +
    원래 색 글자)
  - 통합 입력창
      맨 위   메뉴바   파일 / 실행 / 검토 / 보기 / 도구 / 도움말
      툴바 1  아이콘   적용 · 확인 · 취소 | 배치 미리보기 · 배치 검토 | 탭 3개 | 로그 폴더 | 도움말
      툴바 2  현장명1 / 현장명2 / 지역 입력 (예전 위쪽 칸)  +  오른쪽 [적용] [확인] [취소]
      가운데  기존 3개 탭 (단면정보 / 삼단면정보 / 동바리정보) - 내용 그대로, 탭 모양만 CAD 문서 탭
      명령창  CMD 에 찍히던 내용이 실시간으로 나온다 + '명령:' 입력
              (적용 / 확인 / 취소 / 미리보기 / 검토 / 단면 / 삼단면 / 동바리 / 로그 / 도움말)
      상태바  총 단면 · 보 · 데크 · 계단실 개수 (예전 색 카드 대신) + 투명도 단축키 안내
  - 예전 아래쪽 버튼 줄은 툴바로 옮겨 안 보이게 함 (기능 같음)
  - 창 크기 1400x900 으로 시작 (윈도우에선 최대화)
  계산 / 입력값 / 실행 흐름은 바뀌지 않는다.

안전 : 자체테스트 -> 앵커 전수 확인(각 1곳) -> 자동 백업 -> 치환 ->
       py_compile -> 실패 시 원복
사용 : python apply_ui_1_shell.py   (또는 더블클릭)
"""
import os
import sys
import shutil
import datetime
import py_compile

TARGET = "integrated.py"
GUARD = "def cad_tool_icon("
NEED = "def console_hide_and_tee("
ENCODINGS = ("utf-8", "cp949")

A_OLD = u'''DK_BG      = "#1e1e1e"   # 메인 배경
DK_BG2     = "#2d2d2d"   # 프레임/탭 배경
DK_BG3     = "#3a3a3a"   # 입력칸 배경
DK_FG      = "#e0e0e0"   # 기본 텍스트
DK_ACCENT  = "#4a9eff"   # 강조 (파란계열)
DK_GREEN   = "#5cb85c"   # 확인/완료 버튼
DK_RED     = "#d9534f"   # 취소 버튼
DK_ORANGE  = "#e6a817"   # 경고
DK_BORDER  = "#555555"   # 테두리
DK_HEAD    = "#252526"   # 헤더 배경
DK_SEL     = "#094771"   # 선택 배경
'''
A_NEW = r'''# ZWCAD 2018 다크 테마 (UI 1단계)
DK_BG      = "#2b2d31"   # 메인 배경 (창 바탕)
DK_BG2     = "#3b3e44"   # 프레임/탭 배경 (특성 패널 색)
DK_BG3     = "#2c2f34"   # 입력칸 배경
DK_FG      = "#e6e6e6"   # 기본 텍스트
DK_ACCENT  = "#5aa9ff"   # 강조 (파란계열)
DK_GREEN   = "#5fd068"   # 확인/완료
DK_RED     = "#ff6b6b"   # 취소
DK_ORANGE  = "#e8b84a"   # 경고
DK_BORDER  = "#50545b"   # 테두리
DK_HEAD    = "#33363b"   # 헤더 배경
DK_SEL     = "#3d6ea8"   # 선택 배경

CAD = {"menu": "#33363b", "tool": "#3a3d43", "toolbd": "#4a4e55", "hover": "#4b5058",
       "tab": "#33363b", "tabon": "#4a4e55", "cmd": "#2a2c30", "status": "#30333a",
       "sub": "#a9adb3", "dim": "#7d828a", "btn": "#454950", "primary": "#3d8ee6",
       "ok": "#3fb950", "warn": "#d29922", "bad": "#f85149"}
CAD_FONT = u"맑은 고딕"


def cad_tool_icon(cv, kind):
    """16px 벡터 아이콘 (ZWCAD 툴바 느낌)."""
    a = "#dfe3e8"
    if kind == "apply":
        cv.create_line(3, 8, 7, 12, 13, 4, fill="#5fd068", width=2.5)
    elif kind == "ok":
        cv.create_oval(2, 2, 14, 14, outline="#5fd068", width=2)
        cv.create_line(5, 8, 7, 10, 11, 6, fill="#5fd068", width=2)
    elif kind == "cancel":
        cv.create_line(4, 4, 12, 12, fill="#ff6b6b", width=2.5)
        cv.create_line(12, 4, 4, 12, fill="#ff6b6b", width=2.5)
    elif kind == "preview":
        cv.create_rectangle(2, 3, 14, 13, outline=a)
        for x in (5, 8, 11):
            cv.create_line(x, 5, x, 13, fill="#36c5f0")
        cv.create_line(2, 8, 14, 8, fill="#f2d64b")
    elif kind == "review":
        cv.create_oval(2, 2, 11, 11, outline=a, width=2)
        cv.create_line(9, 9, 14, 14, fill=a, width=2)
    elif kind == "tab1":
        cv.create_line(1, 5, 15, 5, fill=a); cv.create_line(1, 8, 6, 8, fill=a)
        cv.create_line(10, 8, 15, 8, fill=a)
        cv.create_line(6, 8, 6, 13, 10, 13, 10, 8, fill="#36c5f0")
    elif kind == "tab2":
        for v in (4, 8, 12):
            cv.create_line(v, 2, v, 14, fill=a); cv.create_line(2, v, 14, v, fill=a)
    elif kind == "tab3":
        cv.create_line(3, 14, 3, 3, fill="#36c5f0", width=2)
        cv.create_line(13, 14, 13, 3, fill="#36c5f0", width=2)
        cv.create_line(3, 7, 13, 7, fill="#f2d64b"); cv.create_line(3, 7, 13, 12, fill="#e05cff")
    elif kind == "log":
        cv.create_polygon(2, 4, 6, 4, 7, 6, 14, 6, 14, 13, 2, 13, fill="#e8b84a", outline="")
    elif kind == "alpha":
        cv.create_oval(2, 2, 14, 14, outline=a)
        cv.create_arc(2, 2, 14, 14, start=90, extent=180, fill=a, outline="")
    elif kind == "help":
        cv.create_oval(2, 2, 14, 14, fill="#3d8ee6", outline="")
        cv.create_text(8, 8, text="?", fill="white", font=("Arial", 8, "bold"))


def cad_tool_button(master, kind, command, bg=None):
    """툴바 아이콘 버튼 (마우스 올리면 밝아짐, 클릭하면 command)."""
    bg = bg or CAD["tool"]
    cv = tk.Canvas(master, width=24, height=24, bg=bg, highlightthickness=0, bd=0,
                   cursor="hand2")
    ic = tk.Canvas(cv, width=16, height=16, bg=bg, highlightthickness=0, bd=0)
    cv.create_window(12, 12, window=ic)
    cad_tool_icon(ic, kind)

    def _bg(c):
        cv.config(bg=c); ic.config(bg=c)
    for w in (cv, ic):
        w.bind("<Enter>", lambda e: _bg(CAD["hover"]))
        w.bind("<Leave>", lambda e: _bg(bg))
        w.bind("<Button-1>", lambda e: command())
    return cv


def cad_vsep(master, h=22):
    f = tk.Frame(master, width=1, height=h, bg=CAD["toolbd"])
    f.pack(side=tk.LEFT, padx=5, pady=3)
    return f


def cad_grip(master):
    cv = tk.Canvas(master, width=6, height=24, bg=CAD["tool"], highlightthickness=0)
    for y in range(4, 22, 3):
        cv.create_line(2, y, 4, y, fill="#6a6f77")
    cv.pack(side=tk.LEFT, padx=(2, 4))
'''

B_OLD = u'''def dark_button(parent, text, command, width=12, color=DK_ACCENT, fg="#ffffff"):
    return tk.Button(parent, text=text, command=command, width=width,
                     bg=color, fg=fg, activebackground=DK_BG3,
                     activeforeground=DK_FG, relief=tk.FLAT, bd=0,
                     cursor="hand2", font=("\\ub9d1\\uc740 \\uace0\\ub515",9,"bold"),
                     padx=8, pady=4)
'''
B_NEW = u'''def dark_button(parent, text, command, width=12, color=DK_ACCENT, fg="#ffffff"):
    # ZWCAD 스타일: 차분한 회색 바탕 + 원래 색은 글자색으로 (흰 글자를 주면 그대로)
    _fg = color if (fg in ("#ffffff", "white") and color) else fg
    b = tk.Button(parent, text=text, command=command, width=width,
                  bg=CAD["btn"], fg=_fg, activebackground=CAD["hover"],
                  activeforeground=_fg, relief=tk.FLAT, bd=0,
                  highlightthickness=1, highlightbackground=CAD["toolbd"],
                  cursor="hand2", font=("\\ub9d1\\uc740 \\uace0\\ub515",9,"bold"),
                  padx=8, pady=3)
    b.bind("<Enter>", lambda e: b.config(bg=CAD["hover"]))
    b.bind("<Leave>", lambda e: b.config(bg=CAD["btn"]))
    return b
'''

C_OLD = u'''    # 현장명 프레임 (지역 위) — AI 스캔 성공 시 자동 채움, 아니면 유저가 직접 입력
    site_frame = tk.Frame(dialog, bg=DK_BG2, bd=0)
    site_frame.pack(fill='x', padx=10, pady=(10,2))
'''
C_NEW = r'''    # ── UI 1단계: ZWCAD 화면 구성 (메뉴바 / 툴바 / 명령창 / 상태바) ──
    # 실행 함수들은 맨 아래에서 정의되므로 이름표(_ui_cmd)로 나중에 연결한다.
    _ui_cmd = {}

    def _ui(name):
        def _f(*a):
            fn = _ui_cmd.get(name)
            if fn:
                fn()
        return _f
    dialog.title(u"동바리 통합 - [{0}]".format(title or u"새 견적"))
    try:
        dialog.geometry("1400x900")
        if os.name == "nt":
            dialog.state("zoomed")
    except Exception:
        pass
    _f9 = (CAD_FONT, 9); _f9b = (CAD_FONT, 9, "bold"); _f8 = (CAD_FONT, 8)

    # 메뉴바
    _mb = tk.Frame(dialog, bg=CAD["menu"]); _mb.pack(fill='x')
    _menus = [
        (u"파일(F)", [(u"로그 폴더 열기", "log"), None, (u"닫기 (취소)", "cancel")]),
        (u"실행(X)", [(u"적용 - 창 유지하고 실행", "apply"), (u"확인 - 실행 후 닫기", "ok"),
                    None, (u"취소", "cancel")]),
        (u"검토(V)", [(u"배치 미리보기", "preview"), (u"배치 검토 (브라우저)", "review")]),
        (u"보기(W)", [(u"단면정보", "tab1"), (u"삼단면정보", "tab2"), (u"동바리정보", "tab3"),
                    None, (u"명령창 보이기/숨기기", "cmdtoggle")]),
        (u"도구(T)", [(u"창 투명도 단축키 안내", "alpha")]),
        (u"도움말(H)", [(u"명령 / 단축키", "help")]),
    ]
    for _mt, _items in _menus:
        _pm = tk.Menu(dialog, tearoff=0, bg=CAD["menu"], fg=DK_FG,
                      activebackground=DK_SEL, activeforeground="#ffffff", font=_f9)
        for _it in _items:
            if _it is None:
                _pm.add_separator()
            else:
                _pm.add_command(label=_it[0], command=_ui(_it[1]))
        _ml = tk.Label(_mb, text=_mt, bg=CAD["menu"], fg=DK_FG, font=_f9, padx=10, pady=3)
        _ml.pack(side=tk.LEFT)
        _ml.bind("<Enter>", lambda e, w=_ml: w.config(bg=CAD["hover"]))
        _ml.bind("<Leave>", lambda e, w=_ml: w.config(bg=CAD["menu"]))
        _ml.bind("<Button-1>", lambda e, w=_ml, m=_pm: m.tk_popup(
            w.winfo_rootx(), w.winfo_rooty() + w.winfo_height()))

    # 툴바 1: 아이콘
    _t1 = tk.Frame(dialog, bg=CAD["tool"]); _t1.pack(fill='x')
    tk.Frame(dialog, height=1, bg=CAD["toolbd"]).pack(fill='x')
    cad_grip(_t1)
    for _grp in (("apply", "ok", "cancel"), ("preview", "review"),
                 ("tab1", "tab2", "tab3"), ("log", "alpha", "help")):
        for _k in _grp:
            cad_tool_button(_t1, _k, _ui(_k)).pack(side=tk.LEFT, padx=1, pady=2)
        cad_vsep(_t1)
    tk.Label(_t1, text=u"동바리 통합", bg=CAD["tool"], fg=CAD["dim"],
             font=_f8).pack(side=tk.RIGHT, padx=10)

    # 툴바 2: 현장명 / 지역 + 실행 버튼 (예전 위쪽 칸)
    _t2 = tk.Frame(dialog, bg=CAD["tool"]); _t2.pack(fill='x')
    tk.Frame(dialog, height=1, bg=CAD["toolbd"]).pack(fill='x')
    cad_grip(_t2)
    for _txt, _kind, _bgc in ((u"취소", "cancel", CAD["btn"]), (u"확인", "ok", CAD["btn"]),
                              (u"적용", "apply", CAD["primary"])):
        _b = tk.Label(_t2, text=_txt, bg=_bgc, fg="#ffffff", font=_f9b, padx=16, pady=2,
                      cursor="hand2")
        _b.pack(side=tk.RIGHT, padx=(0, 6), pady=3)
        _b.bind("<Button-1>", lambda e, k=_kind: _ui(k)())

    # 맨 아래부터 쌓는다: 상태바 -> 명령창 (가운데 탭이 남은 공간을 채우도록)
    _sb = tk.Frame(dialog, bg=CAD["status"]); _sb.pack(side=tk.BOTTOM, fill='x')
    _sb_txt = tk.Label(_sb, text=u"", bg=CAD["status"], fg=CAD["sub"], font=_f8,
                       padx=10, pady=3)
    _sb_txt.pack(side=tk.LEFT)
    tk.Label(_sb, text=u"투명도  Ctrl+Alt+Z / X  ·  원래대로 Ctrl+Alt+A", bg=CAD["status"],
             fg=CAD["dim"], font=_f8, padx=10).pack(side=tk.RIGHT)
    _cmdf = tk.Frame(dialog, bg=CAD["cmd"]); _cmdf.pack(side=tk.BOTTOM, fill='x')
    tk.Frame(_cmdf, height=1, bg="#1a1c1f").pack(fill='x')
    _cmd_txt = tk.Text(_cmdf, height=5, bg=CAD["cmd"], fg="#cfd3d8", relief=tk.FLAT,
                       font=_f9, highlightthickness=0, padx=6, wrap="none")
    _cmd_txt.pack(fill='x')
    _cmd_txt.config(state=tk.DISABLED)
    _cmd_row = tk.Frame(_cmdf, bg=CAD["cmd"]); _cmd_row.pack(fill='x')
    tk.Label(_cmd_row, text=u"명령:", bg=CAD["cmd"], fg=DK_FG, font=_f9).pack(side=tk.LEFT,
                                                                           padx=(6, 2))
    _cmd_var = tk.StringVar()
    _cmd_ent = tk.Entry(_cmd_row, textvariable=_cmd_var, bg=CAD["cmd"], fg=DK_FG,
                        insertbackground=DK_FG, relief=tk.FLAT, font=_f9, highlightthickness=0)
    _cmd_ent.pack(side=tk.LEFT, fill='x', expand=True, pady=(0, 4))

    def _cmd_write(s):
        try:
            _cmd_txt.config(state=tk.NORMAL)
            _cmd_txt.insert("end", s)
            if int(_cmd_txt.index("end-1c").split(".")[0]) > 2000:
                _cmd_txt.delete("1.0", "500.0")
            _cmd_txt.see("end")
            _cmd_txt.config(state=tk.DISABLED)
        except Exception:
            pass
    import threading as _thr
    import queue as _qu
    _cmd_q = _qu.Queue()

    def _console_listener(s):
        # 메인 스레드면 바로 쓰고 화면 갱신 (작도 중에도 진행이 보이게), 아니면 큐로
        if _thr.current_thread() is _thr.main_thread():
            _cmd_write(s)
            try:
                _cmd_txt.update_idletasks()
            except Exception:
                pass
        else:
            _cmd_q.put(s)

    def _cmd_poll():
        try:
            while True:
                _cmd_write(_cmd_q.get_nowait())
        except _qu.Empty:
            pass
        except Exception:
            return
        try:
            dialog.after(100, _cmd_poll)
        except Exception:
            pass
    try:
        CONSOLE_LISTENERS.append(_console_listener)
        dialog.bind("<Destroy>", lambda e: (e.widget is dialog and _console_listener in
                                           CONSOLE_LISTENERS and
                                           CONSOLE_LISTENERS.remove(_console_listener)))
    except Exception:
        pass
    dialog.after(100, _cmd_poll)
    _cmd_write(u"동바리 통합 - 명령창. '도움말' 을 입력하면 명령 목록이 나옵니다.\n")

    _CMD_ALIAS = {u"적용": "apply", u"확인": "ok", u"취소": "cancel", u"미리보기": "preview",
                  u"배치미리보기": "preview", u"검토": "review", u"배치검토": "review",
                  u"단면": "tab1", u"단면정보": "tab1", u"삼단면": "tab2", u"삼단면정보": "tab2",
                  u"동바리": "tab3", u"동바리정보": "tab3", u"로그": "log", u"도움말": "help",
                  u"투명도": "alpha", u"help": "help", u"apply": "apply"}

    def _cmd_enter(e=None):
        t = _cmd_var.get().strip()
        _cmd_var.set(u"")
        if not t:
            return
        _cmd_write(u"명령: {0}\n".format(t))
        k = _CMD_ALIAS.get(t.replace(u" ", u""))
        if k:
            _ui(k)()
        else:
            _cmd_write(u"알 수 없는 명령: {0}  ('도움말' 입력)\n".format(t))
    _cmd_ent.bind("<Return>", _cmd_enter)

    def _ui_help():
        _cmd_write(u"명령: 적용 / 확인 / 취소 / 미리보기 / 검토 / 단면 / 삼단면 / 동바리 / "
                   u"로그 / 투명도 / 도움말\n"
                   u"단축키: Ctrl+Alt+Z 흐리게 / X 선명하게 / 1~9 10~90% / A 원래대로 / Q 끄기\n")

    def _ui_alpha():
        _cmd_write(u"[투명도] 지금 앞에 있는 창에 적용: Ctrl+Alt+Z 흐리게 / X 선명하게 / "
                   u"1~9 10~90% / A 원래대로 / Q 끄기\n")

    def _ui_log():
        try:
            _d = os.path.join(os.getcwd(), "logs")
            if os.name == "nt":
                os.startfile(_d)
            _cmd_write(u"로그 폴더: {0}\n".format(_d))
        except Exception as _e:
            _cmd_write(u"로그 폴더 열기 실패: {0}\n".format(_e))

    def _ui_cmdtoggle():
        if _cmd_txt.winfo_ismapped():
            _cmd_txt.pack_forget()
        else:
            _cmd_txt.pack(fill='x', before=_cmd_row)
    _ui_cmd.update(help=_ui_help, alpha=_ui_alpha, log=_ui_log, cmdtoggle=_ui_cmdtoggle)

    # 현장명 / 지역 (툴바 2 줄에 들어감) — AI 스캔 성공 시 자동 채움, 아니면 유저가 직접 입력
    site_frame = tk.Frame(_t2, bg=CAD["tool"], bd=0)
    site_frame.pack(side=tk.LEFT)
'''

D_OLD = u'''    # 지역 프레임
    region_frame = tk.Frame(dialog, bg=DK_BG2, bd=0)
    region_frame.pack(fill='x', padx=10, pady=(4,4))
'''
D_NEW = u'''    # 지역 (툴바 2 줄)
    region_frame = tk.Frame(_t2, bg=CAD["tool"], bd=0)
    region_frame.pack(side=tk.LEFT)
'''

E_OLD = u'''    stat_frame = tk.Frame(dialog, bg=DK_BG)
    stat_frame.pack(fill='x', padx=10, pady=(4,8))
'''
E_NEW = u'''    # 예전 색 카드 대신 상태바에 개수 표시 (카드는 만들되 화면에 안 붙임)
    stat_frame = tk.Frame(dialog, bg=DK_BG)

    def _sb_refresh(*a):
        try:
            _sb_txt.config(text=u"총 {0} 단면   ·   보 {1}   ·   데크 {2}   ·   계단실 {3}".format(
                total_stat_var.get(), beam_stat_var.get(), deck_stat_var.get(),
                stair_stat_var.get()))
        except Exception:
            pass
    for _sv in (total_stat_var, beam_stat_var, deck_stat_var, stair_stat_var):
        _sv.trace_add('write', _sb_refresh)
    _sb_refresh()
'''

F_OLD = u'''    style.configure('TNotebook', background=DK_BG, borderwidth=0)
    style.configure('TNotebook.Tab', background=DK_BG2, foreground=DK_FG,
                    padding=[12,4], font=('\\ub9d1\\uc740 \\uace0\\ub515',9,'bold'))
    style.map('TNotebook.Tab',
              background=[('selected', DK_HEAD), ('active', DK_BG3)],
              foreground=[('selected', DK_ACCENT)])
'''
F_NEW = u'''    # 탭 = ZWCAD 문서 탭 모양
    style.configure('TNotebook', background=CAD["tab"], borderwidth=0, tabmargins=[0, 3, 0, 0],
                    bordercolor=CAD["toolbd"], lightcolor=CAD["tab"], darkcolor=CAD["tab"])
    style.configure('TNotebook.Tab', background=CAD["tab"], foreground=DK_FG,
                    padding=[14,4], font=('\\ub9d1\\uc740 \\uace0\\ub515',9), borderwidth=0,
                    bordercolor=CAD["tab"], lightcolor=CAD["tab"], darkcolor=CAD["tab"])
    style.map('TNotebook.Tab',
              background=[('selected', CAD["tabon"]), ('active', CAD["hover"])],
              foreground=[('selected', "#ffffff")],
              font=[('selected', ('\\ub9d1\\uc740 \\uace0\\ub515',9,'bold'))])
'''

G_OLD = u'''    notebook = ttk.Notebook(dialog)
    notebook.pack(fill='both', expand=True, padx=10, pady=5)
'''
G_NEW = u'''    notebook = ttk.Notebook(dialog)
    notebook.pack(fill='both', expand=True, padx=0, pady=0)
'''

H_OLD = u'''    btn_frame=tk.Frame(dialog, bg=DK_BG); btn_frame.pack(pady=10)
'''
H_NEW = u'''    # 예전 아래쪽 버튼 줄: 툴바 / 메뉴 / 명령창으로 옮겨 화면에 안 붙인다 (기능은 같음)
    btn_frame=tk.Frame(dialog, bg=DK_BG)
'''

I_OLD = u'''    dark_button(btn_frame, text=u"배치 검토", width=12, color="#2a8f8f",
                command=on_review_click).pack(side=tk.LEFT, padx=10)
    dialog.wait_window(dialog)
    return result
'''
I_NEW = u'''    dark_button(btn_frame, text=u"배치 검토", width=12, color="#2a8f8f",
                command=on_review_click).pack(side=tk.LEFT, padx=10)
    # UI 1단계: 메뉴 / 툴바 / 명령창 연결
    _ui_cmd.update(
        apply=on_apply_click, ok=on_confirm, cancel=on_cancel, review=on_review_click,
        preview=lambda: show_preview_window(
            entries_tab3, entries_tab1, total_qty, parent=dialog,
            upslope_vars=upslope_vars, slope_profiles=slope_profiles,
            stair_profiles=stair_profiles),
        tab1=lambda: notebook.select(tab1_page), tab2=lambda: notebook.select(tab2),
        tab3=lambda: notebook.select(tab3_page))
    dialog.wait_window(dialog)
    return result
'''

PATCHES = [
    (u"A ZWCAD 색 / 툴바 도구", A_OLD, A_NEW),
    (u"B 버튼 모양", B_OLD, B_NEW),
    (u"C 메뉴바 / 툴바 / 명령창 / 상태바", C_OLD, C_NEW),
    (u"D 지역 칸 -> 툴바", D_OLD, D_NEW),
    (u"E 색 카드 -> 상태바", E_OLD, E_NEW),
    (u"F 탭 모양", F_OLD, F_NEW),
    (u"G 가운데 탭 영역", G_OLD, G_NEW),
    (u"H 아래 버튼 줄 숨김", H_OLD, H_NEW),
    (u"I 메뉴 / 툴바 연결", I_OLD, I_NEW),
]


def selftest():
    print(u"[자체테스트]")
    ok = True
    import textwrap
    try:
        compile(A_NEW, "<A>", "exec")
        compile(B_NEW, "<B>", "exec")
        print(u"   O  색 / 도구 / 버튼 문법")
    except SyntaxError as e:
        print(u"   X  문법: {0}".format(e)); ok = False
    for nm, o, n in PATCHES[2:]:
        try:
            compile(u"def _f():\n" + textwrap.indent(textwrap.dedent(n), u"    ") +
                    u"\n    pass\n", "<x>", "exec")
        except SyntaxError as e:
            print(u"   X  {0} 문법: {1}".format(nm, e)); ok = False
    if ok:
        print(u"   O  창 구성 코드 문법")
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
        print(u"[중단] apply_hide_console.py 까지 먼저 적용하세요.")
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
    print(u"[완료] 통합 입력창이 ZWCAD 화면 구성(메뉴 / 툴바 / 명령창 / 상태바)으로 바뀝니다.")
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
