# -*- coding: utf-8 -*-
import os
import io
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
import tkinter.simpledialog
import base64
import re
import json
import subprocess
import shutil
import win32com.client
import pythoncom
import anthropic

# ============================================================
# API 키
# ============================================================
API_KEY = ""

# ============================================================
# 상수
# ============================================================
SPACING  = [305, 609, 914, 1219]
V_CODE   = {1725:"17", 1507:"15", 1291:"12", 1079:"10", 863:"08"}
H_CODE   = {1219:"12", 914:"09", 609:"06"}
BRACE_V  = [863, 1079, 1291, 1507, 1725]
BRACE_H  = [609, 914, 1219]
UPPER_PARTS = [1507, 1291, 1079, 863, 648, 432, 216]

# ============================================================
# 디버그 로그 (AI 분석용 - key=value 한 줄 포맷)
# ============================================================
import datetime

DEBUG_LOG = True
_LOG_PATH = [None]

def log_init():
    """프로그램 시작 시 1회 호출. logs/run_타임스탬프.log 생성."""
    if not DEBUG_LOG:
        return
    try:
        d = os.path.join(os.getcwd(), "logs")
        if not os.path.exists(d):
            os.makedirs(d)
        ts = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
        _LOG_PATH[0] = os.path.join(d, "run_{0}.log".format(ts))
        with io.open(_LOG_PATH[0], "w", encoding="utf-8") as f:
            f.write(u"# integrated.py debug log\n")
            f.write(u"# started={0}\n".format(datetime.datetime.now().isoformat()))
            f.write(u"# format: [TAG] key=value key=value ...\n\n")
        print(u"[LOG] {0}".format(_LOG_PATH[0]))
    except Exception as e:
        print(u"[LOG 초기화 실패] {0}".format(e))
        _LOG_PATH[0] = None

def _fmt_val(v):
    if isinstance(v, float):
        return repr(round(v, 3))
    if isinstance(v, (list, tuple)):
        return u"[" + u",".join(_fmt_val(x) for x in v) + u"]"
    if isinstance(v, dict):
        return u"{" + u",".join(u"{0}:{1}".format(_fmt_val(k), _fmt_val(v[k]))
                                for k in sorted(v.keys())) + u"}"
    return u"{0}".format(v)

def dlog(tag, **kv):
    """한 줄 이벤트 기록."""
    if not DEBUG_LOG or _LOG_PATH[0] is None:
        return
    try:
        parts = [u"{0}={1}".format(k, _fmt_val(kv[k])) for k in sorted(kv.keys())]
        with io.open(_LOG_PATH[0], "a", encoding="utf-8") as f:
            f.write(u"[{0}] {1}\n".format(tag, u" ".join(parts)))
    except Exception:
        pass

def dlog_table(tag, headers, rows):
    """표 형태 기록."""
    if not DEBUG_LOG or _LOG_PATH[0] is None:
        return
    try:
        with io.open(_LOG_PATH[0], "a", encoding="utf-8") as f:
            f.write(u"[{0}] TABLE cols={1}\n".format(tag, u"|".join(headers)))
            for r in rows:
                f.write(u"    {0}\n".format(u" | ".join(_fmt_val(c) for c in r)))
    except Exception:
        pass

def dlog_section(title):
    if not DEBUG_LOG or _LOG_PATH[0] is None:
        return
    try:
        with io.open(_LOG_PATH[0], "a", encoding="utf-8") as f:
            f.write(u"\n===== {0} =====\n".format(title))
    except Exception:
        pass

# ============================================================
# 파일 선택
# ============================================================
def select_jpg():
    root = tk.Tk(); root.withdraw()
    path = filedialog.askopenfilename(
        title=u"\uacac\uc801\uc11c \uc774\ubbf8\uc9c0 \ud30c\uc77c \uc120\ud0dd",
        initialdir=r"C:\Users\HBT\Desktop\반디카메라",
        filetypes=[("이미지 파일", "*.jpg *.jpeg *.png")]
    )
    root.destroy(); return path

def select_excel():
    root = tk.Tk(); root.withdraw()
    path = filedialog.askopenfilename(
        title=u"\uae30\uc785\ud560 \uc5d1\uc140 \ud30c\uc77c \uc120\ud0dd",
        filetypes=[("엑셀 파일", "*.xlsx *.xlsm")]
    )
    root.destroy(); return path


_LOG_EXC_SEEN = set()


def _log_exc(where):
    """
    예외를 삼키던 계산 / 데이터 경로에서 한 줄 경고를 남긴다 (명령창 + logs/console_*.txt).
    같은 곳 / 같은 오류는 한 번만. 동작(계속 진행)은 예전과 같다.
    """
    try:
        import sys as _sys
        e = _sys.exc_info()[1]
        key = (where, type(e).__name__, str(e)[:80])
        if key in _LOG_EXC_SEEN:
            return
        _LOG_EXC_SEEN.add(key)
        print(u"[경고] {0}: {1}: {2}".format(where, type(e).__name__, e))
    except Exception:
        pass


# ============================================================
# CAD 선 읽기 공통 (단면 / 평면 / 상부 / 하부 / 계단 읽기)
# ============================================================
# ============================================================
# 단면읽기 하나로 케이스 판별 (케이스 2단계)
# ============================================================
CASE_AUTO_READ = True        # False 면 예전처럼 읽기 버튼을 따로 쓴다
_PICK_PRESET = []            # 미리 넣은 선 (있으면 화면 선택 대신 이걸 쓴다)


def snap_ortho_lines(line_pairs, tol=1.0):
    """기울기가 tol(mm) 이하인 선을 정확한 수평 / 수직으로 바로잡는다 (CAD 미세 오차 정리)."""
    out = []
    for (x1, y1), (x2, y2) in (line_pairs or []):
        if abs(y2 - y1) <= tol and abs(x2 - x1) > tol:
            ym = (y1 + y2) / 2.0
            y1 = y2 = ym
        elif abs(x2 - x1) <= tol and abs(y2 - y1) > tol:
            xm = (x1 + x2) / 2.0
            x1 = x2 = xm
        out.append(((x1, y1), (x2, y2)))
    # 같은 높이(수평) / 같은 위치(수직)로 보이는 선들(tol 이내)은 한 값으로 맞춘다
    # (보에 쪼개진 슬래브 하단선 조각들이 한 줄로 합쳐지도록)
    def _cluster(vals):
        m = {}
        vs = sorted(set(vals))
        grp = []
        for v in vs:
            if grp and v - grp[0] > tol:
                c = sum(grp) / len(grp)
                for g in grp:
                    m[g] = c
                grp = []
            grp.append(v)
        if grp:
            c = sum(grp) / len(grp)
            for g in grp:
                m[g] = c
        return m
    hy = _cluster([a[1] for a, b in out if a[1] == b[1] and a[0] != b[0]])
    vx = _cluster([a[0] for a, b in out if a[0] == b[0] and a[1] != b[1]])
    res = []
    for (x1, y1), (x2, y2) in out:
        if y1 == y2 and x1 != x2:
            y1 = y2 = hy[y1]
        elif x1 == x2 and y1 != y2:
            x1 = x2 = vx[x1]
        res.append(((x1, y1), (x2, y2)))
    return res


def find_stair_chain(line_pairs, gap=5.0, tol=1.0, rmin=80.0, rmax=300.0):
    """
    디딤판(수평선)이 끝-끝(gap 이내)으로 이어지며 같은 단높이(rmin~rmax)로
    오르거나 내리는 가장 긴 사슬을 찾는다. 3단 이상이면 계단.
    반환: {"R", "T", "N", "lines"} 또는 None.
      lines = 사슬 수평선 + 이음부 수직선(단코) + 상부 슬래브선(사슬 폭의 75% 이상, 위쪽 두 줄)
    """
    hs = []
    for lp_ in line_pairs:
        (x1, y1), (x2, y2) = lp_
        if abs(y2 - y1) <= tol and abs(x2 - x1) > tol:
            hs.append((min(x1, x2), max(x1, x2), (y1 + y2) / 2.0, lp_))
    if len(hs) < 4:
        return None
    hs.sort(key=lambda h: (h[0], h[2]))

    def _nexts(cur):
        return [t for t in hs
                if abs(t[0] - cur[1]) <= gap and rmin <= abs(t[2] - cur[2]) <= rmax]

    best = []
    for s in hs:
        for t in _nexts(s):
            R = t[2] - s[2]
            chain = [s, t]
            cur = t
            while len(chain) < 500:
                c2 = [u for u in _nexts(cur) if abs((u[2] - cur[2]) - R) <= 2.0 * tol]
                if not c2:
                    break
                cur = c2[0]
                chain.append(cur)
            if len(chain) > len(best):
                best = chain
    if len(best) < 4:                                  # 단 3개 이상 (양끝 계단참 포함 4선)
        return None
    # 양끝 한 단은 단높이가 달라도 붙인다 (첫 단 / 끝 단 조정이 흔함)
    _sg = 1.0 if best[1][2] > best[0][2] else -1.0
    _e = [u for u in _nexts(best[-1]) if (u[2] - best[-1][2]) * _sg > 0 and u not in best]
    if _e:
        best.append(_e[0])
    _s = [u for u in hs if abs(u[1] - best[0][0]) <= gap and u not in best
          and rmin <= (best[0][2] - u[2]) * _sg <= rmax]
    if _s:
        best.insert(0, _s[0])
    inner = sorted(c[1] - c[0] for c in best[1:-1])
    T = inner[len(inner) // 2]
    if sum(1 for v in inner if abs(v - T) <= max(5.0, 0.05 * T)) < 2:
        return None
    _rs = sorted(abs(best[k + 1][2] - best[k][2]) for k in range(len(best) - 1))
    R = _rs[len(_rs) // 2]

    joints = set()
    for c in best:
        joints.add(round(c[0], 0)); joints.add(round(c[1], 0))
    ylo = min(c[2] for c in best) - tol
    yhi = max(c[2] for c in best) + tol
    xlo = best[0][0]; xhi = best[-1][1]
    lines = [c[3] for c in best]
    for lp_ in line_pairs:                             # 단코(이음부) 수직선
        (x1, y1), (x2, y2) = lp_
        if abs(x2 - x1) <= tol and min(abs(x1 - j) for j in joints) <= gap \
                and min(y1, y2) >= ylo and max(y1, y2) <= yhi:
            lines.append(lp_)
    # 상부 슬래브선: 계단 위쪽 수평선 중 가장 높은 두 레벨(간격 30~600 = 슬래브 두께).
    # 계단 개구부 때문에 일부 폭만 덮는 경우가 많아, 길이는 사슬 폭의 30% 이상이면 인정하고
    # 계단 읽기에는 사슬 전폭 길이로 넘긴다 (층고 / 두께는 높이만 쓰므로 같음).
    tys = sorted(set(round((y1 + y2) / 2.0, 3) for (x1, y1), (x2, y2) in line_pairs
                     if abs(y2 - y1) <= tol and min(y1, y2) > yhi + 30.0
                     and abs(x2 - x1) >= 0.3 * (xhi - xlo)), reverse=True)
    if tys:
        lines.append(((xlo, tys[0]), (xhi, tys[0])))
        if len(tys) >= 2 and 30.0 <= tys[0] - tys[1] <= 600.0:
            lines.append(((xlo, tys[1]), (xhi, tys[1])))
    return {"R": R, "T": T, "N": len(best) - 1, "lines": lines}


def classify_section_lines(line_pairs, tol=1.0):
    """
    단면 전체 선(바닥 + 슬래브 + 보)에서 케이스를 판별한다 (ZWCAD 불필요).
    반환: {"case": 케이스키, "why": 근거, "floor": 바닥선(하부경사용)}
          또는 {"error": 사유}
    판별 순서: 계단 -> 경사(위 / 아래) -> 평탄. 보 유무는 케이스별 기존 판정을 쓴다.
    데크는 선 모양이 보와 같아 판별하지 않는다 (탭1 데크 체크로 정한다).
    """
    lp = snap_ortho_lines(line_pairs, tol)             # CAD 미세 기울기 정리
    segs = []
    for (x1, y1), (x2, y2) in lp:
        if abs(x2 - x1) < tol:
            continue                                   # 수직선은 판별에 안 쓴다
        segs.append(((x1, y1), (x2, y2)) if x1 <= x2 else ((x2, y2), (x1, y1)))
    if len(segs) < 2:
        return {"error": u"선을 2개 이상 읽지 못했습니다.\n"
                         u"바닥선 / 슬래브선 / 보 외곽을 함께 선택하세요."}

    def _yat(s, x):
        (ax, ay), (bx, by) = s
        return ay if bx - ax < 1e-9 else ay + (by - ay) * (x - ax) / (bx - ax)

    def _is_slope(s):
        return abs(s[1][1] - s[0][1]) > tol

    # 1) 계단: 디딤판이 끝-끝으로 이어지며 같은 단높이로 3단 이상 오르는 '사슬'
    #    (계단참 밑면 / 아래·위층 슬래브 / 치수선 같은 다른 수평선은 무시)
    ch = find_stair_chain(lp, tol=tol)
    if ch is not None:
        _r2, _st2, _sb2, _fw2 = stair_beam_split_slab(lp)
        beam = stair_beam_find_beam(lp, _sb2) if _sb2 is not None else None
        why = u"바닥: 계단 (단높이 {0:.0f} x {1}단, 디딤판 {2:.0f})".format(
            ch["R"], ch["N"], ch["T"])
        if beam:
            return {"case": "sb", "stair_lines": ch["lines"],
                    "why": why + u" / 보: 있음 (폭 {0:.0f})".format(beam[1] - beam[0])}
        return {"case": "stair", "stair_lines": ch["lines"], "why": why + u" / 보: 없음"}

    # 2) 바닥 = 아래쪽 외곽선 (각 선 가운데에서 가장 낮은 선)
    floor = []; upper = []
    for s in segs:
        xm = (s[0][0] + s[1][0]) / 2.0
        ymin = min(_yat(t, xm) for t in segs if t[0][0] - tol <= xm <= t[1][0] + tol)
        (floor if _yat(s, xm) <= ymin + tol else upper).append(s)
    fl_sl = [s for s in floor if _is_slope(s)]
    up_sl = [s for s in upper if _is_slope(s)]

    if fl_sl and up_sl:
        return {"error": u"바닥과 슬래브가 둘 다 경사로 보입니다.\n"
                         u"상부 + 하부 경사 동시는 아직 지원하지 않습니다."}
    if up_sl:
        info = build_upslope_info(lp)
        if info.get("error"):
            return {"error": info["error"]}
        why = u"위: 경사 (낙차 {0:.0f}, 높은쪽 {1}) / 바닥: 평탄".format(info["drop"], info["high"])
        if info.get("has_beam"):
            return {"case": "upslope_beam", "why": why + u" / 보: 있음"}
        return {"case": "upslope", "why": why + u" / 보: 없음"}
    if fl_sl:
        fl = [(a, b) for a, b in floor]
        prof = build_slope_profile(fl)
        ex = []
        for _a, _ya, _b, _yb in (prof["seg"] if prof else []):
            ex.append(_a); ex.append(_b)
        try:
            geo = build_section_geometry(lp, exclude_xs=ex)
        except Exception:
            geo = None
        has_b = bool(geo and not geo.get("error") and geo.get("has_beam"))
        why = u"바닥: 경사 (경사 {0}구간 / 수평 {1}구간) / 위: 평탄".format(
            prof["n_slope"] if prof else len(fl_sl), prof["n_flat"] if prof else 0)
        return {"case": "slope_beam" if has_b else "slope", "floor": fl,
                "why": why + (u" / 보: 있음" if has_b else u" / 보: 없음")}

    # 3) 평탄 - 기존 단면읽기 판정
    geo = build_section_geometry(lp)
    if geo is None:
        return {"error": u"단면 치수를 읽지 못했습니다.\n"
                         u"바닥선 / 슬래브 / 보 외곽을 선택했는지 확인하세요."}
    if geo.get("error"):
        return {"error": geo["error"]}
    return {"case": "beam" if geo["has_beam"] else "slab",
            "why": u"바닥: 평탄 / 위: 평탄 / 보: {0}".format(
                u"있음" if geo["has_beam"] else u"없음")}


def case_read_name(kind):
    """안내문에 쓸 읽기 버튼 이름. 자동 판별이면 모두 [단면읽기]."""
    if CASE_AUTO_READ:
        return u"[단면읽기]"
    return {"slope": u"[하부읽기]", "up": u"[상부읽기]"}.get(kind, u"[단면읽기]")


class _MBCollect(object):
    """읽기 함수들의 '완료' 창을 모아 한 번에 보여주기 위한 대리 messagebox."""
    def __init__(self, real):
        self.real = real
        self.info = []

    def showinfo(self, title=None, message=None, **kw):
        self.info.append(u"[{0}]\n{1}".format(title or u"", message or u""))
        return "ok"

    def __getattr__(self, name):
        return getattr(self.real, name)


def run_reads_with_lines(steps):
    """
    steps: [(호출할 함수, 넘길 선), ...]. 각 함수 안의 화면 선택을 그 선으로 대신한다.
    반환: 모은 완료 메시지 목록. 경고 / 오류 창은 그대로 뜬다.
    """
    global messagebox
    real = messagebox
    col = _MBCollect(real)
    messagebox = col
    try:
        for fn, lines in steps:
            del _PICK_PRESET[:]
            _PICK_PRESET.append(list(lines))
            fn()
    finally:
        del _PICK_PRESET[:]
        messagebox = real
    return col.info


def _pick_cad_line_points():
    """
    ZWCAD에 붙어 사용자가 화면에서 드래그/클릭으로 선택한 Line/LWPolyline들의
    좌표를 읽어온다. 단면읽기 / 평면읽기 / 상부읽기 / 하부읽기 / 계단 읽기가
    공통으로 쓰는 연결/선택/좌표추출 로직.

    반환: (line_pairs, all_points) — line_pairs는 [((x1,y1),(x2,y2)), ...] 형태의
    선분 리스트, all_points는 모든 끝점을 펼친 리스트. 실패/취소 시 (None, None).
    """
    if _PICK_PRESET:                       # 단면읽기 자동 판별이 미리 넣은 선
        _lp = _PICK_PRESET.pop(0)
        return _lp, [p for _pair in _lp for p in _pair]
    try:
        zwcad = win32com.client.GetActiveObject("ZWCAD.Application")
    except Exception:
        try:
            zwcad = win32com.client.Dispatch("ZWCAD.Application")
            zwcad.Visible = True
        except Exception as e:
            messagebox.showerror(u"\uc5f0\uacb0 \uc2e4\ud328",
                u"ZWCAD\uc5d0 \uc5f0\uacb0\ud560 \uc218 \uc5c6\uc2b5\ub2c8\ub2e4.\n"
                u"\uacc4\ub2e8\uc2e4 \ub3c4\uba74\uc774 \uc788\ub294 ZWCAD\ub97c \uba3c\uc800 \uc5f4\uc5b4\uc8fc\uc138\uc694.\n\n{0}".format(e))
            return None, None

    try:
        doc = zwcad.ActiveDocument
    except Exception:
        messagebox.showerror(u"\uc624\ub958", u"\uc5f4\ub824\uc788\ub294 ZWCAD \ub3c4\uba74\uc774 \uc5c6\uc2b5\ub2c8\ub2e4.")
        return None, None

    ss = None
    try:
        import time as _time
        ss_name = "STAIR_PICK_{0}".format(int(_time.time()*1000))
        try:
            doc.SelectionSets.Item(ss_name).Delete()
        except Exception:
            pass
        ss = doc.SelectionSets.Add(ss_name)
        ss.SelectOnScreen()
    except Exception as e:
        messagebox.showerror(u"\uc120\ud0dd \uc2e4\ud328", u"\ub3c4\uba74\uc5d0\uc11c \uc120\ud0dd \uc911 \uc624\ub958:\n{0}".format(e))
        return None, None

    line_pairs = []
    try:
        for i in range(ss.Count):
            ent = ss.Item(i)
            oname = ent.ObjectName
            if "Polyline" in oname:
                coords = list(ent.Coordinates)
                pts = [(round(coords[k],3), round(coords[k+1],3))
                       for k in range(0, len(coords), 2)]
                for k in range(len(pts)-1):
                    line_pairs.append((pts[k], pts[k+1]))
            elif "Line" in oname:
                p1 = ent.StartPoint; p2 = ent.EndPoint
                line_pairs.append(((round(p1[0],3), round(p1[1],3)),
                                   (round(p2[0],3), round(p2[1],3))))
    except Exception as e:
        messagebox.showerror(u"\uc77d\uae30 \uc2e4\ud328", u"\uc120\ud0dd\ub41c \uac1c\uccb4\uc758 \uc88c\ud45c\ub97c \uc77d\ub294 \uc911 \uc624\ub958:\n{0}".format(e))
        return None, None
    finally:
        try: ss.Delete()
        except Exception: pass

    if not line_pairs:
        messagebox.showwarning(u"\uc120\ud0dd \uc5c6\uc74c", u"\uc120\ud0dd\ub41c \uc120(Line/Polyline)\uc774 \uc5c6\uc2b5\ub2c8\ub2e4.")
        return None, None

    all_points = []
    for p1, p2 in line_pairs:
        all_points.append(p1); all_points.append(p2)

    return line_pairs, all_points


# ============================================================
# 계단 프로파일 (실측 외곽선 기반)
# ============================================================
SECTION_FULL_RATIO = 0.8     # 바닥 후보: 슬래브 상단선 길이의 이 비율 이상인 수평선
SECTION_ST_MAX     = 1500.0  # 슬래브 두께로 볼 수 있는 최대값 (넘으면 새 판정 포기)
SECTION_FLOOR_GAP  = 500.0   # 바닥은 슬래브/보 하단보다 이만큼 이상 아래 (형틀선 제외)


def build_section_geometry_lines(line_pairs, tol=1.0):
    """
    선 역할로 단면을 읽는다 (수평선 기준). 반환:
      None              - 이 방식으로 판정 불가 (호출 쪽이 예전 방식으로)
      {"error": 사유}   - 판정은 됐지만 지원하지 않는 단면 (구간 안 보 2개 이상 등)
      build_section_geometry 와 같은 키 + "note"(결과 창 안내)
    """
    H = []
    for (x1, y1), (x2, y2) in (line_pairs or []):
        if abs(y2 - y1) <= tol and abs(x2 - x1) > tol:
            H.append((min(x1, x2), max(x1, x2), (y1 + y2) / 2.0))
    if len(H) < 3:
        return None

    # 같은 높이에서 이어지거나 겹치는 수평선은 합친다
    H.sort(key=lambda s: (round(s[2] / tol), s[0]))
    M = []
    for s in H:
        if M and abs(M[-1][2] - s[2]) <= tol and s[0] <= M[-1][1] + tol:
            M[-1] = (M[-1][0], max(M[-1][1], s[1]), M[-1][2])
        else:
            M.append(s)
    levels = []
    for s in sorted(M, key=lambda s: -s[2]):
        if not levels or levels[-1] - s[2] > tol:
            levels.append(s[2])
    if len(levels) < 3:
        return None

    def at(y):
        return [s for s in M if abs(s[2] - y) <= tol]

    top_y = levels[0]
    top = at(top_y)
    tx0 = min(s[0] for s in top); tx1 = max(s[1] for s in top)
    span = tx1 - tx0
    all_x0 = min(s[0] for s in M); all_x1 = max(s[1] for s in M)
    if span < SECTION_FULL_RATIO * (all_x1 - all_x0):
        return None                      # 맨 위 수평선이 슬래브 상단이 아님(경사 상단 등)
    sb_y = levels[1]
    st = top_y - sb_y
    if st <= tol or st > SECTION_ST_MAX:
        return None
    sb = at(sb_y)

    below = [s for s in M if s[2] < sb_y - tol]
    full = [s for s in below if (s[1] - s[0]) >= SECTION_FULL_RATIO * span]
    short = [s for s in below if (s[1] - s[0]) < SECTION_FULL_RATIO * span]
    if not full:
        return None                      # 수평 바닥선 없음 (경사 바닥 등)
    _bmin = min([s[2] for s in short] + [sb_y])
    floor_c = [s for s in full if s[2] < _bmin - SECTION_FLOOR_GAP]
    if not floor_c:
        return None
    floor = max(floor_c, key=lambda s: s[2])
    floor_y = floor[2]
    other_floor = sorted(set(round(s[2] - floor_y) for s in floor_c
                             if abs(s[2] - floor_y) > tol))

    # 보 하단: 바닥 위 짧은 수평선, 같은 X 범위면 가장 위의 것 (아래는 형틀선)
    beams = []
    for s in sorted([s for s in short if s[2] > floor_y + tol], key=lambda s: -s[2]):
        if any(s[0] < b[1] - tol and s[1] > b[0] + tol for b in beams):
            continue
        beams.append(s)

    lo = min(s[0] for s in sb); hi = max(s[1] for s in sb)
    edge = []
    changed = True
    while changed:
        changed = False
        for b in beams:
            if b in edge:
                continue
            if b[1] <= lo + tol or b[0] >= hi - tol:
                edge.append(b); changed = True            # 구간 밖
            elif b[0] <= lo + tol:
                lo = b[1]; edge.append(b); changed = True  # 왼쪽 끝 보
            elif b[1] >= hi - tol:
                hi = b[0]; edge.append(b); changed = True  # 오른쪽 끝 보
    inner = sorted([b for b in beams if b not in edge], key=lambda b: b[0])
    if hi - lo <= tol:
        return None

    note = [u"바닥: 슬래브 상단에서 {0:.0f} 아래 선".format(top_y - floor_y)]
    if other_floor:
        note.append(u"그 아래 선 {0}개는 기초/하부로 보고 제외".format(len(other_floor)))
    if edge:
        note.append(u"끝 보 {0}개는 구간 밖 (보 안쪽 면부터)".format(len(edge)))
    if len(inner) >= 2:
        return {"error": u"동바리 구간({0:.0f}) 안에 보가 {1}개 있습니다 "
                         u"(X {2}).\n지금은 보 1개 단면만 지원합니다.".format(
                             hi - lo, len(inner),
                             u", ".join(u"{0:.0f}~{1:.0f}".format(b[0] - lo, b[1] - lo)
                                        for b in inner))}
    h = top_y - floor_y
    ys = [floor_y] + sorted(set([b[2] for b in inner])) + [sb_y, top_y]
    if inner:
        b = inner[0]
        ls = b[0] - lo; bw = b[1] - b[0]; rs = hi - b[1]
        bh = top_y - b[2]
        xs = [lo, b[0], b[1], hi]
        return {"has_beam": True, "ls": ls, "rs": rs, "beam_w": bw, "beam_h": bh,
                "h": h, "st": st, "xs": xs, "ys": ys, "n_x": 4, "n_y": len(ys),
                "note": u"\n".join(note), "by_lines": True}
    return {"has_beam": False, "ls": hi - lo, "rs": 0.0, "beam_w": 0.0, "beam_h": 0.0,
            "h": h, "st": st, "xs": [lo, hi], "ys": ys, "n_x": 2, "n_y": len(ys),
            "note": u"\n".join(note), "by_lines": True}


def build_section_geometry(line_pairs, tol=1.0, exclude_xs=None):
    """
    A-A 베이스 선분에서 단면 치수를 역산한다.

    반환 dict:
        has_beam  : 보 유무
        ls, rs    : 보 좌/우 슬래브 길이 (보 없으면 ls 만, rs=0)
        beam_w    : 보 폭 (없으면 0)
        beam_h    : 보 높이 (없으면 0)
        h         : 층고 (바닥선 ~ 슬래브 상단)
        st        : 슬래브 두께
        xs, ys    : 고유 X / 고유 Y 좌표
    실패 시 None.
    """
    # 선 역할로 먼저 읽는다 (끝 보 / 기초선 등 복잡한 단면). 판정 불가면 예전 방식.
    # 하부 경사 꺾임점을 받은 경우(exclude_xs)는 예전 방식 그대로.
    if not exclude_xs:
        try:
            _g = build_section_geometry_lines(line_pairs, tol=tol)
        except Exception:
            _g = None
        if _g is not None:
            return _g

    pts = []
    for p1, p2 in line_pairs:
        pts.append(p1); pts.append(p2)
    if not pts:
        return None

    def uniq(vals):
        out = []
        for v in sorted(vals):
            if not out or abs(v - out[-1]) > tol:
                out.append(v)
        return out

    xs = uniq(p[0] for p in pts)
    ys = uniq(p[1] for p in pts)
    if exclude_xs:
        # 하부 경사선의 꺾임점 X 는 보 판정/치수 산정에서 빼야 한다.
        # 경사 구간이 3개 이상이면 꺾임점만으로 X 고유값이 4를 넘어
        # "보 있음"으로 오판되기 때문. 다만 바닥선 양 끝은 외곽 박스와
        # 겹치므로 구간 양 끝 X 는 남긴다.
        _x_lo = xs[0]; _x_hi = xs[-1]
        _keep = []
        for _v in xs:
            _drop = False
            for _e in exclude_xs:
                if abs(_v - _e) <= tol:
                    _drop = True
                    break
            if _drop and (_x_lo + tol) < _v < (_x_hi - tol):
                continue
            _keep.append(_v)
        xs = _keep
    if len(xs) < 2 or len(ys) < 2:
        return None

    x_gaps = [xs[k + 1] - xs[k] for k in range(len(xs) - 1)]
    # Y 는 위에서부터 센다: 최상단이 슬래브 상단, 그 아래가 슬래브 하단,
    # 보가 있으면 그 아래가 보 하단, 맨 아래가 바닥선.
    ys_desc = list(reversed(ys))
    y_gaps = [ys_desc[k] - ys_desc[k + 1] for k in range(len(ys_desc) - 1)]

    h = ys[-1] - ys[0]
    st = y_gaps[0] if y_gaps else 0.0

    has_beam = (len(xs) >= 4)
    if has_beam:
        ls = x_gaps[0]
        beam_w = x_gaps[1]
        rs = x_gaps[2] if len(x_gaps) > 2 else 0.0
        # 보 높이는 "슬래브 상단 ~ 보 하단" 이다.
        # y_gaps[0] = 슬래브 두께, y_gaps[1] = 슬래브 하단~보 하단 이므로 둘을 더한다.
        # (프로그램 내부에서 beam_h 는 슬래브 상단 기준으로 쓰인다 —
        #  draw_section_outline 의 보 하단 = oy + height - beam_h)
        beam_h = (y_gaps[0] + y_gaps[1]) if len(y_gaps) > 1 else 0.0
    else:
        ls = x_gaps[0]
        beam_w = 0.0; rs = 0.0; beam_h = 0.0

    return {"has_beam": has_beam, "ls": ls, "rs": rs,
            "beam_w": beam_w, "beam_h": beam_h,
            "h": h, "st": st, "xs": xs, "ys": ys,
            "n_x": len(xs), "n_y": len(ys)}


def read_section_geometry_from_cad(exclude_xs=None):
    """A-A 베이스를 화면에서 선택받아 단면 치수를 반환. 취소/실패 시 None.

    exclude_xs: 하부 경사선의 꺾임점 X 목록. 주어지면 보 판정/치수 산정에서
    제외한다(경사 구간 3개 이상일 때 보 있음으로 오판되는 것을 막는다)."""
    line_pairs, all_points = _pick_cad_line_points()
    if line_pairs is None:
        return None
    geo = build_section_geometry(line_pairs, exclude_xs=exclude_xs)
    if geo is not None and geo.get("error"):
        messagebox.showwarning(u"단면읽기 중단", geo["error"])
        return None
    if geo is None:
        messagebox.showwarning(u"인식 실패",
            u"단면 치수를 읽지 못했습니다.\n"
            u"A-A 베이스(바닥선/슬래브/보 외곽)를 선택했는지 확인하세요.")
        return None
    try:
        dlog("SECTION_READ", has_beam=geo["has_beam"], ls=geo["ls"], rs=geo["rs"],
             beam_w=geo["beam_w"], beam_h=geo["beam_h"], h=geo["h"], st=geo["st"],
             n_x=geo["n_x"], n_y=geo["n_y"])
    except Exception:
        pass
    return geo


PLAN_PANEL_MIN = 1500.0     # 슬래브 칸으로 볼 최소 가로/세로 (이하면 보 띠로 본다)
PLAN_READ_LAST_NOTE = u""   # 마지막 [평면읽기] 판정 안내 (결과 창용)


def build_plan_panels(line_pairs, tol=1.0):
    """
    평면 선(수평 / 수직)으로 닫힌 칸을 찾는다.
    반환: {"panels": [(x0, x1, y0, y1), ...] (X 순), "w_x", "w_y"} / 선이 없으면 None
    """
    H = []; V = []
    for (x1, y1), (x2, y2) in (line_pairs or []):
        if abs(y2 - y1) <= tol and abs(x2 - x1) > tol:
            H.append((min(x1, x2), max(x1, x2), (y1 + y2) / 2.0))
        elif abs(x2 - x1) <= tol and abs(y2 - y1) > tol:
            V.append((min(y1, y2), max(y1, y2), (x1 + x2) / 2.0))
    if not H and not V:
        return None

    def uniq(vals):
        out = []
        for v in sorted(vals):
            if not out or v - out[-1] > tol:
                out.append(v)
        return out
    xs = uniq([s[0] for s in H] + [s[1] for s in H] + [s[2] for s in V])
    ys = uniq([s[2] for s in H] + [s[0] for s in V] + [s[1] for s in V])
    if len(xs) < 2 or len(ys) < 2:
        return None
    nx = len(xs) - 1; ny = len(ys) - 1

    def vwall(i, j):    # x = xs[i], y 구간 j
        x = xs[i]; a = ys[j]; b = ys[j + 1]
        return any(abs(s[2] - x) <= tol and s[0] <= a + tol and s[1] >= b - tol for s in V)

    def hwall(i, j):    # y = ys[j], x 구간 i
        y = ys[j]; a = xs[i]; b = xs[i + 1]
        return any(abs(s[2] - y) <= tol and s[0] <= a + tol and s[1] >= b - tol for s in H)

    seen = {}
    comps = []
    for i0 in range(nx):
        for j0 in range(ny):
            if (i0, j0) in seen:
                continue
            cid = len(comps); stack = [(i0, j0)]; seen[(i0, j0)] = cid; cells = []
            while stack:
                i, j = stack.pop(); cells.append((i, j))
                for di, dj, wall in ((1, 0, lambda: vwall(i + 1, j)),
                                     (-1, 0, lambda: vwall(i, j)),
                                     (0, 1, lambda: hwall(i, j + 1)),
                                     (0, -1, lambda: hwall(i, j))):
                    ni, nj = i + di, j + dj
                    if 0 <= ni < nx and 0 <= nj < ny and (ni, nj) not in seen and not wall():
                        seen[(ni, nj)] = cid; stack.append((ni, nj))
            comps.append(cells)

    box = []
    for cells in comps:
        box.append((min(c[0] for c in cells), max(c[0] for c in cells),
                    min(c[1] for c in cells), max(c[1] for c in cells)))
    panels = []
    for cid, cells in enumerate(comps):
        i_lo, i_hi, j_lo, j_hi = box[cid]
        if len(cells) != (i_hi - i_lo + 1) * (j_hi - j_lo + 1):
            # 빈 칸이 칸 안에 완전히 갇힌 작은 영역(기둥 등, 1500 이하)이면 직사각형으로 본다
            _cs = set(cells); _okr = True
            for i in range(i_lo, i_hi + 1):
                for j in range(j_lo, j_hi + 1):
                    if (i, j) in _cs:
                        continue
                    b = box[seen[(i, j)]]
                    _small = ((xs[b[1] + 1] - xs[b[0]]) <= PLAN_PANEL_MIN and
                              (ys[b[3] + 1] - ys[b[2]]) <= PLAN_PANEL_MIN)
                    if not (_small and b[0] > i_lo and b[1] < i_hi
                            and b[2] > j_lo and b[3] < j_hi):
                        _okr = False
                        break
                if not _okr:
                    break
            if not _okr:
                continue                            # 직사각형 아님 (보 띠가 이어진 영역)
        x0 = xs[i_lo]; x1 = xs[i_hi + 1]; y0 = ys[j_lo]; y1 = ys[j_hi + 1]
        if (x1 - x0) <= PLAN_PANEL_MIN or (y1 - y0) <= PLAN_PANEL_MIN:
            continue                                # 보 띠 / 모서리
        panels.append((x0, x1, y0, y1))
    panels.sort()
    return {"panels": panels, "w_x": xs[-1] - xs[0], "w_y": ys[-1] - ys[0]}


def plan_ys_from_panels(info, tol=1.0):
    """build_plan_panels 결과 -> (ys, 안내문, 경고문). 칸이 없으면 (전체 Y 폭, 안내, None)."""
    w_y = info["w_y"]
    P = info["panels"]
    if not P or (len(P) == 1 and abs((P[0][3] - P[0][2]) - w_y) <= tol
                 and abs((P[0][1] - P[0][0]) - info["w_x"]) <= tol):
        return w_y, u"", None                       # 외곽만 있는 평면: 지금과 같음
    hs = [p[3] - p[2] for p in P]
    ys = min(hs)
    note = u"슬래브 칸 {0}개 인식 - 바깥 Y 폭 {1:.0f} 에서 {2:.0f} 뺌 (보)".format(
        len(P), w_y, w_y - ys)
    warn = None
    if max(hs) - ys > tol:
        warn = (u"슬래브 칸마다 Y 길이가 다릅니다:\n" +
                u"\n".join(u"  칸 {0}: X {1:.0f}~{2:.0f}  Y 길이 {3:.2f}".format(
                    k + 1, p[0] - P[0][0], p[1] - P[0][0], p[3] - p[2])
                    for k, p in enumerate(P)) +
                u"\n\n짧은 쪽 YS {0:.2f} 로 통일합니다.\n"
                u"긴 칸은 동바리가 {1:.0f} 만큼 덜 들어가니 도면에서 확인하세요.".format(
                    ys, max(hs) - ys))
    return ys, note, warn


def read_plan_ys_from_cad(ls_hint=None, tol=1.0):
    """
    평면도를 화면에서 선택받아 YS(B-B 방향 길이)를 반환. 취소/실패 시 None.

    평면도는 항상 같은 방향으로 작도한다 — X 가 A-A 진행방향, Y 가 B-B 방향.
    따라서 Y 폭이 곧 YS 다. (예전에는 X폭/Y폭 중 LS 와 가까운 쪽을 진행방향으로
    추정했는데, 보가 있으면 X폭 = LS+보폭+RS 라서 LS 하나와 비교하면 오판했다)

    ls_hint 는 호출부 호환용으로 남겨둔 인자이며 사용하지 않는다.
    """
    line_pairs, all_points = _pick_cad_line_points()
    if line_pairs is None:
        return None
    xs = [p[0] for p in all_points]
    ys = [p[1] for p in all_points]
    w_x = max(xs) - min(xs)
    w_y = max(ys) - min(ys)
    if w_y <= tol:
        messagebox.showwarning(u"인식 실패",
            u"평면도의 Y방향 범위를 읽지 못했습니다.\n"
            u"평면도 외곽을 선택했는지 확인하세요.")
        return None

    ys_val = w_y
    # 보로 둘러싸인 평면: 닫힌 슬래브 칸의 Y 길이 (칸마다 다르면 짧은 쪽 + 경고)
    global PLAN_READ_LAST_NOTE
    PLAN_READ_LAST_NOTE = u""
    try:
        _pi = build_plan_panels(line_pairs, tol=tol)
        if _pi is not None:
            ys_val, PLAN_READ_LAST_NOTE, _pw = plan_ys_from_panels(_pi, tol=tol)
            if _pw:
                messagebox.showwarning(u"평면읽기 - 칸 길이 다름", _pw)
    except Exception as _e:
        print(u"[평면읽기] 칸 인식 실패 - 전체 Y 폭 사용: {0}".format(_e))
        ys_val = w_y
    try:
        dlog("PLAN_READ", w_x=w_x, w_y=w_y, ys=ys_val, note=PLAN_READ_LAST_NOTE)
    except Exception:
        pass
    return ys_val


def build_stair_profile(line_pairs, tol=1e-3):
    """
    선분 리스트에서 계단 프로파일을 만든다.

    수평 구간(dy≈0)만 바닥면으로 취급한다. 계단참은 "유독 긴 수평 구간"으로
    자연히 포함되며 별도 판별이 필요 없다. 단높이 R은 인접 수평 구간의 Y차이
    최빈값으로 구한다(수직선을 선택하지 않아도 계산됨).

    반환 dict:
        seg     : [(x_start, x_end, y), ...]  X 오름차순
        x_min/x_max/width
        y_min/y_max
        T       : 디딤판 폭(수평 구간 길이 최빈값)
        R       : 단높이(인접 구간 Y차 최빈값)
        N       : 단수(레벨이 바뀌는 횟수)
        landing : 가장 긴 수평 구간 길이(계단참 폭)
        rise_dir: "L"이면 X가 작아질수록 높아짐, "R"이면 X가 커질수록 높아짐
    실패 시 None.
    """
    from collections import Counter

    seg = []
    for (x1, y1), (x2, y2) in line_pairs:
        if abs(y2 - y1) < tol and abs(x2 - x1) > tol:
            seg.append((min(x1, x2), max(x1, x2), (y1 + y2) / 2.0))
    if len(seg) < 2:
        return None

    seg.sort(key=lambda s: (s[0], s[1]))

    lengths = [b - a for a, b, _ in seg]
    T = Counter(round(v, 1) for v in lengths).most_common(1)[0][0]

    diffs = []
    for k in range(len(seg) - 1):
        d = abs(seg[k + 1][2] - seg[k][2])
        if d > tol:
            diffs.append(round(d, 1))
    R = Counter(diffs).most_common(1)[0][0] if diffs else 0.0
    N = len(diffs)

    y_first = seg[0][2]
    y_last = seg[-1][2]
    rise_dir = "R" if y_last > y_first else "L"

    return {
        "seg": seg,
        "x_min": seg[0][0], "x_max": seg[-1][1],
        "width": seg[-1][1] - seg[0][0],
        "y_min": min(s[2] for s in seg), "y_max": max(s[2] for s in seg),
        "T": T, "R": R, "N": N,
        "landing": max(lengths),
        "rise_dir": rise_dir,
    }


def profile_level_at(prof, abs_x, tol=1e-6):
    """절대 X좌표가 속한 수평 구간의 Y를 반환. 범위 밖이면 가까운 끝 구간 값."""
    for a, b, y in prof["seg"]:
        if a - tol <= abs_x <= b + tol:
            return y
    if abs_x < prof["x_min"]:
        return prof["seg"][0][2]
    return prof["seg"][-1][2]


# 단코(riser)와 수직재 설치 위치가 이 값(mm) 이내면 한 단 위로 올려 계산한다.
STAIR_NOSING_TOL = 83.0


def profile_level_bumped(prof, abs_x, threshold=STAIR_NOSING_TOL, tol=1e-6):
    """
    절대 X좌표의 바닥 레벨을 반환하되, "이미 올라선 쪽 단코"까지의 거리가
    threshold 이내면 한 단 위 구간의 레벨을 반환한다.

    반환: (level, dist_to_climbed_riser, bumped)
          구간을 못 찾으면 (근사 레벨, None, False)
    """
    seg = prof["seg"]
    idx = None
    for k in range(len(seg)):
        a, b, y = seg[k]
        if a - tol <= abs_x <= b + tol:
            idx = k
            break
    if idx is None:
        return profile_level_at(prof, abs_x), None, False

    a, b, y = seg[idx]
    # 기준은 "진행 방향으로 아직 넘지 않은, 앞에 놓인 단코"까지의 거리다.
    # (이미 올라선 뒤쪽 단코는 아무리 가까워도 영향 없음)
    if prof.get("rise_dir") == "L":
        dist = abs_x - a        # 상행이 -X → 앞에 놓인 단코는 작은 X쪽
        nb = idx - 1            # 한 단 위는 왼쪽 인접 구간
    else:
        dist = b - abs_x        # 상행이 +X → 앞에 놓인 단코는 큰 X쪽
        nb = idx + 1            # 한 단 위는 오른쪽 인접 구간

    if dist <= threshold and 0 <= nb < len(seg) and seg[nb][2] > y + tol:
        return seg[nb][2], dist, True
    return y, dist, False


# ── 계단실 중간 슬래브 처리 ──
# 같은 X 에 수평선이 둘 이상이면 가장 낮은 선 = 바닥, 그 위 = 장애물
# (중간 슬래브/반대편 계단참). 수직재는 장애물이 있으면 그 상단에 올라선다.
# 계단실+보의 stair_beam_floor_obst 와 같은 규칙이다.
def _stair_split_floor_obst(raw, tol=1e-3):
    bps = sorted(set([r[0] for r in raw] + [r[1] for r in raw]))
    floor = []; obst = []
    for i in range(len(bps) - 1):
        a = bps[i]; b = bps[i + 1]
        if b - a <= tol:
            continue
        mid = (a + b) / 2.0
        ys = sorted(y for x0, x1, y in raw if x0 - tol <= mid <= x1 + tol)
        if not ys:
            continue
        floor.append((a, b, ys[0]))
        if ys[-1] - ys[0] > 1.0:
            obst.append((a, b, ys[-1]))

    def _merge(rows):
        out = []
        for a, b, y in rows:
            if out and abs(out[-1][2] - y) < tol and abs(out[-1][1] - a) < tol:
                out[-1] = (out[-1][0], b, y)
            else:
                out.append((a, b, y))
        return out

    floor = _merge(floor)
    obst = [o for o in _merge(obst) if o[1] - o[0] >= STAIR_BEAM_MIN_OBST]

    def _floor_at(x):
        for a, b, y in floor:
            if a - tol <= x <= b + tol:
                return y
        return None

    lines = []
    for r in raw:
        if not any(o[0] - tol <= r[0] and r[1] <= o[1] + tol for o in obst):
            continue
        fy = _floor_at((r[0] + r[1]) / 2.0)
        if fy is not None and r[2] > fy + 1.0:
            lines.append(r)
    return floor, obst, lines


def stair_profile_normalize(prof):
    # 프로파일에서 중간 슬래브(장애물)를 떼어 낸다. 여러 번 불러도 같다.
    # 장애물이 없으면 프로파일을 전혀 건드리지 않는다 (기존 결과 그대로).
    if not prof or prof.get("_mid_norm"):
        return prof
    from collections import Counter
    raw = sorted(prof.get("seg") or [], key=lambda s: (s[0], s[1]))
    floor, obst, lines = _stair_split_floor_obst(raw)
    prof["_mid_norm"] = True
    prof["obst"] = obst
    prof["obst_lines"] = lines
    if not obst or len(floor) < 2:
        prof["obst"] = []; prof["obst_lines"] = []
        return prof
    prof["raw_seg"] = raw
    prof["seg"] = floor
    lengths = [b - a for a, b, _ in floor]
    prof["T"] = Counter(round(v, 1) for v in lengths).most_common(1)[0][0]
    diffs = []
    for k in range(len(floor) - 1):
        d = abs(floor[k + 1][2] - floor[k][2])
        if d > 1e-3:
            diffs.append(round(d, 1))
    prof["R"] = Counter(diffs).most_common(1)[0][0] if diffs else 0.0
    prof["N"] = len(diffs)
    prof["rise_dir"] = "R" if floor[-1][2] > floor[0][2] else "L"
    prof["y_min"] = min(s[2] for s in floor)
    prof["y_max"] = max(s[2] for s in floor)
    prof["landing"] = max(lengths)
    try:
        dlog("STAIR_MID_SLAB", n_obst=len(obst), obst=obst,
             T=prof["T"], R=prof["R"], N=prof["N"], rise_dir=prof["rise_dir"])
    except Exception:
        pass
    print(u"[계단실] 중간 슬래브 {0}곳 인식 - 그 위 수직재는 슬래브 상단에 올라섭니다.".format(len(obst)))
    return prof


def stair_profile_level(prof, abs_x, tol=1e-6):
    # 수직재가 실제로 서는 레벨 = max(바닥(단코 83 규칙), 덮고 있는 장애물 상단)
    y, dist, bumped = profile_level_bumped(prof, abs_x)
    for a, b, yt in (prof.get("obst") or []):
        if a - tol <= abs_x <= b + tol and yt > y:
            y = yt; bumped = False
    return y, dist, bumped


def stair_profile_shift(prof_aa, prof_bb, coords):
    # 읽은 단면에서 수직재가 실제로 서는 최저 레벨 - 선 최저 바닥.
    # 0 이 아니면 '가장 낮은 선' 에 서는 수직재가 없다는 뜻 -> 기준을 올린다.
    profs = [p for p in (prof_aa, prof_bb) if p]
    if not profs or not coords:
        return 0.0
    base = min(float(p["y_min"]) for p in profs)
    lv = [stair_profile_level(p, p["x_min"] + float(c))[0]
          for p in profs for c in coords]
    s = min(lv) - base
    return s if s > 0.5 else 0.0


STAIR_BB_AUTO_RISE = True   # B-B 미읽음 + 오프셋 0 -> A-A 계단 끝 높이에서 시작하는 리턴 계단으로


def stair_floor_levels_from_profile(prof, h_coords, base_y, label=""):
    """
    수직재 지역 X좌표(0~width) 각각에 대해 실제 바닥 레벨을 반환.
    base_y: 전역 최저 바닥 Y(A-A/B-B 중 낮은 쪽) — 이 지점이 레벨 0이 된다.
    단코 83mm 규칙(profile_level_bumped)을 적용한다.
    """
    levels = {}
    rows = []
    for x in h_coords:
        xf = float(x)
        ax = prof["x_min"] + xf
        y, dist, bumped = stair_profile_level(prof, ax)   # 중간 슬래브 포함
        levels[xf] = y - base_y
        rows.append([xf, ax, (dist if dist is not None else "-"),
                     "Y" if bumped else "N", y - base_y])
    try:
        dlog_table("STAIR_NOSING_{0}".format(label or "?"),
                   ["x", "abs_x", "dist_to_riser", "bumped", "level"], rows)
    except Exception:
        pass
    return levels


def draw_stair_outline_profile(ms, ox, oy, prof, base_y, h):
    """
    프로파일 그대로 계단 외곽선을 그린다(계단참 포함, 실측 형상).
    ox/oy: 단면 원점, base_y: 전역 최저 바닥 Y, h: 외곽 박스 높이(층고).
    """
    ox = float(ox); oy = float(oy)
    w = prof["width"]
    draw_rect(ms, ox, oy, ox + w, oy + float(h))

    seg = prof["seg"]
    x0 = prof["x_min"]
    prev = None
    for a, b, y in seg:
        ya = oy + (y - base_y)
        draw_line(ms, ox + (a - x0), ya, ox + (b - x0), ya)
        if prev is not None:
            pa, pb, py = prev
            # 인접 구간 사이 단코(수직선)
            if abs(y - py) > 1e-6:
                xj = ox + (a - x0)
                draw_line(ms, xj, oy + (py - base_y), xj, ya)
        prev = (a, b, y)

    # 중간 슬래브(장애물) 선. 같은 X 범위의 위/아래 선은 양 끝을 세로로 닫는다.
    _ol = prof.get("obst_lines") or []
    for a, b, y in _ol:
        ya = oy + (y - base_y)
        draw_line(ms, ox + (a - x0), ya, ox + (b - x0), ya)
    for _i in range(len(_ol)):
        for _j in range(_i + 1, len(_ol)):
            p1 = _ol[_i]; p2 = _ol[_j]
            if abs(p1[0] - p2[0]) < 1.0 and abs(p1[1] - p2[1]) < 1.0:
                for _xe in (p1[0], p1[1]):
                    draw_line(ms, ox + (_xe - x0), oy + (p1[2] - base_y),
                              ox + (_xe - x0), oy + (p2[2] - base_y))


def draw_stair_top_lines(ms, ox, oy, length, h, slab_t, with_joist=True):
    """
    계단실 단면 상부: 슬래브선 + 옵셋선(12/62/187) + 장선(js50).
    일반 단면의 draw_section_outline 중 상부 라인 부분만 떼어낸 것.
    외곽 사각형은 draw_stair_outline_profile 이 이미 그리므로 여기서는 안 그린다.
    """
    ox = float(ox); oy = float(oy)
    length = float(length); h = float(h); slab_t = float(slab_t)

    draw_line(ms, ox, oy + h - slab_t, ox + length, oy + h - slab_t)
    for off in (12, 62, 187):
        y = oy + h - slab_t - off
        draw_line(ms, ox, y, ox + length, y)

    if not with_joist:
        return

    js_y = oy + h - slab_t - 62
    center_x = ox + length / 2.0
    positions = [center_x]
    pos = center_x + 180
    while pos <= ox + length:
        positions.append(pos); pos += 180
    pos = center_x - 180
    while pos >= ox:
        positions.append(pos); pos -= 180
    for px in positions:
        insert_block(ms, "js50", px, js_y)


def split_cc_groups(bb_coords, bb_spacings):
    """
    C-C(Y방향) 수직재를 "중심 305 구간"을 경계로 좌/우 두 플라이트 그룹으로 나눈다.
    계단실 Y방향 배치 규칙상 305는 정중앙에 정확히 하나 존재하며, 그 구간이
    두 플라이트를 나누는 경계다. 305가 없으면 가운데에서 절반으로 나눈다.

    반환: (left_coords, right_coords, x_split)
          x_split = 경계 X좌표(305 구간의 중앙). 나눌 수 없으면 None.
    """
    coords = [float(c) for c in (bb_coords or [])]
    sps = list(bb_spacings or [])
    if len(coords) < 2:
        return coords, [], None

    idx = None
    # 계단실 Y배치는 항상 [sp]*n + [중간재] + [sp]*n 대칭이므로 정중앙이 경계다.
    # (중간재가 305 가 아닌 값으로 바뀌어도 이 판정은 그대로 맞는다)
    if len(sps) % 2 == 1:
        _m = (len(sps) - 1) // 2
        if list(sps[:_m]) == list(sps[_m + 1:]):
            idx = _m
    if idx is None:
        for k, sp in enumerate(sps):
            if int(sp) == 305:
                idx = k
                break
    if idx is None:
        idx = max(0, len(coords) // 2 - 1)

    idx = min(idx, len(coords) - 2)
    left = coords[:idx + 1]
    right = coords[idx + 1:]
    x_split = (coords[idx] + coords[idx + 1]) / 2.0
    return left, right, x_split


def build_cc_floor_levels(bb_coords, bb_spacings, level_left, level_right):
    """C-C 수직재별 바닥 레벨 dict. 경계 왼쪽/오른쪽에 각 플라이트 레벨 부여."""
    left, right, _ = split_cc_groups(bb_coords, bb_spacings)
    fl = {}
    for c in left:
        fl[c] = float(level_left)
    for c in right:
        fl[c] = float(level_right)
    return fl


def draw_stair_step_floor(ms, ox, oy, ys, level_left, level_right, x_split):
    """
    C-C 외곽선의 바닥 단차선. 외곽 박스 바닥(oy)은 낮은 쪽 플라이트 기준이므로,
    높은 쪽 플라이트 구간에 바닥선을 올려 긋고 경계에 수직 단차선을 넣는다.
    """
    if x_split is None:
        return
    level_left = float(level_left); level_right = float(level_right)
    if abs(level_left - level_right) < 1e-6:
        return
    ox = float(ox); oy = float(oy); ys = float(ys)
    xs = ox + float(x_split)
    if level_left > level_right:
        draw_line(ms, ox, oy + level_left, xs, oy + level_left)
    else:
        draw_line(ms, xs, oy + level_right, ox + ys, oy + level_right)
    draw_line(ms, xs, oy, xs, oy + max(level_left, level_right))


def split_stair_top_lines(line_pairs, ratio=0.75, st_min=30.0, st_max=600.0,
                          tol=1e-3):
    """
    계단 선택 안에 섞인 '상부 슬래브선'을 분리한다.

    선택 영역 전폭의 ratio 이상을 덮는 수평선만 상부선 후보로 본다.
    디딤판(T)이나 계단참은 전폭에 한참 못 미치므로 걸리지 않는다.
    후보 중 Y 가 가장 높은 두 줄의 간격이 슬래브 두께 범위(st_min~st_max)면
    상단/하단으로 채택하고, 그 두 줄만 계단 프로파일 입력에서 뺀다.

    반환: (rest_line_pairs, slab_top, slab_bot, full_w, n_cand)
          상부선을 못 찾으면 slab_top/slab_bot 이 None 이고 rest 는 입력 그대로.
    """
    xs_all = []
    for (x1, y1), (x2, y2) in line_pairs:
        xs_all.append(x1); xs_all.append(x2)
    if not xs_all:
        return line_pairs, None, None, 0.0, 0
    full_w = max(xs_all) - min(xs_all)
    if full_w <= tol:
        return line_pairs, None, None, full_w, 0

    cands = []
    for lp in line_pairs:
        (x1, y1), (x2, y2) = lp
        if abs(y2 - y1) < tol and abs(x2 - x1) >= ratio * full_w:
            cands.append((round((y1 + y2) / 2.0, 3), lp))
    cands.sort(key=lambda c: -c[0])

    slab_top = None; slab_bot = None
    drop = set()
    if len(cands) >= 2 and st_min <= (cands[0][0] - cands[1][0]) <= st_max:
        slab_top = cands[0][0]; slab_bot = cands[1][0]
        drop = set([id(cands[0][1]), id(cands[1][1])])
    elif len(cands) >= 1:
        slab_top = cands[0][0]
        drop = set([id(cands[0][1])])

    rest = [lp for lp in line_pairs if id(lp) not in drop]
    return rest, slab_top, slab_bot, full_w, len(cands)


def read_stair_profile_from_cad():
    """
    계단 외곽선(+선택 시 상부 슬래브선)을 화면에서 선택받아 프로파일을 반환.

    상부 슬래브 상단/하단선을 함께 선택하면 층고와 슬래브 두께까지 같이 읽는다
    (split_stair_top_lines 참조). 상부선을 안 넣으면 기존과 동일하게 동작한다.
    취소/실패 시 None.
    """
    line_pairs, all_points = _pick_cad_line_points()
    if line_pairs is None:
        return None
    rest, slab_top, slab_bot, full_w, n_cand = split_stair_top_lines(line_pairs)
    prof = build_stair_profile(rest)
    if prof is None:
        messagebox.showwarning(u"인식 실패",
            u"수평 구간을 2개 이상 찾지 못했습니다.\n"
            u"계단참 + 디딤판 외곽선을 선택했는지 확인하세요.")
        return None
    stair_profile_normalize(prof)       # 중간 슬래브 분리
    prof["slab_top"] = slab_top
    prof["slab_bot"] = slab_bot
    prof["slab_t"] = ((slab_top - slab_bot)
                      if (slab_top is not None and slab_bot is not None) else None)
    try:
        dlog("STAIR_PROFILE_READ", width=prof["width"], T=prof["T"], R=prof["R"],
             N=prof["N"], landing=prof["landing"], rise_dir=prof["rise_dir"],
             y_min=prof["y_min"], y_max=prof["y_max"], n_seg=len(prof["seg"]),
             full_w=full_w, n_top_cand=n_cand,
             slab_top=(slab_top if slab_top is not None else "-"),
             slab_t=(prof["slab_t"] if prof["slab_t"] else "-"))
    except Exception:
        pass
    return prof

# ============================================================
# Claude API 이미지 분석
# ============================================================
def analyze_image(jpg_path):
    client = anthropic.Anthropic(api_key=API_KEY)
    with open(jpg_path, "rb") as f:
        image_data = base64.b64encode(f.read()).decode("utf-8")
    ext = jpg_path.lower().split(".")[-1]
    media_type = "image/jpeg" if ext in ["jpg","jpeg"] else "image/png"
    prompt = """This is a Korean construction estimate document. Extract information and respond ONLY with valid JSON.
Format:
{"title":"full title text","items":[{"name":"item name","quantity":0,"note":"note text"}]}
Rules: title from 제목 label, items all rows with 품명/수량/비고, note exactly as written."""
    response = client.messages.create(
        model="claude-opus-4-5", max_tokens=2000,
        messages=[{"role":"user","content":[
            {"type":"image","source":{"type":"base64","media_type":media_type,"data":image_data}},
            {"type":"text","text":prompt}
        ]}]
    )
    text = re.sub(r"```json|```","",response.content[0].text.strip()).strip()
    return json.loads(text)

# ============================================================
# 동바리 계산 함수들
# ============================================================
def check_gap(gap, last_h):
    if gap < 200: return False
    if last_h == 305: return True
    if gap > last_h / 2.0: return False
    return True

def calc_spacing(length, max_h):
    length = float(length); max_h = int(max_h)
    candidates = [s for s in SPACING if s <= max_h]; candidates.sort(reverse=True)
    for main_h in candidates:
        max_count = int(length // main_h)
        for n_main in range(max_count, 0, -1):
            remaining = length - n_main * main_h
            gap = remaining / 2.0
            if check_gap(gap, main_h): return gap, [main_h] * n_main
        sub_candidates = [s for s in candidates if s < main_h]
        for sub_h in sub_candidates:
            for n_main in range(max_count, 0, -1):
                for n_sub in range(1, 4):
                    total = n_main * main_h + n_sub * sub_h
                    gap = (length - total) / 2.0
                    if gap < 0: break
                    if check_gap(gap, main_h): return gap, [sub_h]*n_sub + [main_h]*n_main
    return None

def get_coords(length, max_h):
    result = calc_spacing(length, max_h)
    if result is None: return None, None
    gap, spacings = result
    coords = [gap]; pos = gap
    for s in spacings: pos += s; coords.append(pos)
    return gap, coords

def calc_spacing_one_dir(length, max_h, prefer_variety=False):
    """prefer_variety=True 면 '최대 부재 우선'보다 '부재 종류 최소'를 앞세운다.
    (보 있는 단면에서 반대쪽이 이미 최대 수평재를 쓸 때 3종 혼용을 피하는 용도)"""
    candidates = [s for s in SPACING if s <= int(max_h)]; candidates.sort(reverse=True)
    results = []
    def dfs(remaining, spacings, depth):
        if depth > 20: return
        last_sp = spacings[-1] if spacings else candidates[0]
        if remaining == 0: results.append((0, list(spacings))); return
        if check_gap(remaining, last_sp): results.append((remaining, list(spacings))); return
        for sp in candidates:
            if remaining - sp < 0: continue
            spacings.append(sp); dfs(remaining-sp, spacings, depth+1); spacings.pop()
    dfs(float(length), [], 0)
    if not results: return None
    def is_valid(sp):
        """중간에 작은 부재가 끼는 패턴 제거: 큰→작→큰 불가"""
        for i in range(1, len(sp)-1):
            if sp[i] < sp[i-1] and sp[i] < sp[i+1]:
                return False
        return True
    results = [r for r in results if is_valid(r[1])]
    if prefer_variety:
        # 혼용 회피 모드에서는 check_gap 의 305 예외(마지막이 305면 여유 무제한)
        # 때문에 생기는 퇴화 해를 걸러낸다. 예를 들어 긴 구간을 [305] 하나로
        # 때우고 나머지를 전부 여유로 남기는 배치는 종류가 1종이라 최상위로
        # 올라와 버린다. 여유는 가장 큰 부재의 절반 이내여야 한다.
        results = [r for r in results
                   if r[1] and r[0] <= max(r[1]) / 2.0 + 1e-6]
    if not results: return None
    def sort_key(r):
        gap, sp = r
        if not sp: return (0, 0, 0, gap, 0, 0)
        s = sorted(sp, reverse=True)
        mean = sum(sp) / len(sp)
        std = (sum((x - mean)**2 for x in sp) / len(sp)) ** 0.5
        # 305 개수 최소 → (혼용 회피 모드면 부재 종류 최소) → max 부재 최대
        # → gap 최소 → 표준편차 최소 → sum 최대
        # prefer_variety=False 면 _var 가 항상 0이라 기존 순서와 동일하다.
        _var = len(set(sp)) if prefer_variety else 0
        return (sp.count(305), _var, -s[0], gap, round(std, 1), -sum(sp))
    results.sort(key=sort_key)
    best_gap, best_sp = results[0]
    # 보 옆(첫 위치)부터 큰 값이 오도록 내림차순 정렬 고정
    # (DFS 탐색 순서에 따라 동일 멀티셋이라도 순서가 뒤바뀌어 나올 수 있으므로 강제 보정)
    best_sp = sorted(best_sp, reverse=True)
    return best_gap, best_sp

def get_beam_vert_count(beam_w):
    """보폭(beam_w)에 따른 하부 수직재 개수 반환.
    900 미만: 2개, 900↑: 3개, 1300↑: 4개, 1900↑: 5개, 2500↑: 6개"""
    beam_w = float(beam_w)
    if beam_w >= 2500: return 6
    if beam_w >= 1900: return 5
    if beam_w >= 1300: return 4
    if beam_w >= 900:  return 3
    return 2

def calc_spacing_with_beam(ls, rs, beam_w, beam_gap, max_hl, beam_gap_r=None):
    # [수정] beam_gap 은 좌측 gap. beam_gap_r 이 주어지면 우측은 그 값을 쓴다.
    # (한쪽만 400 등으로 키워 609 없이 풀리게 하는 용도)
    beam_gap_l = float(beam_gap)
    beam_gap_r = float(beam_gap_r) if beam_gap_r is not None else beam_gap_l
    # 보폭에 따라 하부 수직재 개수(n_vert)를 구간별로 결정.
    # 수직재 n_vert개 -> 609 스팬 (n_vert-1)개, half(중심~끝 수직재 거리) = (n_vert-1)*609/2
    n_vert = get_beam_vert_count(beam_w)
    n_span = n_vert - 1
    half = n_span * 609.0 / 2.0

    first_slab_left  = -(half + beam_gap_l)
    first_slab_right = +(half + beam_gap_r)
    left_length  = ls + beam_w/2.0 - beam_gap_l - half
    right_length = rs + beam_w/2.0 - beam_gap_r - half
    left_result  = calc_spacing_one_dir(left_length,  max_hl)
    right_result = calc_spacing_one_dir(right_length, max_hl)
    if left_result is None or right_result is None: return None,None,None,None,None,None,half
    left_gap,  left_spacings  = left_result
    right_gap, right_spacings = right_result

    # ── 3종 혼용 회피 ──
    # 최대 수평재는 좌/우 중 한 곳에만 들어가면 된다. 한쪽이 이미 쓰고 있으면
    # 반대쪽은 "최대 부재 우선"보다 "부재 종류 최소"를 앞세워 다시 푼다
    # (그래도 최대 부재를 쓸 수 있으면 쓴다). 3종 이상으로 섞인 쪽만 대상이고,
    # 바꾼 뒤에도 최대 수평재가 좌우 어느 한쪽에는 남아 있어야 채택한다.
    _cd = [s for s in SPACING if s <= int(max_hl)]
    _max_sp = max(_cd) if _cd else 0
    def _has_max(_sp):
        return _max_sp in _sp
    _had_max = _has_max(left_spacings) or _has_max(right_spacings)
    _alt_l = calc_spacing_one_dir(left_length,  max_hl, prefer_variety=True)
    _alt_r = calc_spacing_one_dir(right_length, max_hl, prefer_variety=True)
    _order = sorted(("l", "r"),
                    key=lambda s: -len(set(left_spacings if s == "l"
                                           else right_spacings)))
    for _side in _order:
        _cur = left_spacings if _side == "l" else right_spacings
        if len(set(_cur)) < 3:
            continue
        _a = _alt_l if _side == "l" else _alt_r
        if _a is None or len(set(_a[1])) >= len(set(_cur)):
            continue
        _nl = _a[1] if _side == "l" else left_spacings
        _nr = _a[1] if _side == "r" else right_spacings
        if (_has_max(_nl) or _has_max(_nr)) or not _had_max:
            if _side == "l":
                left_gap, left_spacings = _a
            else:
                right_gap, right_spacings = _a

    left_positions = []
    pos = first_slab_left; left_positions.append(pos)
    for sp in left_spacings: pos -= sp; left_positions.insert(0, pos)
    right_sp_place = list(right_spacings)
    right_positions = []
    pos = first_slab_right; right_positions.append(pos)
    for sp in right_sp_place: pos += sp; right_positions.append(pos)

    # 하부 수직재(보 하부): -half ~ +half 사이 609 간격으로 n_vert개
    inner_coords = [-half + k * 609.0 for k in range(n_vert)]
    coords        = left_positions + inner_coords + right_positions
    beam_inner_sp = [beam_gap_l] + [609] * n_span + [beam_gap_r]

    left_sp_display  = list(reversed(left_spacings))
    right_sp_display = list(right_sp_place)
    spacings = left_sp_display + beam_inner_sp + list(right_sp_display)
    left_sp_place = list(reversed(left_spacings))
    return left_gap, coords, spacings, left_sp_place, right_sp_place, right_gap, half

def calc_section(height, slab_t, jack_min=190, jack_max=400, jack_fixed=None, jack_user=None):
    real_h = height - slab_t - 187
    # P17 개수 탐색 상한을 고정 10개가 아니라 층고(real_h)에 맞춰 동적으로 계산.
    # (기존에는 n in range(10,0,-1) 로 고정돼 있어, 층고가 매우 높은 경우
    #  P17을 10개 이상 써야 하는데도 탐색 자체가 안 되어 계산불가로 나왔음)
    n_max = int(real_h // 1725) + 1

    if jack_user is not None:
        jack_fixed = int(jack_user)

    if jack_fixed is not None:
        # jack 고정 시 P17 최대 탐색
        for n in range(n_max, 0, -1):
            for upper in [0] + UPPER_PARTS:
                remaining = real_h - n*1725 - upper
                if remaining < 0: continue
                top = remaining - jack_fixed
                if 280 <= top <= 400:
                    return {"jack":jack_fixed,"n_p17":n,"upper":upper,"top":top,
                            "coords":calc_v_coords(jack_fixed,n,upper,top)}
        return None

    # jack 범위 우선 → P17 최대 → upper → top 범위
    # [수정] 잭은 현장에서 10mm 단위로 쓰므로 10단위로 먼저 탐색한다.
    # 10단위로 해가 전혀 없을 때만 1mm 단위로 재탐색해(_step=1) 기존에
    # 계산되던 케이스가 갑자기 실패하지 않도록 한다.
    for _step in (10, 1):
        for jack_range, top_range in [
            (range(300, 351, _step), (300, 350)),   # 1순위: jack 300~350, top 300~350
            (range(300, 351, _step), (280, 400)),   # 2순위: jack 300~350, top 280~400
            (range(190, 300, _step), (280, 400)),   # 3순위: jack 190~299
            (range(350, jack_max+1, _step), (280, 400)),  # 4순위: jack 350~400
        ]:
            for jack in jack_range:
                for n in range(n_max, 0, -1):
                    for upper in [0] + UPPER_PARTS:
                        remaining = real_h - n*1725 - upper
                        if remaining < 0: continue
                        top = remaining - jack
                        if top_range[0] <= top <= top_range[1]:
                            return {"jack":jack,"n_p17":n,"upper":upper,"top":top,
                                    "coords":calc_v_coords(jack,n,upper,top)}
    return None

def calc_section_pair(h, st, beam_h, jack_user=None):
    if jack_user is not None:
        sec_slab = calc_section(h,       st, jack_user=jack_user)
        sec_beam = calc_section(h-beam_h, 84, jack_user=jack_user)
        return (sec_slab, sec_beam) if sec_slab and sec_beam else (sec_slab, None)
    # [수정] 10단위 우선 → 없으면 1단위로 확장
    for jack in (list(range(300,351,10))+list(range(190,300,10))+list(range(350,401,10))
                 +list(range(300,351))+list(range(190,300))+list(range(350,401))):
        sec_slab = calc_section(h,    st, jack_fixed=jack)
        sec_beam = calc_section(h-beam_h, 84, jack_fixed=jack)
        if sec_slab and sec_beam: return sec_slab, sec_beam
    return calc_section(h,st), calc_section(h-beam_h,84)

def calc_v_coords(jack, n_p17, upper, top):
    coords=[0,jack]; pos=jack
    for _ in range(n_p17): pos+=1725; coords.append(pos)
    if upper>0: pos+=upper; coords.append(pos)
    pos+=top; coords.append(pos)
    return coords

# ============================================================
# ZWCAD 함수들 (기존과 동일)
# ============================================================
def insert_block(ms, name, x, y, z=0.0, scale=1.0, rotation=0.0, yscale=None):
    pt = win32com.client.VARIANT(pythoncom.VT_ARRAY|pythoncom.VT_R8,[float(x),float(y),float(z)])
    try: ms.InsertBlock(pt, name, scale, (scale if yscale is None else yscale), scale, rotation)
    except Exception as e: print("블록 오류 [{0}]: {1}".format(name,str(e)))

def get_h_block_name_plan(spacing, direction):
    # 표준 부재는 _H03/_H06/_H09/_H12, 그 외 길이(400, 500 등)는 _H{길이}.
    # (기존에는 매핑에 없는 길이가 조용히 _H12(1219)로 떨어져,
    #  400 자리에 1219짜리 블록이 들어갔다)
    mapping={1219:"_H12",914:"_H09",609:"_H06",305:"_H03"}
    _sp=int(spacing)
    base=mapping.get(_sp,"_H{0}".format(_sp))
    return base+("_h" if direction=="x" else "_v")

def get_h_block_name_section(spacing):
    # 비표준 길이는 _H{길이} (비표준 길이 블록 명명 규칙)
    mapping={1219:"_H12",914:"_H09",609:"_H06",305:"_H03"}
    _sp=int(spacing)
    return mapping.get(_sp,"_H{0}".format(_sp))

def get_brace_name(v_height, h_spacing, side):
    vc=V_CODE.get(int(v_height)); hc=H_CODE.get(int(h_spacing))
    if vc and hc: return "b{0}{1}{2}".format(vc,hc,side)
    return None

def add_dim(ms, x1,y1,x2,y2,dx,dy,text):
    pt1=win32com.client.VARIANT(pythoncom.VT_ARRAY|pythoncom.VT_R8,[float(x1),float(y1),0.0])
    pt2=win32com.client.VARIANT(pythoncom.VT_ARRAY|pythoncom.VT_R8,[float(x2),float(y2),0.0])
    ptl=win32com.client.VARIANT(pythoncom.VT_ARRAY|pythoncom.VT_R8,[float(dx),float(dy),0.0])
    try:
        dim=ms.AddDimAligned(pt1,pt2,ptl); dim.TextOverride=text
    except Exception as e: print("치수 오류: {0}".format(str(e)))

def format_dim_group(cnt, sp):
    if cnt==1: return "<>"
    return "{0} @ {1:,}\n=<>".format(cnt,int(sp))

def draw_line(ms,x1,y1,x2,y2):
    pt1=win32com.client.VARIANT(pythoncom.VT_ARRAY|pythoncom.VT_R8,[float(x1),float(y1),0.0])
    pt2=win32com.client.VARIANT(pythoncom.VT_ARRAY|pythoncom.VT_R8,[float(x2),float(y2),0.0])
    try: ms.AddLine(pt1,pt2)
    except Exception as e: print("선 오류: {0}".format(str(e)))

def draw_rect(ms,x1,y1,x2,y2):
    draw_line(ms,x1,y1,x2,y1); draw_line(ms,x2,y1,x2,y2)
    draw_line(ms,x2,y2,x1,y2); draw_line(ms,x1,y2,x1,y1)


# ============================================================
# 벽연결재 (wall tie)
# ============================================================
# 구조적으로 필요한 경우에만 설치한다. 기본은 꺼짐.
#
# 참조 MGT 역산 결과
#   - 시작 : 최외곽 기둥의 '수직재 최상단' 절점 (= 받침철물 하부)
#            z_levels 마지막 원소는 유헤드 상단이므로 그 하나 아래
#   - 끝   : 같은 Y·Z 에서 벽 방향으로 WALL_TIE_DIST 만큼
#   - 부재 : BEAM, iMAT 2, iPRO 4
#   - 구속 : 끝단만 110000 (Dx, Dy). Dz 와 회전은 자유
#   - 릴리즈/하중 : 없음 (하중 블록 뒤에 붙여 자동 제외)

WALL_TIE_SEC    = 4          # MGT iPRO. 4=수평연결재, 5=벽지지재
WALL_TIE_MAT    = 2          # iMAT. 2 = STK400
WALL_TIE_CONST  = "110000"   # Dx, Dy 만 구속
WALL_TIE_DIST   = 300.0      # 벽까지의 기본 거리(mm)
WALL_TIE_STEP   = 2          # 하나 걸러 하나
WALL_TIE_COLOR  = 240        # 도면 색(ACI). 선홍색이 아니면 이 값만 바꾼다
WALL_TIE_WIDTH  = 20.0       # 도면 폴리선 폭

WALL_TIE_FACES = ("L", "R", "F", "B")
WALL_TIE_FACE_NAME = {"L": u"좌측면(X-)", "R": u"우측면(X+)",
                      "F": u"정면(Y-)",   "B": u"배면(Y+)"}

# 엑셀 '벽연결재_N' 매크로가 보는 체크 셀 ("이" 시트).
# VBA 의 Cells(165, 42/50/58/65/73/81/88/95) 를 A1 표기로 옮긴 것.
# 간격이 8,8,7,8,8,7,7 로 불규칙해서 계산이 아니라 표로 둔다.
WALL_TIE_CELLS = {1: "AP165", 2: "AX165", 3: "BF165", 4: "BM165",
                  5: "BU165", 6: "CC165", 7: "CJ165", 8: "CQ165"}


def wall_tie_z_indices(n_z, z_multi=False, step=WALL_TIE_STEP):
    """
    벽연결재가 붙는 Z 인덱스 목록 (z_levels 기준, 위에서 아래로).

    z_levels 의 마지막은 유헤드 상단이므로 그 하나 아래(n_z-2)가
    '수직재 최상단 = 받침철물 하부' 다. 거기서 시작한다.
    z_multi 가 False 면 그 한 줄만, True 면 아래로 하나 걸러 하나.
    """
    top = int(n_z) - 2
    if top < 0:
        return []
    if not z_multi:
        return [top]
    return list(range(top, -1, -int(step)))


def wall_tie_points(nx, ny, n_z, faces, z_multi=False, step=WALL_TIE_STEP):
    """
    벽연결재가 들어갈 자리를 (면, xi, yi, zi) 목록으로 돌려준다.

    nx, ny : 그 그룹의 X / Y 수직재 개수
    faces  : {"L":bool, "R":bool, "F":bool, "B":bool}
    스텝은 '그 면을 따라가는 방향' 으로 건다.
      좌/우측면(X면) -> Y 로 하나 걸러,  정/배면(Y면) -> X 로 하나 걸러
    모서리 기둥이 두 면에 걸리면 방향이 다른 별개 부재이므로 둘 다 남긴다.
    """
    nx = int(nx); ny = int(ny)
    zs = wall_tie_z_indices(n_z, z_multi, step)
    if nx < 1 or ny < 1 or not zs:
        return []
    out = []
    for f in WALL_TIE_FACES:
        if not (faces or {}).get(f):
            continue
        if f in ("L", "R"):
            xi = 0 if f == "L" else nx - 1
            cells = [(xi, yi) for yi in range(0, ny, int(step))]
        else:
            yi = 0 if f == "F" else ny - 1
            cells = [(xi, yi) for xi in range(0, nx, int(step))]
        for xi, yi in cells:
            for zi in zs:
                out.append((f, xi, yi, zi))
    return out


def wall_tie_norm(wt):
    """conf 를 그대로 받았든 db 를 받았든 conf 로 맞춰준다."""
    if not wt:
        return None
    if isinstance(wt, dict) and "faces" in wt and "dist" in wt:
        return wt
    return wall_tie_conf(wt)


def wall_tie_elem_line(el_id, n1, n2):
    """벽연결재 부재 한 줄. n1 = 기둥 절점, n2 = 벽 절점 (순서 중요)."""
    return "{0}, BEAM  ,    {1},     {2},    {3},    {4},    0".format(
        el_id, WALL_TIE_MAT, WALL_TIE_SEC, n1, n2)


def wall_tie_rls_lines(el_id):
    """
    벽연결재 빔엔드 릴리즈. i단(기둥 쪽)만 본체와 같게 주고
    j단(벽 쪽)은 강결이다. 참조 MGT 의 652~654 와 같은 모양.
    """
    return ["   {0},  NO, 000011, 0, 0, 0, 0, 0.1, 0.1".format(el_id),
            "             000000, 0, 0, 0, 0, 0, 0, "]


def wall_tie_const_line(node_id):
    """벽연결재 끝단 구속 — Dx, Dy 만."""
    return "{0}, {1}".format(node_id, WALL_TIE_CONST)


# ── 벽연결재 도면 ──
# MGT 를 만들 때 벽연결재 절점을 찍는 자리에서 좌표를 같이 기록해 두고
# (wall_tie_geom_add), 도면은 그 기록을 그대로 그린다 (draw_wall_ties).
# 도면 쪽에서 좌표를 다시 계산하지 않으므로 MGT 와 도면이 어긋날 수 없다.
WALL_TIE_MARK = 100.0      # 단면에서 '수직 방향' 벽연결재를 표시하는 사각 크기(mm)
_WALL_TIE_GEOM = []        # [(면, x, y, z, dx, dy)] mm, MGT 생성기가 채운다


def wall_tie_geom_reset():
    del _WALL_TIE_GEOM[:]


def wall_tie_geom_add(face, x, y, z, dx, dy):
    _WALL_TIE_GEOM.append((face, float(x), float(y), float(z),
                           float(dx), float(dy)))


def draw_wall_pline(ms, pts, closed=False, width=None, color=None):
    # 폭 WALL_TIE_WIDTH, 색 WALL_TIE_COLOR 폴리선 하나. 블럭 아님.
    flat = []
    for _x, _y in pts:
        flat += [float(_x), float(_y)]
    try:
        arr = win32com.client.VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_R8, flat)
        pl = ms.AddLightWeightPolyline(arr)
    except Exception as e:
        print(u"벽연결재 선 오류: {0}".format(e))
        return None
    try:
        pl.ConstantWidth = WALL_TIE_WIDTH if width is None else width
    except Exception:
        for _k in range(len(pts) - 1):
            try:
                _w = WALL_TIE_WIDTH if width is None else width
                pl.SetWidth(_k, _w, _w)
            except Exception:
                pass
    if closed:
        try:
            pl.Closed = True
        except Exception:
            pass
    try:
        pl.Color = WALL_TIE_COLOR if color is None else color
    except Exception as e:
        print(u"벽연결재 색 지정 오류: {0}".format(e))
    return pl


def _wall_tie_mark(ms, cx, cy):
    _h = WALL_TIE_MARK / 2.0
    return draw_wall_pline(ms, [(cx - _h, cy - _h), (cx + _h, cy - _h),
                                (cx + _h, cy + _h), (cx - _h, cy + _h)],
                           closed=True)


def draw_wall_ties(ms, plan_x0, plan_y0, aa_x0, bb_x0, base_y):
    # plan_x0, plan_y0 : 평면에서 MGT 좌표 (0,0) 이 오는 도면 위치
    # aa_x0 / bb_x0    : A-A / B-B 단면에서 MGT X / Y = 0 이 오는 도면 X
    # base_y           : 단면 바닥(잭 하단) 도면 Y. 높이는 base_y + z
    # 반환: (평면 개수, A-A 개수, B-B 개수). 그린 뒤 기록은 비운다.
    geom = list(_WALL_TIE_GEOM)
    wall_tie_geom_reset()
    if not geom:
        return (0, 0, 0)
    seen = set()
    n_p = n_a = n_b = 0
    for _f, x, y, z, dx, dy in geom:
        k = ("p", _f, round(x, 1), round(y, 1))
        if k not in seen:
            seen.add(k)
            draw_wall_pline(ms, [(plan_x0 + x, plan_y0 + y),
                                 (plan_x0 + x + dx, plan_y0 + y + dy)])
            n_p += 1
        # A-A (X-Z): X 방향 벽연결재는 선, Y 방향은 점(사각 표시)
        if abs(dx) > 1e-6:
            k = ("a", round(x, 1), round(z, 1), round(dx, 1))
            if k not in seen:
                seen.add(k)
                draw_wall_pline(ms, [(aa_x0 + x, base_y + z),
                                     (aa_x0 + x + dx, base_y + z)])
                n_a += 1
        else:
            k = ("am", round(x, 1), round(z, 1))
            if k not in seen:
                seen.add(k)
                _wall_tie_mark(ms, aa_x0 + x, base_y + z)
                n_a += 1
        # B-B (Y-Z): Y 방향 벽연결재는 선, X 방향은 점(사각 표시)
        if abs(dy) > 1e-6:
            k = ("b", round(y, 1), round(z, 1), round(dy, 1))
            if k not in seen:
                seen.add(k)
                draw_wall_pline(ms, [(bb_x0 + y, base_y + z),
                                     (bb_x0 + y + dy, base_y + z)])
                n_b += 1
        else:
            k = ("bm", round(y, 1), round(z, 1))
            if k not in seen:
                seen.add(k)
                _wall_tie_mark(ms, bb_x0 + y, base_y + z)
                n_b += 1
    print(u"  [벽연결재] 도면 표기 - 평면 {0} / A-A {1} / B-B {2} (MGT 부재 {3})".format(
        n_p, n_a, n_b, len(geom)))
    return (n_p, n_a, n_b)


# ============================================================
# 단면 케이스 (모드) 판정 - 한 곳에서만
# ============================================================
# (키, 이름). 우선순위는 section_case() 순서 = 도면 분기 순서.
SECTION_CASES = [
    ("slab", u"슬래브"),
    ("beam", u"보"),
    ("deck", u"데크"),
    ("slope", u"하부경사"),
    ("slope_beam", u"하부경사+보"),
    ("slope_deck", u"데크+하부경사"),
    ("upslope", u"상부경사"),
    ("upslope_beam", u"상부경사+보"),
    ("stair", u"계단실"),
    ("sb", u"계단실+보"),
]
SECTION_CASE_NAME = dict(SECTION_CASES)


def section_case(db):
    """
    단면 입력(db) -> 케이스 키. 우선순위:
      계단실+보 > 계단실 > 하부경사(데크 / 보 / 기본) > 상부경사(보 / 기본)
      > 데크 > 보 > 슬래브
    데크는 입력 단계에서 has_beam 이 True 로 들어온다. 상부경사 + 데크는
    '상부경사+보' 로 가고, 거기서 '아직 미지원' 으로 막힌다 (지금과 같음).
    """
    if db.get("sb_mode"):
        return "sb"
    if db.get("stair_mode"):
        return "stair"
    if db.get("slope_mode"):
        if db.get("has_beam"):
            return "slope_deck" if db.get("is_deck") else "slope_beam"
        return "slope"
    if db.get("upslope_mode"):
        return "upslope_beam" if db.get("has_beam") else "upslope"
    if db.get("is_deck"):
        return "deck"
    if db.get("has_beam"):
        return "beam"
    return "slab"


def section_case_flags(case):
    """케이스 키 -> db 플래그 (탭3 '케이스' 칸에서 쓸 예정)."""
    f = {"sb_mode": False, "stair_mode": False, "slope_mode": False,
         "upslope_mode": False, "is_deck": False, "has_beam": False}
    if case == "sb":
        f["sb_mode"] = True
    elif case == "stair":
        f["stair_mode"] = True
    elif case in ("slope", "slope_beam", "slope_deck"):
        f["slope_mode"] = True
    elif case in ("upslope", "upslope_beam"):
        f["upslope_mode"] = True
    if case in ("beam", "deck", "slope_beam", "slope_deck", "upslope_beam"):
        f["has_beam"] = True
    if case in ("deck", "slope_deck"):
        f["is_deck"] = True
    return f


def section_case_label(db):
    """검토화면 이름. 상부경사는 보가 있어도 지금처럼 '상부경사' 로 둔다."""
    c = section_case(db)
    if c == "upslope_beam":
        return u"상부경사"
    return SECTION_CASE_NAME[c]


def wall_tie_unsupported_notice(db, dan_idx=None):
    # MGT/도면이 벽연결재를 아직 못 넣는 모드에서 켜져 있으면 알린다.
    if not wall_tie_conf(db):
        return False
    _m = {"sb": u"계단실+보", "stair": u"계단실",
          "slope": u"하부경사", "slope_beam": u"하부경사", "slope_deck": u"하부경사",
          "upslope": u"상부경사", "upslope_beam": u"상부경사"}.get(section_case(db))
    if _m is None:
        return False
    _n = u"{0}번".format(dan_idx) if dan_idx else u"?번"
    print(u"  [벽연결재] {0} 단면은 {1} 모드라 벽연결재를 넣지 않았습니다 (아직 미지원).".format(_n, _m))
    try:
        messagebox.showwarning(
            u"벽연결재 미지원 모드",
            u"{0} 단면은 {1} 모드입니다.\n\n"
            u"벽연결재는 지금 일반 슬래브 / 보+슬래브 / 데크 에서만\n"
            u"MGT 와 도면에 들어갑니다. 이 단면은 벽연결재 없이 진행합니다.".format(_n, _m))
    except Exception:
        pass
    return True


def wall_tie_offset(face, dist=WALL_TIE_DIST):
    """면 -> 벽쪽 (dx, dy) 오프셋(mm)."""
    d = float(dist)
    return {"L": (-d, 0.0), "R": (d, 0.0),
            "F": (0.0, -d), "B": (0.0, d)}.get(face, (0.0, 0.0))


def wall_tie_conf(db):
    """
    db(단면 입력) 에서 벽연결재 설정을 꺼낸다. 꺼져 있으면 None.
    반환: {"faces":dict, "dist":float, "z_multi":bool}
    """
    if not db or not db.get("wt_on"):
        return None
    faces = db.get("wt_faces") or {}
    if not any(faces.get(f) for f in WALL_TIE_FACES):
        return None
    try:
        dist = float(str(db.get("wt_dist") or WALL_TIE_DIST).strip()
                     or WALL_TIE_DIST)
    except Exception:
        dist = WALL_TIE_DIST
    if dist <= 0:
        dist = WALL_TIE_DIST
    return {"faces": dict((f, bool(faces.get(f))) for f in WALL_TIE_FACES),
            "dist": dist,
            "z_multi": bool(db.get("wt_zmulti"))}


def wall_tie_active(db):
    # MGT/도면에 벽연결재가 실제로 들어가는 단면인가 (엑셀도 이걸 따른다).
    # 계단실 / 하부경사 / 상부경사 / 계단실+보 는 아직 미지원.
    if not wall_tie_conf(db):
        return False
    return section_case(db) in ("slab", "beam", "deck")


def wall_tie_vbs_lines(dongbari_data, n_used, max_sections=8):
    # run_vba 의 VBS 에 넣을 줄. ws = 이 시트, wb = 통합문서, vCell 재사용.
    # VBScript 는 On Error Resume Next 상태라 If 조건에서 오류가 나면
    # Then 안으로 들어가 버린다 -> 값을 먼저 변수에 받아 두고 비교한다.
    out = []
    data = list(dongbari_data or [])
    for n in range(1, max_sections + 1):
        cell = WALL_TIE_CELLS.get(n)
        if not cell:
            continue
        sam = u"\uc0bc{0}".format(n)
        mac = u"\ubcbd\uc5f0\uacb0\uc7ac_{0}".format(n)
        on = (n <= n_used and n - 1 < len(data) and wall_tie_active(data[n - 1]))
        out.append(u"' -- 벽연결재 {0}번 ({1}) --".format(n, u"켬" if on else u"끔"))
        out.append(u'Err.Clear')
        if n > n_used:
            out.append(u'ws.Range("{0}").Value = False'.format(cell))
            out.append(u'Err.Clear')
            continue
        if on:
            out.append(u'vCell = 0')
            out.append(u'vCell = wb.Sheets("{0}").Visible'.format(sam))
            out.append(u'Err.Clear')
            out.append(u'If vCell = -1 Then')
            out.append(u'  ws.Activate')
            out.append(u'  ws.Range("{0}").Value = True'.format(cell))
            out.append(u'  objExcel.Run "{0}"'.format(mac))
            out.append(u'  If Err.Number <> 0 Then')
            out.append(u'    WScript.StdOut.WriteLine "WT_ERR:{0}:" & Err.Description'.format(n))
            out.append(u'    Err.Clear')
            out.append(u'  Else')
            out.append(u'    WScript.StdOut.WriteLine "WT_ON:{0}"'.format(n))
            out.append(u'  End If')
            out.append(u'Else')
            out.append(u'  WScript.StdOut.WriteLine "WT_SKIP:{0}"'.format(n))
            out.append(u'End If')
        else:
            out.append(u'vCell = Empty')
            out.append(u'vCell = ws.Range("{0}").Value'.format(cell))
            out.append(u'Err.Clear')
            out.append(u'If VarType(vCell) = 11 Then')
            out.append(u'  If vCell Then')
            out.append(u'    vCell = 0')
            out.append(u'    vCell = wb.Sheets("{0}").Visible'.format(sam))
            out.append(u'    Err.Clear')
            out.append(u'    ws.Range("{0}").Value = False'.format(cell))
            out.append(u'    If vCell = -1 Then')
            out.append(u'      ws.Activate')
            out.append(u'      objExcel.Run "{0}"'.format(mac))
            out.append(u'      If Err.Number <> 0 Then')
            out.append(u'        WScript.StdOut.WriteLine "WT_ERR:{0}:" & Err.Description'.format(n))
            out.append(u'        Err.Clear')
            out.append(u'      Else')
            out.append(u'        WScript.StdOut.WriteLine "WT_OFF:{0}"'.format(n))
            out.append(u'      End If')
            out.append(u'    End If')
            out.append(u'  End If')
            out.append(u'End If')
        out.append(u'Err.Clear')
    return out


def wall_tie_vbs_report(stdout_text):
    # VBS 표준출력에서 벽연결재 결과를 모은다.
    rep = {"on": [], "off": [], "skip": [], "err": []}
    for ln in (stdout_text or u"").splitlines():
        ln = ln.strip()
        for key, tag in (("on", "WT_ON:"), ("off", "WT_OFF:"),
                         ("skip", "WT_SKIP:"), ("err", "WT_ERR:")):
            if ln.startswith(tag):
                rep[key].append(ln[len(tag):])
    return rep


def show_wall_tie_dialog(parent, idx, box, has_beam_var=None):
    """탭3 [벽연결] 버튼이 여는 작은 창."""
    win = tk.Toplevel(parent)
    win.title(u"벽연결재  —  단면 {0}".format(idx + 1))
    win.configure(bg=DK_BG)
    try:
        win.transient(parent)
    except Exception:
        pass

    on_v = tk.BooleanVar(value=bool(box.get("on")))
    fv = {}
    _f0 = box.get("faces") or {}
    for f in WALL_TIE_FACES:
        fv[f] = tk.BooleanVar(value=bool(_f0.get(f)))
    dist_v = tk.StringVar(value=str(box.get("dist") or int(WALL_TIE_DIST)))
    # 기본값: 보가 없으면 Z 다단 켜짐 (슬래브만 있는 경우)
    _zd = box.get("zmulti")
    if _zd is None:
        try:
            _zd = not bool(has_beam_var.get())
        except Exception:
            _zd = False
    zm_v = tk.BooleanVar(value=bool(_zd))

    # 체크박스는 글씨를 못 받는다 — dark_check(parent, variable, command=None).
    # 이 프로그램은 체크박스 옆에 dark_label 을 따로 두는 방식이다
    # (탭1 데크, 탭3 보유무/계단실/하부경사 전부 동일).
    top = tk.Frame(win, bg=DK_BG); top.pack(fill="x", padx=12, pady=(12, 4))
    dark_check(top, variable=on_v).pack(side="left")
    dark_label(top, text=u"이 단면에 벽연결재 사용",
               anchor="w").pack(side="left", padx=(2, 0))

    mid = tk.Frame(win, bg=DK_BG); mid.pack(fill="x", padx=12, pady=6)
    dark_label(mid, text=u"설치 면", anchor="w").grid(
        row=0, column=0, columnspan=4, sticky="w", padx=3, pady=2)
    for n, f in enumerate(WALL_TIE_FACES):
        _r = 1 + n // 2
        _c = (n % 2) * 2
        dark_check(mid, variable=fv[f]).grid(
            row=_r, column=_c, sticky="e", padx=(3, 0), pady=2)
        dark_label(mid, text=WALL_TIE_FACE_NAME[f], anchor="w", width=12).grid(
            row=_r, column=_c + 1, sticky="w", padx=(0, 10), pady=2)

    bot = tk.Frame(win, bg=DK_BG); bot.pack(fill="x", padx=12, pady=6)
    dark_label(bot, text=u"벽까지 거리(mm)", anchor="e", width=16).grid(
        row=0, column=0, sticky="e", padx=3, pady=2)
    dark_entry(bot, textvariable=dist_v, width=10).grid(
        row=0, column=1, sticky="w", padx=3, pady=2)
    dark_check(bot, variable=zm_v).grid(
        row=1, column=0, sticky="e", padx=3, pady=2)
    dark_label(bot, text=u"Z 다단 (최상단부터 하나 걸러)",
               anchor="w").grid(row=1, column=1, sticky="w", padx=3, pady=2)

    note = dark_label(
        win,
        text=(u"· 시작점은 최외곽 기둥의 수직재 최상단(받침철물 하부)\n"
              u"· 면을 따라 하나 걸러 하나로 배치\n"
              u"· 보가 있으면 보통 최상단 한 줄, 슬래브만이면 Z 다단\n"
              u"· 끝단은 Dx·Dy 만 구속, 릴리즈·하중 없음"),
        anchor="w")
    note.pack(fill="x", padx=12, pady=(2, 6))

    def _save():
        box["on"] = bool(on_v.get())
        box["faces"] = dict((f, bool(fv[f].get())) for f in WALL_TIE_FACES)
        box["dist"] = dist_v.get().strip()
        box["zmulti"] = bool(zm_v.get())
        if box["on"] and not any(box["faces"].values()):
            messagebox.showwarning(u"면 미선택",
                                   u"설치 면을 하나 이상 고르세요.", parent=win)
            return
        _c = wall_tie_conf({"wt_on": box["on"], "wt_faces": box["faces"],
                            "wt_dist": box["dist"], "wt_zmulti": box["zmulti"]})
        messagebox.showinfo(
            u"저장",
            u"단면 {0} 벽연결재\n\n{1}".format(
                idx + 1,
                u"꺼짐" if _c is None else
                u"{0}\n거리 {1:.0f}mm\nZ 다단 {2}".format(
                    u", ".join(WALL_TIE_FACE_NAME[f] for f in WALL_TIE_FACES
                               if _c["faces"].get(f)),
                    _c["dist"], u"켜짐" if _c["z_multi"] else u"꺼짐")),
            parent=win)
        win.destroy()

    fr = tk.Frame(win, bg=DK_BG); fr.pack(fill="x", padx=12, pady=(0, 12))
    dark_button(fr, text=u"저장", command=_save, width=10,
                color=DK_GREEN).pack(side="left", padx=3)
    dark_button(fr, text=u"닫기", command=win.destroy, width=10,
                color=DK_RED).pack(side="right", padx=3)
    return win

def draw_dims_plan(ms,ox,oy,gap,coords,spacings,direction,length,ys,gap_off=None):
    DIM_OFF = 600; DIM_GAP = 300
    G_OFF = gap_off if gap_off is not None else DIM_GAP
    if direction=="x":
        dim_y=oy+ys+DIM_OFF; add_dim(ms,ox,dim_y,ox+gap,dim_y,ox+gap/2.0,dim_y+G_OFF,"<>")
        pos=gap; idx=0
        while idx<len(spacings):
            sp=spacings[idx]; cnt=1
            while idx+cnt<len(spacings) and spacings[idx+cnt]==sp: cnt+=1
            total=cnt*sp; add_dim(ms,ox+pos,dim_y,ox+pos+total,dim_y,ox+pos+total/2.0,dim_y+DIM_OFF,format_dim_group(cnt,sp))
            pos+=total; idx+=cnt
        add_dim(ms,ox+pos,dim_y,ox+length,dim_y,ox+pos+gap/2.0,dim_y+G_OFF,"<>")
    else:
        dim_x=ox-DIM_OFF; add_dim(ms,dim_x,oy,dim_x,oy+gap,dim_x-G_OFF,oy+gap/2.0,"<>")
        pos=gap; idx=0
        while idx<len(spacings):
            sp=spacings[idx]; cnt=1
            while idx+cnt<len(spacings) and spacings[idx+cnt]==sp: cnt+=1
            total=cnt*sp; add_dim(ms,dim_x,oy+pos,dim_x,oy+pos+total,dim_x-DIM_OFF,oy+pos+total/2.0,format_dim_group(cnt,sp))
            pos+=total; idx+=cnt
        add_dim(ms,dim_x,oy+pos,dim_x,oy+length,dim_x-G_OFF,oy+pos+gap/2.0,"<>")

def section_dims_col(levels, coords, sec, offset=0.0):
    # 단면 수직 치수에 쓸 '그 단면에서 가장 높은 수직재' 구성.
    # 기준바닥(0)에 서 있으면 None -> 예전 치수 그대로.
    # 반환: {"fr": 바닥, "jack", "lower": 하부재, "n": P17 개수, "x"}
    if not levels or not coords or abs(float(offset or 0.0)) > 1e-6:
        return None
    xs = [float(c) for c in coords if float(c) in levels]
    if not xs:
        return None
    xm = min(xs, key=lambda x: (float(levels[x]), x))
    fr = float(levels[xm])
    if fr < 0.5:
        return None
    bt = float(sec["jack"]) + int(sec["n_p17"]) * 1725.0
    jl, ul, nl, err = solve_stair_jack_composition(bt - fr)
    return {"fr": fr, "jack": float(jl), "lower": float(ul), "n": int(nl), "x": xm}


def draw_dims_section(ms,ox,oy,gap,coords,spacings,length,height,slab_t,sec,gap_off=None,beam_gap=0,col=None):
    DIM_OFF = 600; DIM_GAP = 300
    G_OFF = gap_off if gap_off is not None else DIM_GAP
    jack=sec["jack"]; n_p17=sec["n_p17"]; upper=sec["upper"]; top=sec["top"]
    # X방향 수평재 간격
    dim_y=oy+height+DIM_OFF
    add_dim(ms,ox,dim_y,ox+gap,dim_y,ox+gap/2.0,dim_y+G_OFF,"<>")
    pos=gap; idx=0
    while idx<len(spacings):
        sp=spacings[idx]; cnt=1
        while idx+cnt<len(spacings) and spacings[idx+cnt]==sp: cnt+=1
        total=cnt*sp
        # beam_gap 구간은 치수보조선 300, 나머지 600
        sp_off = DIM_GAP if (beam_gap and int(sp)==int(beam_gap)) else DIM_OFF
        add_dim(ms,ox+pos,dim_y,ox+pos+total,dim_y,ox+pos+total/2.0,dim_y+sp_off,format_dim_group(cnt,sp))
        pos+=total; idx+=cnt
    add_dim(ms,ox+pos,dim_y,ox+length,dim_y,ox+pos+gap/2.0,dim_y+G_OFF,"<>")
    # Y방향 수직재 구간
    dim_x=ox-DIM_OFF
    if col is not None:
        # 이 단면에서 가장 높은 수직재 구성 (계단: 기준 동바리가 없는 단면)
        # 바닥 -> 잭 -> 하부재 -> n @ 1725 끝이 기준높이와 같은 자리라
        # 아래 상부재 / 유헤드 / 슬래브 치수는 그대로 이어진다.
        _y=oy
        _fr=float(col.get("fr",0.0))
        if _fr>0.5:
            add_dim(ms,dim_x,_y,dim_x,_y+_fr,dim_x-DIM_OFF,_y+_fr/2.0,"<>")
            _y+=_fr
        _jl=float(col["jack"])
        add_dim(ms,dim_x,_y,dim_x,_y+_jl,dim_x-DIM_OFF,_y+_jl/2.0,"<>")
        _y+=_jl
        _ul=float(col.get("lower",0.0))
        if _ul>0.5:
            # 잭 / 하부재가 짧으면 글자가 겹치므로 하부재는 안쪽 치수선(유헤드 자리)에
            _ul_off = DIM_GAP if (_jl < 600 or _ul < 600) else DIM_OFF
            add_dim(ms,dim_x,_y,dim_x,_y+_ul,dim_x-_ul_off,_y+_ul/2.0,"<>")
            _y+=_ul
        _nl=int(col.get("n",0))
        if _nl>0:
            text="<>" if _nl==1 else "{0} @ 1,725 = <>".format(_nl)
            add_dim(ms,dim_x,_y,dim_x,_y+_nl*1725,dim_x-DIM_OFF,_y+_nl*1725/2.0,text)
    else:
        add_dim(ms,dim_x,oy,dim_x,oy+jack,dim_x-DIM_OFF,(oy+oy+jack)/2.0,"<>")
        y1=oy+jack; y2=oy+jack+n_p17*1725
        text="<>" if n_p17==1 else "{0} @ 1,725 = <>".format(n_p17)
        add_dim(ms,dim_x,y1,dim_x,y2,dim_x-DIM_OFF,(y1+y2)/2.0,text)
    if upper>0:
        y1=oy+jack+n_p17*1725; y2=y1+upper
        add_dim(ms,dim_x,y1,dim_x,y2,dim_x-DIM_OFF,(y1+y2)/2.0,"<>")
    top_y=oy+jack+n_p17*1725+upper
    add_dim(ms,dim_x,top_y,dim_x,top_y+top,dim_x-DIM_GAP,top_y+top/2.0,"<>")
    add_dim(ms,dim_x,oy+height-slab_t,dim_x,oy+height,dim_x-DIM_OFF,oy+height-slab_t/2.0,"<>")
    add_dim(ms,ox-1200,oy,ox-1200,oy+height,ox-1200-DIM_OFF,oy+height/2.0,"<>")  # 층고선: ox-1200

def y_brace_rev(bb_spacings):
    """
    Y방향(B-B) 가새의 %4 세는 방향.

    스팬이 2개뿐이면 가새가 한 곳에만 들어가므로, 더 긴 수평재가 side_idx 0 이
    되도록 뒤에서부터 센다. 짧은 쪽에 가새가 들어가거나(305/609가 앞에 오면)
    아예 하나도 안 들어가던 문제를 막는다.
    스팬 3개 이상은 가새를 최대한 많이 넣어야 하므로 정방향 그대로.

    평면도(gs_u/gs_d)와 B-B 단면이 같은 스팬을 고르도록 양쪽에서 함께 쓴다.
    """
    sp = list(bb_spacings or [])
    return len(sp) == 2 and sp[0] != sp[1] and sp[1] > sp[0]


def mgt_y_brace_class(spacings, n=None):
    # MGT 의 Y방향 가새 자리를 도면(평면 gs_u/gs_d, B-B 단면)과 똑같이 고른다.
    #   - 가새재 없는 간격(305 등)은 건너뛰되 순번은 센다
    #   - y_brace_rev: 스팬 2개 + 길이 다르면 뒤에서부터 센다 (긴 쪽 = 0번)
    # 반환: 스팬마다 0 / 2 (%4 순번, 가새 방향 구분용) 또는 None (가새 없음)
    sp = [int(round(float(s))) for s in (spacings or [])]
    if n is not None:
        sp = (sp + [0] * n)[:n]
    rev = y_brace_rev(sp)
    k = len(sp)
    out = []
    for i, s in enumerate(sp):
        if s not in BRACE_H:
            out.append(None); continue
        c = ((k - 1 - i) if rev else i) % 4
        out.append(c if c in (0, 2) else None)
    return out


def draw_plan(ms,ox,oy,aa_gap,aa_coords,aa_spacings,bb_gap,bb_coords,bb_spacings,ls,ys,
              brace_from_right=False):
    ox,oy=float(ox),float(oy)
    for x in aa_coords:
        for y in bb_coords: insert_block(ms,"_v",ox+x,oy+y)
    for y in bb_coords:
        pos=aa_gap
        for sp in aa_spacings: insert_block(ms,get_h_block_name_plan(sp,"x"),ox+pos,oy+y); pos+=sp
    for x in aa_coords:
        pos=bb_gap
        for sp in bb_spacings: insert_block(ms,get_h_block_name_plan(sp,"v"),ox+x,oy+pos); pos+=sp
    # X방향 가새: 계단실은 동바리가 가장 높은 쪽(바닥 최저) 끝 스팬부터 %4 를
    # 세고 그 스팬을 gs_r 로 시작한다. A-A 단면과 동일한 기준.
    _n_sp = len(aa_spacings)
    for y in bb_coords:
        pos=aa_gap
        for _i,sp in enumerate(aa_spacings):
            mid_x=pos+sp/2.0
            side_idx = (_n_sp-1-_i) if brace_from_right else _i
            # 가새재가 없는 간격(305 등)에는 넣지 않는다. 단면과 같은 기준이며,
            # side_idx 는 그대로 세므로 %4 패턴은 흔들리지 않는다.
            if sp in BRACE_H:
                if brace_from_right:
                    if side_idx%4==0: insert_block(ms,"gs_r",ox+mid_x,oy+y)
                    elif side_idx%4==2: insert_block(ms,"gs_l",ox+mid_x,oy+y)
                else:
                    if side_idx%4==0: insert_block(ms,"gs_l",ox+mid_x,oy+y)
                    elif side_idx%4==2: insert_block(ms,"gs_r",ox+mid_x,oy+y)
            pos+=sp
    # Y방향 가새는 B-B 단면과 같은 스팬을 골라야 한다(y_brace_rev 참조)
    _y_rev=y_brace_rev(bb_spacings); _n_by=len(bb_spacings)
    for x in aa_coords:
        pos=bb_gap
        for _i,sp in enumerate(bb_spacings):
            mid_y=pos+sp/2.0
            side_idx=(_n_by-1-_i) if _y_rev else _i
            if sp in BRACE_H:      # 가새재가 없는 간격(305 등) 제외
                if side_idx%4==0: insert_block(ms,"gs_u",ox+x,oy+mid_y)
                elif side_idx%4==2: insert_block(ms,"gs_d",ox+x,oy+mid_y)
            pos+=sp
    draw_rect(ms,ox,oy,ox+float(ls),oy+float(ys))

def draw_plan_deck(ms,plan_ox,oy,deck_coords,deck_spacings,brace_map,bb_gap,bb_coords,bb_spacings,ls,rs,beam_w,ys):
    """데크 전용 평면도: 슬래브 지지 없이 보+양옆 1219 확장 수직재만 배치.
    가새는 A-A 단면과 동일한 brace_map(양끝 L/R 고정, 가운데 609구간 %4패턴)을 따른다."""
    for x in deck_coords:
        for y in bb_coords: insert_block(ms,"_v",plan_ox+x,oy+y)
    for y in bb_coords:
        pos=deck_coords[0]
        for sp in deck_spacings:
            insert_block(ms,get_h_block_name_plan(sp,"x"),plan_ox+pos,oy+y); pos+=sp
    for x in deck_coords:
        pos=bb_gap
        for sp in bb_spacings:
            insert_block(ms,get_h_block_name_plan(sp,"v"),plan_ox+x,oy+pos); pos+=sp
    for y in bb_coords:
        pos=deck_coords[0]
        for i,sp in enumerate(deck_spacings):
            side=brace_map[i] if i<len(brace_map) else None
            if side=="l": insert_block(ms,"gs_l",plan_ox+pos+sp/2.0,oy+y)
            elif side=="r": insert_block(ms,"gs_r",plan_ox+pos+sp/2.0,oy+y)
            pos+=sp
    # Y방향 가새는 B-B 단면과 같은 스팬을 골라야 한다(y_brace_rev 참조)
    _y_rev=y_brace_rev(bb_spacings); _n_by=len(bb_spacings)
    for x in deck_coords:
        pos=bb_gap
        for _i,sp in enumerate(bb_spacings):
            mid_y=pos+sp/2.0
            side_idx=(_n_by-1-_i) if _y_rev else _i
            if sp in BRACE_H:      # 가새재가 없는 간격(305 등) 제외
                if side_idx%4==0: insert_block(ms,"gs_u",plan_ox+x,oy+mid_y)
                elif side_idx%4==2: insert_block(ms,"gs_d",plan_ox+x,oy+mid_y)
            pos+=sp
    left_end=plan_ox-(beam_w/2.0+ls); right_end=plan_ox+(beam_w/2.0+rs)
    draw_rect(ms,left_end,oy,right_end,oy+float(ys))

def draw_plan_beam(ms,plan_ox,oy,aa_coords,aa_spacings,bb_gap,bb_coords,bb_spacings,ls,rs,beam_w,ys,left_sp,right_sp,left_gap,right_gap,beam_gap,sec_beam=None,beam_half=304.5,beam_gap_r=None):
    half=beam_half
    beam_gap_l=float(beam_gap)
    beam_gap_r=float(beam_gap_r) if beam_gap_r is not None else beam_gap_l
    for x in aa_coords:
        for y in bb_coords: insert_block(ms,"_v",plan_ox+x,oy+y)
    first_left=-(half+beam_gap_l); first_right=+(half+beam_gap_r)
    _STANDARD=[305,609,914,1219]
    def _plan_gap_block(_g,_upper_bm):
        _gi=int(_g)
        if _gi not in _STANDARD or _upper_bm>0:
            return "_H{0}_h".format(_gi)
        return get_h_block_name_plan(_gi,"x")
    for y in bb_coords:
        pos=aa_coords[0]
        for sp in left_sp: insert_block(ms,get_h_block_name_plan(sp,"x"),plan_ox+pos,oy+y); pos+=sp
        _upper_bm=sec_beam["upper"] if sec_beam else 0
        _block_h=_plan_gap_block(beam_gap_l,_upper_bm)
        _block_h_r=_plan_gap_block(beam_gap_r,_upper_bm)
        insert_block(ms,_block_h,plan_ox+first_left,oy+y)
        n_vert = get_beam_vert_count(beam_w)
        inner_verts = [-beam_half + k*609.0 for k in range(n_vert)]
        for bx in inner_verts: insert_block(ms,"_v",plan_ox+bx,oy+y)
        for k in range(n_vert-1):
            mid_x = -beam_half + k*609.0
            insert_block(ms,"_H06_h",plan_ox+mid_x,oy+y)
        insert_block(ms,_block_h_r,plan_ox+(first_right-beam_gap_r),oy+y)
        pos=first_right
        for sp in right_sp: insert_block(ms,get_h_block_name_plan(sp,"x"),plan_ox+pos,oy+y); pos+=sp
    for x in aa_coords:
        pos=bb_gap
        for sp in bb_spacings: insert_block(ms,get_h_block_name_plan(sp,"v"),plan_ox+x,oy+pos); pos+=sp
    n_vert = get_beam_vert_count(beam_w)
    beam_verts = [-beam_half + k*609.0 for k in range(n_vert)]
    for x in beam_verts:
        pos=bb_gap
        for sp in bb_spacings: insert_block(ms,get_h_block_name_plan(sp,"v"),plan_ox+x,oy+pos); pos+=sp
    for y in bb_coords:
        left_sp_rev=list(reversed(left_sp)); side_left=0; pos=first_left
        for sp in left_sp_rev:
            if sp in BRACE_H:
                mid_x=pos-sp/2.0
                if side_left%4==0: insert_block(ms,"gs_l",plan_ox+mid_x,oy+y)
                elif side_left%4==2: insert_block(ms,"gs_r",plan_ox+mid_x,oy+y)
            side_left+=1; pos-=sp
        insert_block(ms,"gs_l",plan_ox+(-beam_half+609/2.0),oy+y)
        side_right=0; pos=first_right
        for sp in right_sp:
            if sp in BRACE_H:
                mid_x=pos+sp/2.0
                if side_right%4==0: insert_block(ms,"gs_r",plan_ox+mid_x,oy+y)
                elif side_right%4==2: insert_block(ms,"gs_l",plan_ox+mid_x,oy+y)
            side_right+=1; pos+=sp
    # Y방향 가새는 B-B 단면과 같은 스팬을 골라야 한다(y_brace_rev 참조)
    _y_rev=y_brace_rev(bb_spacings); _n_by=len(bb_spacings)
    for x in aa_coords:
        pos=bb_gap
        for _i,sp in enumerate(bb_spacings):
            mid_y=pos+sp/2.0
            side_idx=(_n_by-1-_i) if _y_rev else _i
            if sp in BRACE_H:      # 가새재가 없는 간격(305 등) 제외
                if side_idx%4==0: insert_block(ms,"gs_u",plan_ox+x,oy+mid_y)
                elif side_idx%4==2: insert_block(ms,"gs_d",plan_ox+x,oy+mid_y)
            pos+=sp
    left_end=plan_ox-(beam_w/2.0+ls); right_end=plan_ox+(beam_w/2.0+rs)
    draw_rect(ms,left_end,oy,right_end,oy+float(ys))

def draw_section(ms,ox,oy,sec,h_coords,h_spacings,label="",brace_start="l",is_beam=False,force_uha=False,brace_all=False,brace_map=None,no_cap_coords=None,narrow_exception=False):
    ox,oy=float(ox),float(oy)
    jack=sec["jack"]; n_p17=sec["n_p17"]; upper=sec["upper"]; top=sec["top"]
    upper_name={1507:"p_15",1291:"p_12",1079:"p_10",863:"p_08",648:"p_06",432:"p_04",216:"p_02"}
    # 데크 모드: B-B가 보 하부를 받치는 Y방향이 되므로 _uhb 대신 _uha 강제
    uhead="_uha" if force_uha else ("_uhb" if (label=="B-B" or is_beam) else "_uha")
    no_cap_set = set(no_cap_coords) if no_cap_coords else set()
    for x in h_coords:
        col_x=ox+x; insert_block(ms,"_jb",col_x,oy); insert_block(ms,"p_02v",col_x,oy+jack)
        for i in range(n_p17): insert_block(ms,"p_17",col_x,oy+jack+i*1725)
        if upper>0: insert_block(ms,upper_name.get(upper,"p_17"),col_x,oy+jack+n_p17*1725)
        top_y=jack+n_p17*1725+upper
        # 데크 양옆 확장 수직재: 최상단 jjo/유헤드 생략 (형틀에 닿지 않는 보조 지지대)
        if x not in no_cap_set:
            insert_block(ms,"jjo",col_x,oy+top_y)
            insert_block(ms,uhead,col_x,oy+top_y+top)
    for i in range(n_p17+1):
        pos=h_coords[0]; cy=oy+jack+i*1725
        for sp in h_spacings: insert_block(ms,get_h_block_name_section(sp),ox+pos,cy); pos+=sp
    if upper>0:
        pos=h_coords[0]; cy=oy+jack+n_p17*1725+upper
        for sp in h_spacings: insert_block(ms,get_h_block_name_section(sp),ox+pos,cy); pos+=sp
    brace_offset=130.25
    def get_brace_side(side_idx,first_side):
        if brace_map is not None:
            return brace_map[side_idx] if side_idx < len(brace_map) else None
        if brace_all:
            # 데크 등: 모든 스팬에 가새, 스팬마다 좌우 교대
            if side_idx%2==0: return first_side
            return "r" if first_side=="l" else "l"
        if first_side=="l":
            if side_idx%4==0: return "l"
            if side_idx%4==2: return "r"
        else:
            if side_idx%4==0: return "r"
            if side_idx%4==2: return "l"
        return None
    n_spans=len(h_coords)-1
    # Y방향(B-B)에서 스팬이 2개뿐이면 %4 패턴상 side_idx 0 인 한 곳에만
    # 가새가 들어간다. 그 자리가 짧은 수평재면 가새가 짧은 쪽에 들어가고,
    # 그 부재가 가새 대상이 아니면(305, 또는 609 단독 혼용 예외) 아예 빠진다.
    # 그래서 더 긴 수평재가 side_idx 0 이 되도록 방향을 잡는다.
    # A-A(X방향)와 스팬 3개 이상은 기존 규칙 그대로.
    _rev_idx = (brace_start=="left")
    if (label=="B-B" and brace_map is None and not brace_all and n_spans==2
            and len(h_spacings)>=2 and h_spacings[0]!=h_spacings[1]):
        _rev_idx = (h_spacings[1] > h_spacings[0])
    def get_side_idx(x_idx):
        if brace_map is not None: return x_idx  # brace_map은 스팬 순서 그대로(x_idx) 매칭
        return (n_spans-1-x_idx) if _rev_idx else x_idx
    def get_first_side():
        if brace_start=="left": return "l"
        elif brace_start=="right": return "r"
        elif brace_start=="l": return "l"
        return "r"
    first_side=get_first_side()
    # 최대 수평재 크기 파악 (보 없는 슬래브에서 609가 "단 1개"만 다른 부재와
    # 섞여 좁은 폭을 채우는 경우에만 609 칸의 가새를 생략하고 더 넓은 부재
    # 쪽에만 가새를 넣는다. 보가 있는 섹션/데크/가새맵 지정 등은 narrow_exception=False로
    # 호출되어 이 예외가 적용되지 않고 항상 가새를 넣는다. 609가 2개 이상 반복
    # 배치된 경우(예: 609,609,914)는 좁은 폭 케이스가 아니라 일반 배치이므로
    # 마찬가지로 예외 없이 전부 가새를 넣는다.
    max_sp = max(h_spacings) if h_spacings else 0
    single_narrow_609 = (narrow_exception and h_spacings.count(609) == 1
                          and len(set(h_spacings)) > 1)
    def should_brace(h_sp):
        if h_sp not in BRACE_H: return False
        if brace_map is not None or brace_all: return True  # 데크 등: 혼합배치 예외 없이 명시된 대로 가새
        if single_narrow_609:
            return h_sp == max_sp
        return True
    for i in range(n_p17):
        v_base=oy+jack+i*1725
        for x_idx in range(n_spans):
            h_sp=h_spacings[x_idx] if x_idx<len(h_spacings) else h_spacings[-1]
            side_idx=get_side_idx(x_idx)
            if should_brace(h_sp):
                side=get_brace_side(side_idx,first_side)
                if side:
                    bname=get_brace_name(1725,h_sp,side)
                    if bname: insert_block(ms,bname,ox+h_coords[x_idx]+brace_offset,v_base)
    if upper in BRACE_V and upper>0:
        v_base=oy+jack+n_p17*1725
        for x_idx in range(n_spans):
            h_sp=h_spacings[x_idx] if x_idx<len(h_spacings) else h_spacings[-1]
            side_idx=get_side_idx(x_idx)
            if should_brace(h_sp):
                side=get_brace_side(side_idx,first_side)
                if side:
                    bname=get_brace_name(upper,h_sp,side)
                    if bname: insert_block(ms,bname,ox+h_coords[x_idx]+brace_offset,v_base)

# ============================================================
# 계단실 모드 함수들
# ============================================================

def find_valid_jacks(h_top, st, jack_min=190, jack_max=400, step=10):
    """주어진 층고/슬래브에서 단면 해(잭+P17+상부재+유헤드)가 존재하는
    잭값 목록을 반환. 유헤드가 280~400에 드는 조합이 하나라도 있으면 유효.
    [수정] 기본 10mm 단위. 10단위로 해가 하나도 없으면 1mm 단위로 재탐색한다."""
    for _st in (int(step), 1):
        valid = [j for j in range(int(jack_min), int(jack_max) + 1, _st)
                 if calc_section(h_top, st, jack_user=j) is not None]
        if valid:
            return valid
    return []


def calc_stair_section(h_top, st, jack_user=None):
    """가장 높은 구간 기준으로 공통 단면 계산.

    [수정] 사용자가 지정한 잭값으로 해가 없으면 예전에는 None을 반환해
    도면 생성 자체가 중단됐다(로그의 sec_high_none). 잭값에 따라 해가
    존재하지 않는 구간이 실제로 생기므로(예: real_h=5297 에서 277~367),
    해가 있는 잭 중 지정값에 가장 가까운 값으로 대체하고 로그에 남긴다."""
    sec = calc_section(h_top, st, jack_user=jack_user)
    if sec is not None:
        return sec

    if jack_user is None:
        return None

    valid = find_valid_jacks(h_top, st)
    if not valid:
        try:
            dlog("STAIR_JACK_NO_SOLUTION", h_top=h_top, st=st,
                 requested=jack_user, real_h=(h_top - st - 187))
        except Exception:
            pass
        return None

    best = min(valid, key=lambda j: (abs(j - int(jack_user)), j))
    sec = calc_section(h_top, st, jack_user=best)
    try:
        dlog("STAIR_JACK_FALLBACK", requested=jack_user, used=best,
             n_p17=sec["n_p17"], upper=sec["upper"], top=sec["top"],
             valid_min=min(valid), valid_max=max(valid), valid_count=len(valid))
        dlog("STAIR_JACK_CANDIDATES", jacks=valid)
    except Exception:
        pass
    print(u"[계단실] 잭 {0}mm로는 단면 해가 없어 {1}mm로 대체했습니다. "
          u"(유효 잭 범위: {2}~{3})".format(jack_user, best, min(valid), max(valid)))
    return sec

def calc_deck_section(h, beam_h, jack_user=None):
    """
    데크 단면 계산. 데크는 슬래브를 받치지 않고 보 하부만 받치므로
    보 단면(층고 - 보높이, 보받침 84) 하나로 잭을 정한다.

    잭을 지정했는데 그 값으로 해가 없으면 가장 가까운 유효 잭으로 대체한다
    (calc_stair_section 과 같은 방식).

    반환: (sec, used_jack, fallback)   해가 없으면 (None, None, False)
    """
    hb = float(h) - float(beam_h)
    if jack_user is not None:
        ju = int(jack_user)
        sec = calc_section(hb, 84, jack_user=ju)
        if sec is not None:
            return sec, ju, False
        valid = find_valid_jacks(hb, 84)
        if not valid:
            try:
                dlog("DECK_JACK_NO_SOLUTION", h=h, beam_h=beam_h, requested=ju)
            except Exception:
                pass
            return None, None, False
        best = min(valid, key=lambda j: (abs(j - ju), j))
        sec = calc_section(hb, 84, jack_user=best)
        try:
            dlog("DECK_JACK_FALLBACK", requested=ju, used=best,
                 valid_min=min(valid), valid_max=max(valid))
        except Exception:
            pass
        print(u"[데크] 잭 {0}mm 로는 보 단면 해가 없어 {1}mm 로 대체했습니다. "
              u"(유효 잭 {2}~{3})".format(ju, best, min(valid), max(valid)))
        return sec, best, True
    sec = calc_section(hb, 84)
    return sec, (sec["jack"] if sec else None), False


def calc_stair_floor_levels(stair_R, stair_N, stair_T, stair_dir, h_coords, h_spacings,
                            round_up_threshold=83.0):
    """
    각 수직재 X좌표 위치에서 바닥 레벨(mm) 반환 — 실제 계단 단(段) 형상 기준.

    계단 슬래브는 step function: x좌표가 어느 단(段) 구간에 속하는지에 따라
    바닥 높이가 계단식으로 증가함 (선형 경사가 아님).

    단 경계 기준점: 계단참(첫 단) 폭의 "중앙"이 0 기준점이 됨.
    예) stair_T=280이면 x=140 지점에서 첫 단 경계가 시작 (x=0~140은 0단,
        x=140~140+280=420은 1단, ...). 즉 전체적으로 stair_T/2만큼 오프셋되어
        계산된다 — 동바리 수직재 격자가 계단참 폭 중앙에 맞춰 시작하기 때문.

    수직재 X좌표 "그 지점" 의 정확한 계단 바닥 레벨을 그대로 채택한다(방식 A).
    구간을 넓혀 가장 높은 단을 고르는 보정은 하지 않음 — 수직재 간격이 계단
    단너비보다 넓을 때 인접 수직재끼리 값이 뭉개지는 문제를 피하기 위함.

    round_up_threshold: 현재 단의 끝(다음 단 경계)까지 남은 여유가 이 값(mm)
        이하이면 한 단 위(더 높은 쪽)로 올려서 계산한다. 수직재가 계단참 끝
        바로 앞에 거의 걸쳐 있을 때, 애매하게 낮은 단에 남기지 않고 위 계단참
        레벨로 처리하기 위함.

    h_coords: 수직재 절대 X좌표 리스트 (0부터 시작, 오름차순)
    h_spacings: 수직재 사이 간격 리스트 (len = len(h_coords)-1)
    stair_dir: "LR" → x=0 쪽이 낮고 x=ls 쪽이 높음 (계단이 오른쪽으로 올라감)
               "RL" → x=0 쪽이 높고 x=ls 쪽이 낮음
    반환: {x_coord(float): floor_level(mm)} dict
    """
    stair_R = float(stair_R); stair_T = float(stair_T)
    h_coords = [float(x) for x in h_coords]
    offset = stair_T / 2.0  # 계단참 폭 중앙 기준점

    def floor_level_at(xf):
        """x좌표 한 점에서의 계단 바닥 레벨 (step function, 중앙 오프셋 + 임계값 적용)"""
        if stair_dir == "LR":
            pos_in_run = xf + offset
        else:
            ls_total = h_coords[-1] if h_coords else 0
            pos_in_run = (ls_total - xf) + offset

        # epsilon 보정: pos_in_run이 단 경계에 정확히(또는 floating point 오차 범위에서)
        # 닿는 경우, 그 경계는 "다음 단의 시작"이 아니라 "현재 단의 끝"으로 처리한다.
        # (예: 계단참 폭의 중앙=offset 지점이 정확히 stair_T와 일치하면 0단 끝으로 봄)
        EPS = 1e-6
        step_idx = int((pos_in_run - EPS) // stair_T)
        remainder = pos_in_run - step_idx * stair_T          # 현재 단 안에서 지난 거리
        remaining_in_step = stair_T - remainder               # 다음 경계까지 남은 거리
        bumped = False
        if 0 < remaining_in_step <= round_up_threshold:
            step_idx += 1  # 다음 단 경계가 임계값 이내로 가까우면 한 단 올림
            bumped = True

        step_idx_raw = step_idx
        step_idx = max(0, min(step_idx, stair_N))
        return (step_idx * stair_R, pos_in_run, step_idx_raw, step_idx,
                remainder, remaining_in_step, bumped)

    floor_levels = {}
    _detail_rows = []
    for xf in h_coords:
        _lvl, _pos, _raw, _cl, _rem, _remstep, _bump = floor_level_at(xf)
        floor_levels[xf] = _lvl
        _detail_rows.append([xf, _pos, _raw, _cl, _rem, _remstep,
                             "Y" if _bump else "N", _lvl])

    dlog("FLOOR_LEVELS_INPUT", stair_R=stair_R, stair_T=stair_T, stair_N=stair_N,
         stair_dir=stair_dir, offset=offset, threshold=round_up_threshold,
         h_coords=h_coords, h_spacings=list(h_spacings) if h_spacings else [])
    dlog_table("FLOOR_LEVELS_DETAIL",
               ["x", "pos_in_run", "step_raw", "step_clamped",
                "remainder", "remain_in_step", "bumped", "level_before_norm"],
               _detail_rows)

    # 재정규화: 최솟값(가장 높은 구간, 즉 사용자가 입력한 h가 대응되는 위치)을 0으로 맞춤.
    # 격자 좌표와 계단 단 경계가 우연히 어긋나면 모든 위치가 1단 이상 올라간 채로
    # 계산될 수 있으므로, 최솟값을 빼서 "가장 높은 구간 = 0" 기준을 항상 보장한다.
    if floor_levels:
        min_level = min(floor_levels.values())
        if min_level != 0:
            floor_levels = {x: v - min_level for x, v in floor_levels.items()}
        dlog("FLOOR_LEVELS_NORMALIZE", min_level=min_level,
             n_steps_shifted=(min_level / stair_R if stair_R else 0))

    dlog_table("FLOOR_LEVELS_RESULT", ["x", "level_final", "step_no"],
               [[x, floor_levels[x], (floor_levels[x] / stair_R if stair_R else 0)]
                for x in sorted(floor_levels.keys())])
    return floor_levels

def draw_stair_outline(ms, ox, oy, ls, stair_R, stair_N, stair_T, stair_dir, h):
    """
    계단 슬래브 윤곽 폴리라인 (단면도용).
    계단이 올라가는 방향으로 계단 형상을 그림.
    첫 칸(x=0~stair_T, 계단참)은 평평하게(바닥 oy) 유지되고, 그 다음 칸부터
    한 단씩(stair_R만큼) 올라간다 — "먼저 수평 이동, 그 다음 오름" 순서.

    A-A/B-B는 왕복 계단실에서 서로 다른 Y위치(폭방향)를 자른 단면으로, 각각
    자기 자신의 플라이트 하나만 보여준다(A-A=좌→우 플라이트, B-B=우→좌 리턴
    플라이트) — 한 박스 안에 두 플라이트를 겹쳐 그리지 않는다. 호출부에서
    oy/h에 이미 실측 오프셋(stair_aa_offset/stair_bb_offset)을 반영해 넘겨주면
    그 위치에 맞춰 그려진다.

    h: 전체 층고 (외곽 직사각형 높이)
    """
    ox = float(ox); oy = float(oy)
    ls = float(ls); h = float(h)
    stair_R = float(stair_R); stair_T = float(stair_T)

    # 외곽 직사각형
    draw_rect(ms, ox, oy, ox + ls, oy + h)

    # 계단 형상 폴리라인
    # stair_dir="LR": 왼쪽 낮음, 오른쪽 높음 (계단이 왼→오로 올라감)
    pts = []
    if stair_dir == "LR":
        cx = ox; cy = oy  # 시작: 좌하단
        pts.append((cx, cy))
        for i in range(stair_N):
            cx += stair_T
            pts.append((cx, cy))         # 평평하게 이동 (계단참/디딤판)
            pts.append((cx, cy + stair_R))  # 그 다음 한 단 오름
            cy += stair_R
        pts.append((ox + ls, cy))
    else:
        cx = ox + ls; cy = oy
        pts.append((cx, cy))
        for i in range(stair_N):
            cx -= stair_T
            pts.append((cx, cy))
            pts.append((cx, cy + stair_R))
            cy += stair_R
        pts.append((ox, cy))

    for i in range(len(pts) - 1):
        draw_line(ms, pts[i][0], pts[i][1], pts[i+1][0], pts[i+1][1])

def solve_stair_jack_composition(remaining, jack_min=190, jack_max=400):
    """
    계단실 수직재 하단 구성 분해: remaining = jack + upper_local(0 또는 UPPER_PARTS) + n*1725
    - 상부 U헤드(sec["upper"])와 유헤드(sec["top"])는 전 구간 공통/고정이며 이 함수의
      입력 remaining에는 포함되지 않음(이미 빼고 들어옴).
    - n_p17 최대화 우선, jack이 [jack_min, jack_max]에 정확히 드는 해를 우선 채택
    - 정확한 해가 없으면 가장 가까운 해로 근사(오차 허용)
    반환: (jack_local, upper_local, n_local, error)  error=0이면 정확히 맞음
    """
    if remaining < 0:
        remaining = 0
    n_max = int(remaining // 1725) + 1
    exact = []
    fallback = []
    for n in range(0, n_max + 1):
        for up in [0] + UPPER_PARTS:
            jack_local = remaining - n * 1725 - up
            if jack_local < 0:
                continue
            if jack_min <= jack_local <= jack_max:
                exact.append((jack_local, up, n, 0.0))
            else:
                err = max(jack_min - jack_local, jack_local - jack_max, 0)
                fallback.append((jack_local, up, n, err))
    if exact:
        exact.sort(key=lambda c: (-c[2], abs(c[0] - (jack_min + jack_max) / 2.0)))
        return exact[0]
    if fallback:
        fallback.sort(key=lambda c: (c[3], -c[2]))
        return fallback[0]
    return (remaining, 0, 0, abs(remaining))  # 최후 보정(이론상 거의 발생 안 함)

# ============================================================
# 계단실 + 상부 보 — 전용 코어 (기존 계단실 경로와 분리)
# ============================================================
# 기존 split_stair_top_lines / build_stair_profile 은 "보가 없는 계단실"
# 전용이다. 보가 끼면 다음 두 가지가 깨진다.
#
#   1) 보가 슬래브 하단선을 둘로 쪼개서 전폭선 판정에 걸리지 않는다
#        슬래브 하단 7680 -> 0~3400 + 3900~7300, 각 3400 < 7300*0.75
#      -> slab_bot 을 못 찾고 슬래브 두께를 못 읽는다
#   2) 그 조각들과 보 하단선이 바닥 프로파일로 섞여 들어간다
#      -> profile_level_at 이 바닥 대신 7680/7230 을 돌려준다
#
# 그래서 아래 전용 함수를 따로 둔다. 기존 함수는 그대로 둔다
# (보 없는 계단실 회귀 위험 0).

STAIR_BEAM_TOL = 1e-3


def stair_beam_split_slab(line_pairs, ratio=0.75, st_min=30.0, st_max=600.0,
                          tol=STAIR_BEAM_TOL):
    """
    상부 슬래브 상단/하단선을 분리한다.

    split_stair_top_lines 와의 차이: 같은 Y 에 놓인 조각들의 길이를 "합산"
    해서 전폭선 여부를 판정한다. 보가 하단선을 쪼개도 합이 전폭의 ratio 를
    넘으면 상부선으로 인정된다. 디딤판(T=280 급)이나 계단참은 합쳐도
    전폭에 못 미치므로 걸리지 않는다.

    반환: (rest, slab_top, slab_bot, full_w)
          상부선을 못 찾으면 slab_top/slab_bot 이 None 이고 rest 는 입력 그대로.
    """
    xs_all = []
    for (x1, y1), (x2, y2) in line_pairs:
        xs_all.append(x1); xs_all.append(x2)
    if not xs_all:
        return list(line_pairs), None, None, 0.0
    full_w = max(xs_all) - min(xs_all)
    if full_w <= tol:
        return list(line_pairs), None, None, full_w

    cover = {}
    group = {}
    for lp in line_pairs:
        (x1, y1), (x2, y2) = lp
        if abs(y2 - y1) >= tol:
            continue
        key = round((y1 + y2) / 2.0, 3)
        cover[key] = cover.get(key, 0.0) + abs(x2 - x1)
        group.setdefault(key, []).append(lp)

    cands = sorted([y for y, c in cover.items() if c >= ratio * full_w],
                   reverse=True)

    slab_top = None; slab_bot = None; drop = set()
    if len(cands) >= 2 and st_min <= (cands[0] - cands[1]) <= st_max:
        slab_top = cands[0]; slab_bot = cands[1]
        for y in (slab_top, slab_bot):
            for lp in group[y]:
                drop.add(id(lp))
    elif cands:
        slab_top = cands[0]
        for lp in group[slab_top]:
            drop.add(id(lp))

    rest = [lp for lp in line_pairs if id(lp) not in drop]
    return rest, slab_top, slab_bot, full_w


def stair_beam_floor_obst(line_pairs, slab_bot=None, beam_x=None, beam_h=0.0,
                          tol=STAIR_BEAM_TOL):
    """
    남은 수평선을 '바닥' 과 '장애물' 로 가른다.

    beam_x : (보 좌면 X, 보 우면 X) — 절대좌표. 그 범위 안이면서
             slab_bot - beam_h 이상인 수평선은 보 하단선이므로 버린다.
             (동바리가 그 위에 서는 게 아니라 그걸 받치기 때문)
    규칙   : X 가 겹치는 구간에서 Y 최저 = 실바닥, 그보다 위 = 장애물.
             장애물은 중간 슬래브(계단참)처럼 동바리가 "올라서게 되는" 면이다.

    반환: (floor_seg, obst_seg)  각각 [(x_start, x_end, y), ...] X 오름차순
    """
    seg = []
    for (x1, y1), (x2, y2) in line_pairs:
        if abs(y2 - y1) >= tol or abs(x2 - x1) <= tol:
            continue
        a = min(x1, x2); b = max(x1, x2); y = (y1 + y2) / 2.0
        if beam_x is not None and slab_bot is not None:
            if (beam_x[0] - tol <= a and b <= beam_x[1] + tol
                    and y >= float(slab_bot) - float(beam_h) - tol):
                continue
        seg.append((a, b, y))
    if not seg:
        return [], []

    bps = sorted(set([s[0] for s in seg] + [s[1] for s in seg]))
    floor = []; obst = []
    for i in range(len(bps) - 1):
        a = bps[i]; b = bps[i + 1]
        mid = (a + b) / 2.0
        ys = sorted(y for x0, x1, y in seg if x0 - tol <= mid <= x1 + tol)
        if not ys:
            continue
        floor.append((a, b, ys[0]))
        if len(ys) > 1:
            obst.append((a, b, ys[-1]))

    def _merge(rows):
        out = []
        for a, b, y in rows:
            if out and abs(out[-1][2] - y) < tol and abs(out[-1][1] - a) < tol:
                out[-1] = (out[-1][0], b, y)
            else:
                out.append((a, b, y))
        return out

    return _merge(floor), _merge(obst)


def stair_beam_level_at(floor, obst, x, tol=STAIR_BEAM_TOL):
    """유효 바닥 = max(실바닥, 그 X 를 덮는 장애물 상단). 동바리가 실제로 서는 면."""
    lv = None
    for a, b, y in floor:
        if a - tol <= x <= b + tol:
            lv = y; break
    if lv is None:
        if not floor:
            return None
        lv = floor[-1][2] if x > floor[-1][1] else floor[0][2]
    for a, b, y in (obst or []):
        if a - tol <= x <= b + tol and y > lv:
            lv = y
    return lv


# 단코 규칙에서 '단' 으로 볼 최대 높이차. 이보다 크면 슬래브 끝/벽이다.
STAIR_BEAM_NOSING_MAX_RISE = 400.0


def stair_beam_level_bumped(floor, obst, x, threshold=None, tol=STAIR_BEAM_TOL):
    # 계단실+보 수직재가 서는 레벨 (계단실 profile_level_bumped 와 같은 단코 규칙)
    #   1) 서 있는 디딤판의 양 끝 중 더 높은 이웃 단 쪽 단코까지 threshold
    #      (기본 STAIR_NOSING_TOL = 83) 이내면 그 이웃 단으로 올린다
    #   2) 높이차가 STAIR_BEAM_NOSING_MAX_RISE 초과면 단이 아니므로 올리지 않음
    #   3) 그 위를 덮는 장애물(중간 슬래브) 상단이 더 높으면 그 위
    # 반환: (레벨, 올렸는지)
    if threshold is None:
        threshold = STAIR_NOSING_TOL
    idx = None
    for k in range(len(floor or [])):
        a, b, y = floor[k]
        if a - tol <= x <= b + tol:
            idx = k
            break
    if idx is None:
        return stair_beam_level_at(floor, obst, x), False
    a, b, y = floor[idx]
    lv = y
    bumped = False
    cand = []
    if idx - 1 >= 0 and x - a <= threshold + 1e-6 and abs(floor[idx - 1][1] - a) < 1.0:
        cand.append(floor[idx - 1][2])
    if idx + 1 < len(floor) and b - x <= threshold + 1e-6 and abs(floor[idx + 1][0] - b) < 1.0:
        cand.append(floor[idx + 1][2])
    for yn in cand:
        if y + 1e-6 < yn <= y + STAIR_BEAM_NOSING_MAX_RISE + 1e-6 and yn > lv:
            lv = yn
            bumped = True
    for oa, ob, oy_ in (obst or []):
        if oa - tol <= x <= ob + tol and oy_ > lv:
            lv = oy_
            bumped = False
    return lv, bumped


def pick_stair_beam_jack(h_eff, slab_t, beam_h, items,
                         jack_min=190, jack_max=400, step=10,
                         head_min=280.0, head_max=400.0, jack_user=None):
    """
    잭을 10단위로 자동 선택한다.

    items : [(key, floor_rise, is_beam), ...]
            floor_rise 는 "기준바닥(= 실제 수직재가 서는 레벨 중 최저)" 기준
            상대 높이. 기준기둥은 floor_rise = 0 이므로 remaining = base_total
            = 잭 + 1725*n 이 되어 "가장 높은 동바리는 잭 + 1725n 으로 시작"
            규칙이 자동으로 지켜진다.

    calc_section_pair_common_jack 과 달리 "전 위치 재분해" 까지 통과하는
    잭만 후보로 남긴다. 그중 경계까지의 여유가 가장 큰 것을 고르고,
    동점이면 잭 가동범위 중앙에 가까운 쪽을 고른다.

    반환: dict 또는 None
        {"jack", "slab", "beam", "bt_slab", "bt_beam", "margin", "detail",
         "alts"}
        detail: [(key, jack_local, lower_local, n_p17_local), ...]
        alts  : 쓸 수 있는 다른 잭 [(jack, margin), ...]
    """
    rng = ([int(jack_user)] if jack_user
           else list(range(int(jack_min), int(jack_max) + 1, int(step))))
    cands = []
    for J in rng:
        s = calc_section(h_eff, slab_t, jack_fixed=J)
        b = calc_section(h_eff - beam_h, 84, jack_fixed=J)
        if not s or not b:
            continue
        if not (head_min <= s["top"] <= head_max):
            continue
        if not (head_min <= b["top"] <= head_max):
            continue
        bt_s = J + s["n_p17"] * 1725
        bt_b = J + b["n_p17"] * 1725
        mg = [s["top"] - head_min, head_max - s["top"],
              b["top"] - head_min, head_max - b["top"]]
        detail = []; ok = True
        for key, rise, is_beam in items:
            bt = bt_b if is_beam else bt_s
            rem = bt - float(rise)
            if rem < 0:
                ok = False; break
            jl, ul, nl, err = solve_stair_jack_composition(rem)
            if err > 1e-6 or not (jack_min <= jl <= jack_max):
                ok = False; break
            mg.append(jl - jack_min); mg.append(jack_max - jl)
            detail.append((key, jl, ul, nl))
        if not ok:
            continue
        cands.append((min(mg), -abs(J - (jack_min + jack_max) / 2.0), J,
                      s, b, bt_s, bt_b, detail))

    if not cands:
        return None
    cands.sort(reverse=True)
    mgn, _tb, J, s, b, bt_s, bt_b, detail = cands[0]
    return {"jack": J, "slab": s, "beam": b,
            "bt_slab": bt_s, "bt_beam": bt_b,
            "margin": mgn, "detail": detail,
            "alts": [(c[2], c[0]) for c in cands[1:]]}


# 장애물(중간 슬래브)로 인정할 최소 폭. 이보다 좁으면 작도 오차로 본다.
STAIR_BEAM_MIN_OBST = 50.0

# MGT 미생성 안내를 여러 단면에서 반복해 띄우지 않기 위한 플래그
_SB_MGT_NOTICE = [True]


def stair_beam_find_beam(line_pairs, slab_bot, tol=STAIR_BEAM_TOL,
                         max_depth=2500.0):
    """
    보 하단선을 찾는다.

    판별: 슬래브 하단보다 아래에 있는 수평선 중, 양 끝에서 슬래브 하단까지
          올라가는 수직선이 "둘 다" 있는 것. 보는 슬래브에 붙어 있으므로
          양쪽 면이 수직선으로 이어진다. 중간 슬래브(계단참)는 한쪽 끝이
          벽선과 겹치더라도 반대쪽은 짧은 수직선뿐이라 걸러진다.

    반환: (보_좌면X, 보_우면X, 보_하단Y) 또는 None
    """
    if slab_bot is None:
        return None
    verts = []
    for (x1, y1), (x2, y2) in line_pairs:
        if abs(x1 - x2) < tol and abs(y1 - y2) > tol:
            verts.append((x1, min(y1, y2), max(y1, y2)))

    def _has_vert(x, y_bot, y_top):
        for vx, va, vb in verts:
            if abs(vx - x) <= 2.0 and va <= y_bot + 2.0 and vb >= y_top - 2.0:
                return True
        return False

    best = None
    for (x1, y1), (x2, y2) in line_pairs:
        if abs(y1 - y2) >= tol:
            continue
        a = min(x1, x2); b = max(x1, x2); y = (y1 + y2) / 2.0
        if b - a <= tol:
            continue
        if not (float(slab_bot) - max_depth < y < float(slab_bot) - tol):
            continue
        if _has_vert(a, y, slab_bot) and _has_vert(b, y, slab_bot):
            if best is None or y > best[2]:
                best = (a, b, y)
    return best


def stair_beam_eff_seg(prof):
    """유효바닥(= max(실바닥, 장애물 상단))을 seg 형태로 만든다. 외곽선용."""
    bps = set()
    for a, b, _y in prof.get("floor", []):
        bps.add(a); bps.add(b)
    for a, b, _y in (prof.get("obst") or []):
        bps.add(a); bps.add(b)
    bps = sorted(bps)
    out = []
    for i in range(len(bps) - 1):
        a = bps[i]; b = bps[i + 1]
        y = stair_beam_level_at(prof["floor"], prof.get("obst"), (a + b) / 2.0)
        if y is None:
            continue
        if out and abs(out[-1][2] - y) < 1e-6 and abs(out[-1][1] - a) < 1e-6:
            out[-1] = (out[-1][0], b, y)
        else:
            out.append((a, b, y))
    return out


def stair_beam_read_from_cad(beam_hint=None):
    """
    계단실+보 전용 단면읽기. 기존 read_stair_profile_from_cad 와 완전히 분리.

    선택할 것: 바닥 외곽선(디딤판/계단참) + 상부 슬래브 상·하단선
               + (있으면) 보 외곽 + 중간 슬래브(계단참) 외곽
    """
    line_pairs, _all = _pick_cad_line_points()
    if line_pairs is None:
        return None
    rest, slab_top, slab_bot, full_w = stair_beam_split_slab(line_pairs)
    if slab_top is None:
        messagebox.showwarning(
            u"인식 실패",
            u"상부 슬래브선을 찾지 못했습니다.\n"
            u"슬래브 상단선과 하단선을 함께 선택했는지 확인하세요.\n"
            u"(보가 하단선을 둘로 쪼개도 합산 판정으로 인식합니다)")
        return None

    beam = stair_beam_find_beam(line_pairs, slab_bot)
    if beam is None and beam_hint:
        beam = (float(beam_hint[0]), float(beam_hint[1]),
                float(slab_top) - float(beam_hint[2]))
    bx = (beam[0], beam[1]) if beam else None
    bh = (float(slab_top) - beam[2]) if beam else 0.0

    floor, obst = stair_beam_floor_obst(rest, slab_bot=slab_bot,
                                        beam_x=bx, beam_h=bh)
    # 도면 작도 오차(끝점 1~2mm 어긋남)가 폭 몇 mm 짜리 가짜 장애물을 만든다.
    # 실제 계단참/슬래브는 최소 수백 mm 이므로 좁은 것은 버린다.
    obst = [o for o in obst if (o[1] - o[0]) >= STAIR_BEAM_MIN_OBST]
    if len(floor) < 2:
        messagebox.showwarning(
            u"인식 실패",
            u"바닥 수평 구간을 2개 이상 찾지 못했습니다.\n"
            u"계단참 + 디딤판 외곽선을 선택했는지 확인하세요.")
        return None

    prof = {"floor": floor, "obst": obst,
            "slab_top": slab_top, "slab_bot": slab_bot,
            "slab_t": ((slab_top - slab_bot)
                       if (slab_top is not None and slab_bot is not None)
                       else None),
            "x_min": floor[0][0], "x_max": floor[-1][1],
            "width": floor[-1][1] - floor[0][0],
            "y_min": min(s[2] for s in floor),
            "y_max": max(s[2] for s in floor),
            "beam_x0": (bx[0] if bx else None),
            "beam_w": ((bx[1] - bx[0]) if bx else None),
            "beam_h": (bh if beam else None)}
    try:
        dlog("STAIRBEAM_READ", width=prof["width"], n_floor=len(floor),
             n_obst=len(obst), slab_top=slab_top, slab_bot=slab_bot,
             beam=(beam if beam else "-"), full_w=full_w)
    except Exception:
        pass
    return prof


def stair_beam_bb_shift(pa, pb):
    # B-B 를 A-A 좌표로 옮기는 양 (dx, dy, 근거).
    # 같은 계단실의 같은 보 / 같은 상부 슬래브를 자른 단면이므로
    # 보 좌면과 슬래브 상단이 같은 자리에 와야 한다.
    if not pb or pb is pa:
        return 0.0, 0.0, u"A-A 와 같음"
    how = []
    if pa.get("beam_x0") is not None and pb.get("beam_x0") is not None:
        dx = float(pb["beam_x0"]) - float(pa["beam_x0"]); how.append(u"보 좌면")
    else:
        dx = float(pb["x_min"]) - float(pa["x_min"]); how.append(u"왼쪽 끝")
    dy = 0.0
    if pa.get("slab_top") is not None and pb.get("slab_top") is not None:
        dy = float(pb["slab_top"]) - float(pa["slab_top"]); how.append(u"슬래브 상단")
    if abs(dx) < 0.5:
        dx = 0.0
    if abs(dy) < 0.5:
        dy = 0.0
    return dx, dy, u" / ".join(how)


def stair_beam_outline_prof_in(prof, dx=0.0, dy=0.0, x_lo=None, x_hi=None):
    # 외곽선용 프로파일을 (dx, dy) 만큼 A-A 좌표로 옮기고 [x_lo, x_hi] 로 자른다.
    # 구간이 읽은 범위보다 넓으면 끝 바닥을 그대로 늘린다.
    seg = stair_beam_eff_seg(prof)
    if not seg:
        return None
    seg = [(a - dx, b - dx, y - dy) for a, b, y in seg]
    if x_lo is None:
        x_lo = seg[0][0]
    if x_hi is None:
        x_hi = seg[-1][1]
    out = []
    for a, b, y in seg:
        a2 = max(a, x_lo); b2 = min(b, x_hi)
        if b2 - a2 > 1e-6:
            out.append((a2, b2, y))
    if not out:
        return None
    if out[0][0] > x_lo + 1e-6:
        out.insert(0, (x_lo, out[0][0], out[0][2]))
    if out[-1][1] < x_hi - 1e-6:
        out.append((out[-1][1], x_hi, out[-1][2]))
    return {"seg": out, "x_min": x_lo, "x_max": x_hi, "width": x_hi - x_lo,
            "y_min": min(s[2] for s in out), "y_max": max(s[2] for s in out)}


def stair_beam_layout(sb):
    """
    평면 배치 -> 유효바닥 -> 기준바닥 -> 잭 -> 위치별 구성.
    도면/창 미리보기가 같은 함수를 쓰도록 계산만 떼어 놓는다.

    반환: dict (ok=True) 또는 {"ok": False, "msg": ...}
    """
    pa = sb.get("aa")
    pb = sb.get("bb") or sb.get("aa")
    if not pa:
        return {"ok": False, "msg": u"A-A 를 먼저 읽어주세요."}

    def _f(key, dflt):
        try:
            v = str(sb.get(key) or "").strip()
            return float(v) if v else float(dflt)
        except Exception:
            return float(dflt)

    hl = _f("hl", 1219); ys = _f("ys", 0); hy = _f("hy", 1219)
    ctr = int(_f("center", 305))
    bw = _f("beam_w", pa.get("beam_w") or 0)
    bh = _f("beam_h", pa.get("beam_h") or 0)
    bg = _f("beam_gap", 305)
    bgr = _f("beam_gap_r", bg)
    _ju = str(sb.get("jack_user") or "").strip()
    ju = int(_ju) if _ju else None

    if bw <= 0 or bh <= 0:
        return {"ok": False, "msg": u"보폭 / 보춤을 확인하세요."}
    if ys <= 0:
        return {"ok": False, "msg": u"YS(계단실 폭)를 입력하세요."}

    x0 = float(pa["x_min"]); total_ls = float(pa["width"])
    _bx = sb.get("beam_x0") or pa.get("beam_x0")
    if _bx in (None, ""):
        return {"ok": False, "msg": u"보 위치를 인식하지 못했습니다. "
                                    u"보 좌면 X 를 직접 입력하세요."}
    bx0 = float(_bx)
    ls = bx0 - x0
    rs = total_ls - ls - bw
    # LS / RS 직접 입력 (비우면 도면 값). 보 위치는 그대로 두고 구간만 바꾼다.
    _ls_auto, _rs_auto = ls, rs
    _lsu = str(sb.get("ls_user") or "").strip()
    _rsu = str(sb.get("rs_user") or "").strip()
    try:
        if _lsu:
            ls = float(_lsu)
            x0 = bx0 - ls
        if _rsu:
            rs = float(_rsu)
    except Exception:
        return {"ok": False, "msg": u"LS / RS 입력값을 확인하세요 (숫자, mm)."}
    total_ls = ls + bw + rs
    _lr_note = []
    if _lsu and ls > _ls_auto + 1.0:
        _lr_note.append(u"LS {0:.0f} > 읽은 단면 {1:.0f} (바깥은 끝 바닥 높이로 가정)".format(
            ls, _ls_auto))
    if _rsu and rs > _rs_auto + 1.0:
        _lr_note.append(u"RS {0:.0f} > 읽은 단면 {1:.0f} (바깥은 끝 바닥 높이로 가정)".format(
            rs, _rs_auto))
    if ls <= 0 or rs <= 0:
        return {"ok": False, "msg": u"보 위치가 구간 밖입니다 "
                                    u"(LS={0:.0f}, RS={1:.0f}).".format(ls, rs)}

    slab_top = float(sb.get("slab_top") or pa["slab_top"])
    st = _f("st", pa.get("slab_t") or 150)

    r = calc_spacing_with_beam(ls, rs, bw, bg, hl, beam_gap_r=bgr)
    if r[0] is None:
        return {"ok": False,
                "msg": u"X방향 배치 실패 — LS {0:.0f} / RS {1:.0f} / 보폭 {2:.0f} "
                       u"/ 빔갭 {3:.0f}·{4:.0f} / HL {5:.0f}".format(
                           ls, rs, bw, bg, bgr, hl)}
    left_gap, aa_coords, aa_spacings, left_sp, right_sp, right_gap, beam_half = r

    bb_gap, bb_coords = get_coords_stair_y(ys, hy, center=ctr)
    _ry = calc_spacing_stair_y(ys, hy, center=ctr)
    if bb_coords is None or _ry is None:
        return {"ok": False,
                "msg": u"Y방향 배치 실패 — YS {0:.0f} / HY {1:.0f} / 중간재 {2}"
                       .format(ys, hy, ctr)}
    _, bb_spacings = _ry

    x_off = ls + bw / 2.0
    left_coords = [c for c in aa_coords if c < -beam_half - 1e-6]
    beam_coords = [c for c in aa_coords
                   if -beam_half - 1e-6 <= c <= beam_half + 1e-6]
    right_coords = [c for c in aa_coords if c > beam_half + 1e-6]

    # B-B 를 A-A 좌표로 옮겨 읽는다 (도면의 다른 위치에 그려도 맞도록)
    _bb_dx, _bb_dy, _bb_how = stair_beam_bb_shift(pa, pb)
    if _bb_dx or _bb_dy:
        print(u"[계단실/보] B-B 를 A-A 위치에 맞춤: X {0:+.0f} / Y {1:+.0f} ({2})".format(
            0.0 - _bb_dx, 0.0 - _bb_dy, _bb_how))
        try:
            dlog("STAIRBEAM_BB_SHIFT", dx=_bb_dx, dy=_bb_dy, how=_bb_how)
        except Exception:
            pass
    raw_aa = {}; raw_bb = {}
    _nosing = []
    for c in aa_coords:
        ax = x0 + float(c) + x_off
        # 단코 83 규칙 적용 (계단실과 동일) - 단코 바로 앞이면 한 단 위
        _la, _ba = stair_beam_level_bumped(pa["floor"], pa.get("obst"), ax)
        _lb, _bb = stair_beam_level_bumped(pb["floor"], pb.get("obst"), ax + _bb_dx)
        _lb = _lb - _bb_dy
        raw_aa[float(c)] = _la
        raw_bb[float(c)] = _lb
        if _ba:
            _nosing.append(("AA", float(c) + x_off, _la))
        if _bb:
            _nosing.append(("BB", float(c) + x_off, _lb))
    if _nosing:
        print(u"[계단실/보] 단코 83mm 이내라 한 단 위로 올린 수직재: " + u", ".join(
            u"{0} x={1:.0f}".format(g, x) for g, x, _l in _nosing))
        try:
            dlog_table("STAIRBEAM_NOSING", ["group", "x", "level"],
                       [list(r) for r in _nosing])
        except Exception:
            pass
    base = min(list(raw_aa.values()) + list(raw_bb.values()))
    fl_aa = dict((x, raw_aa[x] - base) for x in raw_aa)
    fl_bb = dict((x, raw_bb[x] - base) for x in raw_bb)
    h_eff = slab_top - base

    items = []
    for c in aa_coords:
        isb = (-beam_half - 1e-6 <= c <= beam_half + 1e-6)
        items.append((("AA", float(c)), fl_aa[float(c)], isb))
        items.append((("BB", float(c)), fl_bb[float(c)], isb))

    pick = pick_stair_beam_jack(h_eff, st, bh, items, jack_user=ju)
    if pick is None:
        _s_ok = [j for j in range(190, 401, 10)
                 if calc_section(h_eff, st, jack_fixed=j)]
        _b_ok = [j for j in range(190, 401, 10)
                 if calc_section(h_eff - bh, 84, jack_fixed=j)]
        return {"ok": False,
                "msg": (u"전 위치가 동시에 풀리는 잭이 없습니다.\n"
                        u"기준높이 {0:.0f} / 슬래브 {1:.0f} / 보춤 {2:.0f}\n"
                        u"슬래브 가능 잭: {3}\n보 가능 잭: {4}").format(
                           h_eff, st, bh,
                           (_s_ok if _s_ok else u"없음"),
                           (_b_ok if _b_ok else u"없음"))}

    return {"ok": True, "pa": pa, "pb": pb,
            "ls": ls, "rs": rs, "bw": bw, "bh": bh, "bg": bg, "bgr": bgr,
            "hl": hl, "ys": ys, "hy": hy, "center": ctr,
            "x0": x0, "x_off": x_off, "total_ls": total_ls,
            "slab_top": slab_top, "st": st, "base": base, "h_eff": h_eff,
            "left_gap": left_gap, "right_gap": right_gap,
            "aa_coords": aa_coords, "aa_spacings": aa_spacings,
            "left_sp": left_sp, "right_sp": right_sp, "beam_half": beam_half,
            "left_coords": left_coords, "beam_coords": beam_coords,
            "right_coords": right_coords,
            "bb_gap": bb_gap, "bb_coords": bb_coords, "bb_spacings": bb_spacings,
            "fl_aa": fl_aa, "fl_bb": fl_bb,
            "sec_slab": pick["slab"], "sec_beam": pick["beam"],
            "bt_slab": pick["bt_slab"], "bt_beam": pick["bt_beam"],
            "jack": pick["jack"], "margin": pick["margin"],
            "alts": pick["alts"], "detail": pick["detail"],
            "bb_dx": _bb_dx, "bb_dy": _bb_dy,
            "ls_auto": _ls_auto, "rs_auto": _rs_auto,
            "ls_user": bool(_lsu), "rs_user": bool(_rsu), "lr_note": _lr_note}


def stair_beam_worst_free(L, limit=1725.0):
    # 도면 실행 때의 미지지 검사(check_lower_link + 그룹 경계 연결)와 같은 계산을
    # 창 없이 한다. 반환: (최대 미지지, 단면, x) - 탭3 상태색용.
    worst = (0.0, u"", None)
    groups = ((L["left_coords"], L["bt_slab"], L["sec_slab"]["upper"]),
              (L["beam_coords"], L["bt_beam"], L["sec_beam"]["upper"]),
              (L["right_coords"], L["bt_slab"], L["sec_slab"]["upper"]))
    for _tag, _fl in ((u"A-A", L["fl_aa"]), (u"B-B", L["fl_bb"])):
        extra = {}
        lc = L["left_coords"]; bc = L["beam_coords"]; rc = L["right_coords"]
        if lc and bc:
            _gl = beam_gap_link_levels(L["bt_slab"], _fl[float(lc[-1])],
                                       L["bt_beam"], _fl[float(bc[0])])
            for _xk in (lc[-1], bc[0]):
                extra.setdefault(float(_xk), []).extend(_gl)
        if rc and bc:
            _gl = beam_gap_link_levels(L["bt_slab"], _fl[float(rc[0])],
                                       L["bt_beam"], _fl[float(bc[-1])])
            for _xk in (rc[0], bc[-1]):
                extra.setdefault(float(_xk), []).extend(_gl)
        for cs, bt, up in groups:
            if not cs or len(cs) < 2:
                continue
            _n, _jt, lv = _slope_link_levels(cs, _fl, bt)
            for _k in extra:
                if _k in lv:
                    lv[_k].update(extra[_k])
            for x in cs:
                xf = float(x)
                fr = _fl.get(xf, 0.0)
                seq = [fr] + sorted(lv[xf])
                if up > 0:
                    seq.append(bt + up)
                for a, b in zip(seq, seq[1:]):
                    if b - a > worst[0]:
                        worst = (b - a, _tag, xf + L["x_off"])
    return worst


def stair_beam_status(sb):
    # 탭3 상태색 판정 (계단실+보). 도면과 같은 stair_beam_layout 결과를 쓴다.
    # 반환: ('ok'|'warn'|'bad', 사유)
    L = stair_beam_layout(sb)
    if not L.get("ok"):
        _m = (L.get("msg") or u"배치 실패").split(u"\n")[0]
        return "bad", u"계단실+보: " + _m
    for _key, _j, _u, _n in L["detail"]:
        if _j < 190 - 1e-6 or _j > 400 + 1e-6:
            return "bad", u"잭 {0:.0f} 범위밖 (190~400)".format(_j)
    for _s in (L["sec_slab"], L["sec_beam"]):
        _t = float(_s.get("top", 0))
        if _t < 280 - 1e-6 or _t > 400 + 1e-6:
            return "bad", u"유헤드 {0:.0f} 범위밖 (280~400)".format(_t)
    w = []
    for _nt in (L.get("lr_note") or []):
        w.append(_nt.split(u" (")[0])
    _wf = stair_beam_worst_free(L)
    if _wf[0] > 1725.0 + 1e-6:
        w.append(u"미지지 {0:.0f} ({1} x={2:.0f})".format(_wf[0], _wf[1], _wf[2]))
    for _sp, _tg in ((L["left_sp"], u"X좌"), (L["right_sp"], u"X우")):
        _sp = list(_sp or [])
        if 305 in _sp:
            w.append(u"{0} 305".format(_tg))
        if len(set(_sp)) >= 3:
            w.append(u"{0} 3종".format(_tg))
    return ("warn" if w else "ok"), (u", ".join(w) if w else u"계단실+보 정상")


# C-C 절단 위치
#   "tallest_slab" = 슬래브 열 중 바닥이 가장 낮은 곳 (기본. C-C 는 항상 슬래브 단면)
#   "tallest"      = 보 하부 포함 바닥이 가장 낮은 곳 (보 하부면 보 단면으로 그림)
#   "step"         = 예전 방식 (보 제외, 두 플라이트 레벨 차 최소)
STAIR_BEAM_CC_MODE = "tallest_slab"


def stair_beam_cc_x(L, mode=None):
    # 계단실+보 C-C 를 자를 X (보 중심 기준 좌표) 와 그 열이 보 하부인지.
    mode = (mode or STAIR_BEAM_CC_MODE or "tallest_slab").lower()
    aa = list(L["aa_coords"])
    bh = float(L["beam_half"])

    def _isb(c):
        return -bh - 1e-6 <= float(c) <= bh + 1e-6

    def _lo(c):
        return min(L["fl_aa"][float(c)], L["fl_bb"][float(c)])

    if mode == "tallest_slab":
        cand = [c for c in aa if not _isb(c)] or aa
        best = min(cand, key=lambda c: (round(_lo(c), 3), float(c)))
        return best, _isb(best)
    if mode == "tallest":
        # 바닥이 가장 낮은 열. 같은 높이면 슬래브 열 우선, 그다음 왼쪽.
        best = min(aa, key=lambda c: (round(_lo(c), 3), 1 if _isb(c) else 0,
                                      float(c)))
        return best, _isb(best)
    cand = [c for c in aa if not _isb(c)] or aa
    best = min(cand, key=lambda c: abs(L["fl_aa"][float(c)] - L["fl_bb"][float(c)]))
    return best, _isb(best)


def stair_beam_report(L):
    """창에 뿌릴 배치 요약 텍스트."""
    if not L.get("ok"):
        return u"[실패]\n" + L.get("msg", u"")
    s = L["sec_slab"]; b = L["sec_beam"]
    out = []
    out.append(u"구간폭 {0:.0f}  =  LS {1:.0f} + 보 {2:.0f} + RS {3:.0f}".format(
        L["total_ls"], L["ls"], L["bw"], L["rs"]))
    if L.get("ls_user") or L.get("rs_user"):
        out.append(u"   (직접 입력 - 도면 값은 LS {0:.0f} / RS {1:.0f})".format(
            L.get("ls_auto", 0.0), L.get("rs_auto", 0.0)))
    for _nt in (L.get("lr_note") or []):
        out.append(u"   ※ " + _nt)
    out.append(u"슬래브 상단 {0:.0f} / 두께 {1:.0f} / 보춤 {2:.0f}".format(
        L["slab_top"], L["st"], L["bh"]))
    out.append(u"기준바닥 {0:.0f}  ->  기준 동바리 {1:.0f}".format(
        L["base"], L["h_eff"]))
    out.append(u"")
    out.append(u"잭 {0}  (여유 {1:.0f}mm)   대안 {2}".format(
        L["jack"], L["margin"],
        ", ".join("{0}({1:.0f})".format(j, m) for j, m in L["alts"][:5]) or u"없음"))
    out.append(u"  슬래브  잭{0} + P17x{1} + 상부재{2} + 유헤드{3:.0f}   "
               u"base_total {4}".format(L["jack"], s["n_p17"], s["upper"],
                                        s["top"], L["bt_slab"]))
    out.append(u"  보      잭{0} + P17x{1} + 상부재{2} + 유헤드{3:.0f}   "
               u"base_total {4}".format(L["jack"], b["n_p17"], b["upper"],
                                        b["top"], L["bt_beam"]))
    _d = L["bt_slab"] - L["bt_beam"]
    out.append(u"  base_total 차 {0}  ({1})".format(
        _d, u"격자 일치" if abs(_d % 1725) < 1e-6 else u"!! 1725 배수 아님"))
    out.append(u"")
    out.append(u"X 간격 : {0}  (끝단 {1:.0f} / {2:.0f})".format(
        [int(v) for v in L["aa_spacings"]], L["left_gap"], L["right_gap"]))
    out.append(u"Y 간격 : {0}  (끝단 {1:.0f})".format(
        [int(v) for v in L["bb_spacings"]], L["bb_gap"]))
    out.append(u"수직재 {0} x {1} = {2} 개".format(
        len(L["aa_coords"]), len(L["bb_coords"]),
        len(L["aa_coords"]) * len(L["bb_coords"])))
    out.append(u"")
    out.append(u"{0:>9} {1:>5} {2:>8} {3:>8} {4:>5} {5:>6} {6:>4} {7:>8}".format(
        u"절대X", u"구분", u"유효바닥", u"rise", u"잭", u"하부재", u"P17", u"동바리"))
    _dd = dict((k, (j, u, n)) for k, j, u, n in L["detail"])
    for c in L["aa_coords"]:
        isb = (-L["beam_half"] - 1e-6 <= c <= L["beam_half"] + 1e-6)
        for tg, fl in ((u"AA", L["fl_aa"]), (u"BB", L["fl_bb"])):
            key = (("AA" if tg == u"AA" else "BB"), float(c))
            j, u_, n = _dd.get(key, (0, 0, 0))
            lvl = fl[float(c)] + L["base"]
            out.append(u"{0:>9.1f} {1:>5} {2:>8.0f} {3:>8.0f} {4:>5.0f} "
                       u"{5:>6} {6:>4} {7:>8.0f}".format(
                           c + L["x_off"] + L["x0"],
                           (u"보" if isb else tg), lvl, fl[float(c)],
                           j, u_, n, L["slab_top"] - lvl))
    return u"\n".join(out)


def draw_dongbari_stair_beam(ms, ox, oy, db, mgt_path, dan_idx=None):
    """
    계단실 + 상부 보 — 도면 생성 (평면 / A-A / B-B / C-C).

    계단실(draw_dongbari_stair)의 3단면 구조에 경사+보
    (draw_dongbari_slope_beam)의 좌슬래브/보/우슬래브 3그룹을 합친 것.
    """
    sb = db.get("sb_data") or {}
    L = stair_beam_layout(sb)
    if not L.get("ok"):
        print(u"[계단실/보] " + L.get("msg", u"").replace(u"\n", u" "))
        try:
            messagebox.showwarning(u"도면 생성 건너뜀",
                                   u"계단실+보 단면:\n\n" + L.get("msg", u""))
        except Exception:
            pass
        return 0

    pa = L["pa"]; pb = L["pb"]
    aa_coords = L["aa_coords"]; aa_spacings = L["aa_spacings"]
    bb_coords = L["bb_coords"]; bb_spacings = L["bb_spacings"]
    sec_slab = L["sec_slab"]; sec_beam = L["sec_beam"]
    bt_s = L["bt_slab"]; bt_b = L["bt_beam"]
    beam_half = L["beam_half"]; x_off = L["x_off"]
    total_ls = L["total_ls"]; ys = L["ys"]; st = L["st"]
    h_eff = L["h_eff"]; base = L["base"]
    ls = L["ls"]; bw = L["bw"]; bh = L["bh"]
    bg = L["bg"]; bgr = L["bgr"]
    left_coords = L["left_coords"]; beam_coords = L["beam_coords"]
    right_coords = L["right_coords"]
    beam_spacings = [609] * max(0, len(beam_coords) - 1)

    print(u"[계단실/보] 기준바닥 {0:.0f} / 기준높이 {1:.0f} / 잭 {2} "
          u"(여유 {3:.0f}mm) / 수직재 {4}x{5}".format(
              base, h_eff, L["jack"], L["margin"],
              len(aa_coords), len(bb_coords)))
    try:
        dlog_section("STAIRBEAM dan_idx={0}".format(dan_idx))
        dlog("STAIRBEAM_LAYOUT", ls=ls, rs=L["rs"], bw=bw, bh=bh,
             total_ls=total_ls, ys=ys, st=st, base=base, h_eff=h_eff,
             jack=L["jack"], margin=L["margin"],
             bt_slab=bt_s, bt_beam=bt_b, gap_l=bg, gap_r=bgr)
        dlog_table("STAIRBEAM_COLUMNS",
                   ["x", "group", "level", "rise", "jack", "lower", "n_p17"],
                   [[k[1] + x_off, ("beam" if -beam_half - 1e-6 <= k[1]
                                    <= beam_half + 1e-6 else k[0]),
                     (L["fl_aa"] if k[0] == "AA" else L["fl_bb"])[k[1]] + base,
                     (L["fl_aa"] if k[0] == "AA" else L["fl_bb"])[k[1]],
                     j, u_, n]
                    for k, j, u_, n in L["detail"]])
    except Exception:
        pass

    # ── 안전 검사 (기존 함수 재사용) ──
    for _tag, _fl in ((u"A-A", L["fl_aa"]), (u"B-B", L["fl_bb"])):
        _slab_fl = dict((c, _fl[float(c)]) for c in (left_coords + right_coords))
        _beam_fl = dict((c, _fl[float(c)]) for c in beam_coords)
        if _slab_fl and not check_jack_range(_slab_fl, bt_s):
            print(u"[계단실/보] 사용자가 중단(슬래브 잭 범위 {0})".format(_tag))
            return 0
        if _beam_fl and not check_jack_range(_beam_fl, bt_b):
            print(u"[계단실/보] 사용자가 중단(보 잭 범위 {0})".format(_tag))
            return 0
        # 그룹 경계(보-슬래브 gap 305) 수평재: 도면(draw_beam_connect_slope)과
        # 같은 레벨을 검사에 넣는다. 안 넣으면 옆 그룹과 묶인 수직재도
        # '미지지' 로 잡혀 매번 질문이 뜬다 (하부경사+보와 같은 처리).
        _extra = {}
        if left_coords and beam_coords:
            _gl = beam_gap_link_levels(bt_s, _fl[float(left_coords[-1])],
                                       bt_b, _fl[float(beam_coords[0])])
            for _xk in (left_coords[-1], beam_coords[0]):
                _extra.setdefault(float(_xk), []).extend(_gl)
        if right_coords and beam_coords:
            _gl = beam_gap_link_levels(bt_s, _fl[float(right_coords[0])],
                                       bt_b, _fl[float(beam_coords[-1])])
            for _xk in (right_coords[0], beam_coords[-1]):
                _extra.setdefault(float(_xk), []).extend(_gl)
        for _lbl, _cs, _bt, _up in (
                (_tag + u" 좌슬래브", left_coords, bt_s, sec_slab["upper"]),
                (_tag + u" 보하부", beam_coords, bt_b, sec_beam["upper"]),
                (_tag + u" 우슬래브", right_coords, bt_s, sec_slab["upper"])):
            if not _cs:
                continue
            if not check_lower_link(_cs, _fl, _bt, upper=_up, label=_lbl,
                                    extra_levels=_extra):
                print(u"[계단실/보] 사용자가 중단(하부 미지지: {0})".format(_lbl))
                return 0

    gap_between = 5000.0

    # C-C 절단 위치를 먼저 정한다 — 평면도 절단선과 실제 단면이 같은 X 를
    # 써야 하기 때문. 보가 걸리지 않는 X 중 두 플라이트 레벨 차가 가장
    # 작은 곳(= 계단\李단)을 고른다.
    # 가장 높은 동바리 열에서 자른다 (STAIR_BEAM_CC_MODE). 보 하부면 보 단면.
    _ccx, _cc_beam = stair_beam_cc_x(L)

    # ═════════ 평면도 ═════════
    plan_left_end = ox
    plan_ox = ox + x_off
    draw_plan_beam(ms, plan_ox, oy, aa_coords, aa_spacings,
                   L["bb_gap"], bb_coords, bb_spacings,
                   ls, L["rs"], bw, ys,
                   L["left_sp"], L["right_sp"], L["left_gap"], L["right_gap"],
                   bg, sec_beam, beam_half, beam_gap_r=bgr)
    draw_dims_plan(ms, plan_left_end, oy, L["left_gap"],
                   [c + x_off for c in aa_coords], aa_spacings,
                   "x", total_ls, ys)
    draw_dims_plan(ms, plan_left_end, oy, L["bb_gap"], bb_coords, bb_spacings,
                   "y", ys, ys)
    # 계단실은 A-A / B-B 가 둘 다 X방향(두 플라이트)이고 C-C 가 Y방향이다.
    # 보용 마커(draw_plan_markers_beam)는 A-A/B-B 두 개뿐이라 라벨이 어긋난다.
    draw_stair_markers(ms, plan_left_end, oy, total_ls, ys, cc_x=_ccx + x_off)

    # ═════════ A-A / B-B ═════════
    _ox = plan_left_end + total_ls + gap_between
    for _tag, _prof, _fl in ((u"A-A", pa, L["fl_aa"]), (u"B-B", pb, L["fl_bb"])):
        sec_ox = _ox + x_off
        # A-A 좌표 / 구간(LS+보+RS)에 맞춰 옮기고 자른 외곽선
        if _prof is pb and pb is not pa:
            _op = stair_beam_outline_prof_in(_prof, L.get("bb_dx", 0.0),
                                             L.get("bb_dy", 0.0),
                                             L["x0"], L["x0"] + total_ls)
        else:
            _op = stair_beam_outline_prof_in(_prof, 0.0, 0.0,
                                             L["x0"], L["x0"] + total_ls)
        if _op is not None:
            _dlow = max(0.0, base - float(_op["y_min"]))
            draw_stair_outline_profile(ms, _ox, oy - _dlow, _op, base - _dlow,
                                       h_eff + _dlow)
        draw_section_outline(ms, _ox, oy, total_ls, h_eff, st, _tag,
                             has_beam=True, beam_x=ls, beam_w=bw,
                             beam_h=bh, no_rect=(_op is not None))
        if left_coords:
            draw_section_stair(ms, sec_ox, oy, sec_slab, left_coords,
                               L["left_sp"], _fl, label=_tag,
                               brace_from_right=True, brace_first_side="l")
        if beam_coords:
            draw_section_stair(ms, sec_ox, oy, sec_beam, beam_coords,
                               beam_spacings, _fl, label=_tag,
                               uhead="_uhb", brace_first_side="l")
        if right_coords:
            draw_section_stair(ms, sec_ox, oy, sec_slab, right_coords,
                               L["right_sp"], _fl, label=_tag,
                               brace_first_side="r")
        if left_coords and beam_coords:
            draw_beam_connect_slope(
                ms, sec_ox, oy, left_coords[-1], bg,
                bt_s, sec_slab["upper"], _fl[float(left_coords[-1])],
                bt_b, sec_beam["upper"], _fl[float(beam_coords[0])], label="L")
        if right_coords and beam_coords:
            draw_beam_connect_slope(
                ms, sec_ox, oy, beam_coords[-1], bgr,
                bt_s, sec_slab["upper"], _fl[float(right_coords[0])],
                bt_b, sec_beam["upper"], _fl[float(beam_coords[-1])], label="R")
        draw_dims_section(ms, _ox, oy, L["left_gap"],
                          [c + x_off for c in aa_coords], aa_spacings,
                          total_ls, h_eff, st, sec_slab,
                          gap_off=300, beam_gap=bg,
                          col=section_dims_col(_fl, list(left_coords) + list(right_coords),
                                               sec_slab))
        # 상세 표시 (ssa~ssf) - 하부경사+보와 같은 방식
        if left_coords:
            draw_section_ss_blocks(ms, sec_ox, oy, sec_slab, left_coords,
                                   L["left_sp"],
                                   has_beam=bool(beam_coords), sec_beam=sec_beam,
                                   beam_left_x=(beam_coords[0] if beam_coords else None),
                                   beam_h=bh, beam_gap=bg, beam_half=beam_half,
                                   outline_ox=_ox, height=h_eff,
                                   ls=ls, beam_w=bw,
                                   floor_rise=_ss_floor_rise(_fl, left_coords),
                                   ssb_at=_ss_pick_brace(sec_ox, left_coords))
        _ox = _ox + total_ls + gap_between

    # ═════════ C-C (Y방향) ═════════
    # 보가 걸리지 않는 X 에서 자른다. 그중 두 플라이트 레벨 차가 가장 작은
    # 곳(= 계단참)을 고른다. 보가 걸린 C-C 는 다음 패치.
    _lv_aa = L["fl_aa"][float(_ccx)]; _lv_bb = L["fl_bb"][float(_ccx)]
    _cc_left = (str(sb.get("cc_left") or "AA")).upper()
    if _cc_left == "AA":
        _lv_l, _lv_r = _lv_aa, _lv_bb
    else:
        _lv_l, _lv_r = _lv_bb, _lv_aa
    _cc_levels = build_cc_floor_levels(bb_coords, bb_spacings, _lv_l, _lv_r)
    _l_grp, _r_grp, _cc_split = split_cc_groups(bb_coords, bb_spacings)
    try:
        dlog("STAIRBEAM_CC", x_cc=_ccx + x_off, lv_aa=_lv_aa, lv_bb=_lv_bb,
             left_is=_cc_left, split=_cc_split, beam=_cc_beam,
             mode=STAIR_BEAM_CC_MODE)
    except Exception:
        pass
    sec_ox_cc = _ox
    # 보 하부 열에서 자르면 수직재 구성은 보 기준, 상부는 보 춤 전체
    # (보가 Y 방향으로 C-C 전 구간을 덮는다)
    _sec_cc = sec_beam if _cc_beam else sec_slab
    _st_cc = bh if _cc_beam else st
    if _cc_beam:
        print(u"[계단실/보] C-C 는 가장 높은 동바리(보 하부 x={0:.0f}) 에서 자릅니다.".format(
            _ccx + x_off))
    draw_section_stair(ms, sec_ox_cc, oy, _sec_cc, bb_coords, bb_spacings,
                       _cc_levels, label="C-C", uhead="_uhb")
    draw_section_outline(ms, sec_ox_cc, oy, ys, h_eff, _st_cc, "C-C")
    draw_stair_step_floor(ms, sec_ox_cc, oy, ys, _lv_l, _lv_r, _cc_split)
    draw_dims_section(ms, sec_ox_cc, oy, L["bb_gap"], bb_coords, bb_spacings,
                      ys, h_eff, _st_cc, _sec_cc,
                      col=section_dims_col(_cc_levels, bb_coords, _sec_cc))
    if bb_coords:
        draw_section_ss_blocks(ms, sec_ox_cc, oy, _sec_cc, bb_coords, bb_spacings,
                               floor_rise=_ss_floor_rise(_cc_levels, bb_coords),
                               ssb_at=_ss_pick_brace(sec_ox_cc, bb_coords))

    # ── MGT ── (도면과 같은 수직재 구성 / 연결 규칙)
    try:
        load_data = read_load_data(dan_idx) if dan_idx else None
        generate_mgt_stair_beam(
            mgt_path, left_coords, beam_coords, right_coords,
            aa_spacings, bb_coords, bb_spacings,
            sec_slab, sec_beam, L["fl_aa"], L["fl_bb"], bt_s, bt_b,
            cc_left=_cc_left, load_data=load_data)
    except Exception as e:
        import traceback
        print(u"[계단실/보] MGT 생성 실패: {0}".format(e))
        try:
            dlog("MGT_STAIR_BEAM_FAIL", err=str(e), tb=traceback.format_exc())
        except Exception:
            pass
        try:
            messagebox.showerror(u"MGT 생성 실패",
                                 u"계단실+보 MGT 를 만들지 못했습니다.\n\n{0}".format(e))
        except Exception:
            pass

    return (total_ls + gap_between) * 3 + ys


# 창의 입력칸 <- 탭3/탭1 변수 대응표.
# 값은 한 곳에만 있어야 하므로 창은 탭3 을 읽고, 적용 시 다시 써 넣는다.
SB_TAB3_KEYS = ("hl", "ys", "hy", "center", "beam_w", "beam_h",
                "beam_gap", "beam_gap_r", "st", "cc_left")


def _sb_pull_from_tab3(V, tabvars, only_empty=True):
    """탭3 StringVar 들에서 창 입력칸을 채운다."""
    if not tabvars:
        return 0
    n = 0
    for k in SB_TAB3_KEYS:
        tv = tabvars.get(k)
        if tv is None or k not in V:
            continue
        try:
            src = str(tv.get()).strip()
        except Exception:
            continue
        if not src:
            continue
        if only_empty and str(V[k].get()).strip():
            continue
        V[k].set(src)
        n += 1
    return n


def _sb_push_to_tab3(V, tabvars):
    """창에서 바뀐 값을 탭3 로 되돌려 두 곳이 갈라지지 않게 한다."""
    if not tabvars:
        return 0
    n = 0
    for k in SB_TAB3_KEYS:
        tv = tabvars.get(k)
        if tv is None or k not in V:
            continue
        val = str(V[k].get()).strip()
        if not val:
            continue
        try:
            if str(tv.get()).strip() != val:
                tv.set(val)
                n += 1
        except Exception:
            _log_exc(u"_sb_push_to_tab3")
    return n


def _sb_push_derived(L, tabvars):
    """
    배치 계산 결과를 탭3/탭1 에 적는다.

    창이 만들어내는 값(LS / RS / 층고 / 잭)은 탭3 에 써놓는 사람이
    없어서 collect() 가 "LS/YS 입력!" 에서 막혔다. 여기서 채운다.

    반환: [(항목명, 값), ...]  — 창에 그대로 보여주기 위해
    """
    done = []
    if not tabvars or not L.get("ok"):
        return done

    def _set(key, val, label):
        tv = tabvars.get(key)
        if tv is None:
            return
        try:
            tv.set(val)
            done.append((label, val))
        except Exception:
            _log_exc(u"_set")

    _set("ls", "{0:.0f}".format(L["ls"]), u"탭3 LS")
    _set("rs", "{0:.0f}".format(L["rs"]), u"탭3 RS")
    _set("beam_w", "{0:.0f}".format(L["bw"]), u"탭3 보폭")
    _set("beam_h", "{0:.0f}".format(L["bh"]), u"탭3 보높이")
    # 엑셀은 탭1 보폭/보높이가 있어야 '보 있음'으로 만든다
    _set("bo1", "{0:.0f}".format(L["bw"]), u"탭1 보폭")
    _set("bo2", "{0:.0f}".format(L["bh"]), u"탭1 보높이")
    _set("ys", "{0:.0f}".format(L["ys"]), u"탭3 YS")
    _set("hl", "{0:.0f}".format(L["hl"]), u"탭3 HL")
    _set("hy", "{0:.0f}".format(L["hy"]), u"탭3 HY")
    _set("center", "{0:.0f}".format(L["center"]), u"탭3 중간재")
    _set("beam_gap", "{0:.0f}".format(L["bg"]), u"탭3 gap(좌)")
    _set("beam_gap_r", "{0:.0f}".format(L["bgr"]), u"탭3 gap(우)")
    _set("jack_user", "{0:.0f}".format(L["jack"]), u"탭3 잭")
    _set("st", "{0:.0f}".format(L["st"]), u"탭1 슬래브")
    # 층고는 "가장 높은 동바리" 기준 — 슬래브 상단 - 기준바닥
    _set("h", "{0:.0f}".format(L["h_eff"]), u"탭1 층고")

    # 체크박스들
    for key, val, label in (("has_beam", True, u"탭3 보유무 ON"),
                            ("stair_mode", False, u"탭3 계단실 OFF"),
                            ("slope_mode", False, u"탭3 하부경사 OFF")):
        tv = tabvars.get(key)
        if tv is None:
            continue
        try:
            tv.set(val)
            done.append((label, u"-"))
        except Exception:
            _log_exc(u"_sb_push_derived")
    return done


def show_stair_beam_dialog(parent, idx, box, tabvars=None):
    """탭3 [계단실+보] 버튼이 여는 별도 창."""
    win = tk.Toplevel(parent)
    win.title(u"계단실 + 상부 보  —  단면 {0}".format(idx + 1))
    win.configure(bg=DK_BG)
    try:
        win.transient(parent)
    except Exception:
        pass

    V = {}
    for k, d in (("hl", ""), ("ys", ""), ("hy", ""), ("center", ""),
                 ("beam_w", ""), ("beam_h", ""), ("beam_gap", ""),
                 ("beam_gap_r", ""), ("jack_user", ""), ("st", ""),
                 ("beam_x0", ""), ("cc_left", ""),
                 ("ls_user", ""), ("rs_user", "")):
        V[k] = tk.StringVar(value=str(box.get(k, d) or d))
    # 처음 열 때 빈 칸은 탭3/탭1 값으로 채운다.
    _sb_pull_from_tab3(V, tabvars, only_empty=True)
    # 그래도 비어 있으면 최소한의 기본값
    for k, d in (("hl", "1219"), ("hy", "1219"), ("center", "305"),
                 ("beam_gap", "305"), ("cc_left", "AA")):
        if not str(V[k].get()).strip():
            V[k].set(d)

    top = tk.Frame(win, bg=DK_BG); top.pack(fill="x", padx=10, pady=(10, 4))
    st_lbl = dark_label(top, text=u"A-A: 미읽음   B-B: 미읽음", anchor="w")
    st_lbl.pack(side="left")

    def _refresh_status():
        a = box.get("aa"); b = box.get("bb")
        def _d(p):
            if not p:
                return u"미읽음"
            return u"폭 {0:.0f} / 바닥 {1}구간 / 장애물 {2}".format(
                p["width"], len(p["floor"]), len(p.get("obst") or []))
        st_lbl.config(text=u"A-A: {0}\n B-B: {1}".format(_d(a), _d(b)))

    def _make_read(key):
        def on_click():
            hint = None
            try:
                if V["beam_x0"].get().strip() and V["beam_w"].get().strip():
                    _x0 = float(V["beam_x0"].get()); _w = float(V["beam_w"].get())
                    _h = float(V["beam_h"].get() or 0)
                    hint = (_x0, _x0 + _w, _h)
            except Exception:
                hint = None
            prof = stair_beam_read_from_cad(beam_hint=hint)
            if prof is None:
                return
            box[key] = prof
            if key == "aa":
                if prof.get("slab_t"):
                    V["st"].set("{0:.0f}".format(prof["slab_t"]))
                if prof.get("beam_x0") is not None:
                    V["beam_x0"].set("{0:.1f}".format(prof["beam_x0"]))
                    V["beam_w"].set("{0:.0f}".format(prof["beam_w"]))
                    V["beam_h"].set("{0:.0f}".format(prof["beam_h"]))
            _refresh_status()
            _msg = u"{0} 읽기 완료\n\n전체폭 {1:.0f}\n바닥 {2}구간 "                    u"({3:.0f} ~ {4:.0f})\n장애물(중간 슬래브) {5}개".format(
                       key.upper(), prof["width"], len(prof["floor"]),
                       prof["y_min"], prof["y_max"], len(prof.get("obst") or []))
            if prof.get("obst"):
                _msg += u"\n   " + u", ".join(
                    u"{0:.0f}~{1:.0f} @ {2:.0f}".format(a, b, y)
                    for a, b, y in prof["obst"])
            _msg += u"\n\n슬래브 상단 {0} / 두께 {1}".format(
                ("{0:.0f}".format(prof["slab_top"]) if prof["slab_top"] else u"-"),
                ("{0:.0f}".format(prof["slab_t"]) if prof.get("slab_t") else u"미확인"))
            if prof.get("beam_x0") is not None:
                _msg += u"\n보 인식: 좌면 {0:.0f} / 폭 {1:.0f} / 춤 {2:.0f}".format(
                    prof["beam_x0"], prof["beam_w"], prof["beam_h"])
            else:
                _msg += u"\n보를 자동 인식하지 못했습니다 — 아래에 직접 입력하세요."
            messagebox.showinfo(u"읽기 완료", _msg, parent=win)
        return on_click

    btns = tk.Frame(win, bg=DK_BG); btns.pack(fill="x", padx=10, pady=4)
    dark_button(btns, text=u"A-A 읽기", command=_make_read("aa"),
                width=10, color="#2ea86e").pack(side="left", padx=3)
    dark_button(btns, text=u"B-B 읽기", command=_make_read("bb"),
                width=10, color="#2e7ea8").pack(side="left", padx=3)

    def _read_plan():
        """YS 를 평면도에서 읽는다 — 탭3 [평면읽기] 와 같은 함수."""
        _hint = None
        _pa = box.get("aa")
        try:
            if _pa and _pa.get("beam_x0") is not None:
                _hint = "{0:.0f}".format(float(_pa["beam_x0"])
                                         - float(_pa["x_min"]))
        except Exception:
            _hint = None
        val = read_plan_ys_from_cad(ls_hint=_hint)
        if val is None:
            return
        V["ys"].set("{0:.0f}".format(val))
        messagebox.showinfo(u"평면읽기 완료",
                            u"YS {0:.0f}".format(val), parent=win)

    def _pull():
        n = _sb_pull_from_tab3(V, tabvars, only_empty=False)
        messagebox.showinfo(
            u"탭3 값 가져옴",
            u"{0}개 항목을 탭3 값으로 덮어썼습니다.".format(n)
            if n else u"탭3 에서 가져올 값이 없습니다.", parent=win)

    dark_button(btns, text=u"평면읽기(YS)", command=_read_plan,
                width=12, color="#2e7ea8").pack(side="left", padx=3)
    dark_button(btns, text=u"탭3 다시 가져오기", command=_pull,
                width=15, color="#6b6b6b").pack(side="left", padx=12)
    dark_label(btns,
               text=u"※ A-A 읽기 -> 슬래브두께 / 보좌면X / 보폭 / 보춤 자동, "
                    u"LS·RS 는 비우면 보 위치로 계산, 잭은 10단위 자동",
               anchor="w").pack(side="left", padx=8)

    grid = tk.Frame(win, bg=DK_BG); grid.pack(fill="x", padx=10, pady=6)
    FIELDS = [(u"HL(최대 수평재)", "hl"), (u"YS(계단실 폭)", "ys"),
              (u"HY(Y 최대)", "hy"), (u"Y 중간재", "center"),
              (u"보 좌면 X(절대)", "beam_x0"), (u"보폭", "beam_w"),
              (u"보춤", "beam_h"), (u"슬래브 두께", "st"),
              (u"빔갭 좌", "beam_gap"), (u"빔갭 우(비우면 좌와 같음)", "beam_gap_r"),
              (u"잭(비우면 자동)", "jack_user"), (u"C-C 좌측 플라이트", "cc_left"),
              (u"LS 보 왼쪽(비우면 도면)", "ls_user"),
              (u"RS 보 오른쪽(비우면 도면)", "rs_user")]
    for n, (lab, key) in enumerate(FIELDS):
        r, c = divmod(n, 2)
        dark_label(grid, text=lab, anchor="e", width=22).grid(
            row=r, column=c * 2, sticky="e", padx=3, pady=2)
        dark_entry(grid, textvariable=V[key], width=12).grid(
            row=r, column=c * 2 + 1, sticky="w", padx=3, pady=2)

    out = tk.Text(win, height=22, width=104, bg=DK_BG3, fg=DK_FG,
                  insertbackground=DK_FG, relief="flat")
    out.pack(fill="both", expand=True, padx=10, pady=6)

    def _collect_into(b):
        for k in V:
            b[k] = V[k].get().strip()

    def _calc():
        _collect_into(box)
        txt = stair_beam_report(stair_beam_layout(box))
        out.delete("1.0", "end"); out.insert("1.0", txt)

    def _apply():
        _collect_into(box)
        L = stair_beam_layout(box)
        if not L.get("ok"):
            messagebox.showwarning(u"적용 불가", L.get("msg", u""), parent=win)
            out.delete("1.0", "end")
            out.insert("1.0", stair_beam_report(L))
            return
        box["on"] = True
        _sb_push_to_tab3(V, tabvars)
        # 창이 계산해낸 값(LS / RS / 층고 / 잭 / 보체크)까지 탭3·탭1 에 적는다.
        # 이걸 안 하면 collect() 가 "LS/YS 입력!" 에서 막는다.
        _wrote = _sb_push_derived(L, tabvars)
        _lines = [u"단면 {0} 이 '계단실+보' 모드가 되었습니다.".format(idx + 1),
                  u"",
                  u"기준 동바리 {0:.0f} / 잭 {1} / 수직재 {2}x{3}".format(
                      L["h_eff"], L["jack"],
                      len(L["aa_coords"]), len(L["bb_coords"])),
                  u""]
        if _wrote:
            _lines.append(u"다음 값을 탭3·탭1 에 썼습니다 — 그래야 삼단면/엑셀이 돕니다:")
            for _lb, _vv in _wrote:
                _lines.append(u"   {0:<14} {1}".format(_lb, _vv))
        else:
            _lines.append(u"※ 탭3 변수를 못 찾아 값을 써넣지 못했습니다. "
                          u"탭3 LS/YS 를 직접 채워주세요.")
        _lines.append(u"")
        _lines.append(u"이제 [확인] 으로 평소처럼 도면을 생성하세요.")
        print(u"[계단실/보] 탭3·탭1 기입: " +
              u", ".join(u"{0}={1}".format(a, b) for a, b in _wrote))
        out.delete("1.0", "end")
        out.insert("1.0", u"\n".join(_lines) + u"\n\n" + stair_beam_report(L))
        messagebox.showinfo(u"적용", u"\n".join(_lines), parent=win)
        win.destroy()

    def _off():
        box["on"] = False
        # 탭3 상태색을 바로 다시 판정하게 한다 (값은 그대로, 변경 알림만)
        try:
            _tv = (tabvars or {}).get("ls")
            if _tv is not None:
                _tv.set(_tv.get())
        except Exception:
            pass
        messagebox.showinfo(u"해제", u"단면 {0} 의 계단실+보 모드를 껐습니다."
                            .format(idx + 1), parent=win)
        win.destroy()

    bot = tk.Frame(win, bg=DK_BG); bot.pack(fill="x", padx=10, pady=(0, 10))
    dark_button(bot, text=u"배치 계산", command=_calc, width=12,
                color=DK_ACCENT).pack(side="left", padx=3)
    dark_button(bot, text=u"이 단면에 적용", command=_apply, width=14,
                color=DK_GREEN).pack(side="left", padx=3)
    dark_button(bot, text=u"모드 해제", command=_off, width=10,
                color=DK_ORANGE).pack(side="left", padx=3)
    dark_button(bot, text=u"닫기", command=win.destroy, width=8,
                color=DK_RED).pack(side="right", padx=3)

    _refresh_status()
    if box.get("aa"):
        _calc()
    return win


# ============================================================
# 상부 경사 (하부 평평 / 상부만 경사)
# ============================================================
# 바닥이 평탄하므로 잭은 전 구간 공통이고, 슬래브 하단 경사는
# P17 개수 + 상부재(216 단위) + 유헤드(연속 신장) 로 흡수한다.
#
# [P17 개수 가변이 안전한 이유]
#   잭이 전 구간 같으므로 수평재 레벨은 jack + i*1725 로 모든 기둥에서 일치한다.
#   P17 개수를 줄여도 격자가 어긋나지 않고, 짧은 기둥이 위에서 먼저 끊길 뿐이다.
#   따라서 하부 경사(draw_section_stair)와 동일하게 "양쪽 다 부재가 있는 레벨만
#   연결" 하면 되고, 대가는 그 기둥의 상부 미지지 길이가 늘어나는 것뿐이다.
#
#   P17 을 고정하면 base_total = 잭 + P17*n 의 자유도가 잭 폭 210mm 뿐인데
#   격자 주기는 1725 라, 층고에 따라 낙차 400 정도에서도 해가 사라진다.
#   (층고 3000~9000 전수 확인: 낙차 160 이하만 항상 가능, 최대 1670)
#   그래서 P17 은 위치별 가변으로 둔다.
#
# [유헤드 범위]
#   일반 단면은 280~400. 상부 경사에서만 450 까지 확장하고 400 초과 시 경고.
#   하부 잭(190~400)은 현행 유지 — 바닥이 평탄해 전 구간 같은 값이다.
#
# [틈(gap) 처리 — "애매하면 긴 쪽"]
#   상부재 단위 216 > 유헤드 가동폭 170 이라 도달 불가능한 46mm 틈이 주기적으로
#   생긴다. 이때는 필요치보다 긴 구성을 택한다. 짧으면 멍에가 떠서 하중이
#   전달되지 않지만, 길면 눌려서라도 지지되기 때문(안전측).

UPSLOPE_TOP_MIN    = 280.0    # 유헤드 최소 신장
UPSLOPE_TOP_MAX    = 450.0    # 유헤드 최대 신장 (상부 경사 전용 확장)
UPSLOPE_TOP_WARN   = 400.0    # 이 값을 넘으면 사용자 경고
UPSLOPE_FREE_LIMIT = 1725.0   # 최상단 수평재 ~ 유헤드 끝 미지지 허용 길이
UPSLOPE_FORM_H     = 187.0    # 슬래브 하단 ~ 유헤드 상단 (합판 12 + 장선 50 + 멍에 125)
UPSLOPE_JACK_MIN   = 190
UPSLOPE_JACK_MAX   = 400
UPSLOPE_ERR_TOL    = 1.0      # 이 값을 넘는 오차는 사용자에게 보고
UPSLOPE_FIT_TOL    = 1.0      # 이 안이면 '정확한 해' 로 본다 (도면·시공 오차)
UPSLOPE_GAP_MAX    = 46.0     # 구조적 최대 틈 = 상부재 216 - 유헤드 가동폭 170


def solve_upslope_column(rem, top_min=UPSLOPE_TOP_MIN, top_max=UPSLOPE_TOP_MAX,
                         free_limit=UPSLOPE_FREE_LIMIT, prefer_long=True):
    """
    수직재 한 개의 구성을 분해한다.

    rem : 잭 상단에서 유헤드 상단(멍에 받침면)까지 채워야 할 거리
          = 목표레벨 - jack
    반환: (n_p17, upper, top, err)
          err = (n*1725 + upper + top) - rem. 0 이면 정확, 양수면 그만큼 길게 잡음.

    우선순위(틈 우선): 틈 등급 > 긴 쪽 > 미지지 한도 내 > 유헤드 400 이하 >
              오차 작은 쪽 > P17 많은 쪽 > 유헤드 짧은 쪽

    틈 등급은 0(오차 1mm 이내) / 1(46mm 이내) / 2(그 밖) 이다. 미지지 초과는
    수평재를 더 걸면 해소되지만 틈은 하중이 전달되지 않으므로, 미지지보다
    틈을 먼저 본다. 46 은 상부재 단위 216 에서 유헤드 가동폭 170 을 뺀 값으로,
    도달 불가능한 구간의 최대 폭이다.
    """
    rem = float(rem)
    n_max = int(max(rem, 0.0) // 1725) + 1
    cands = []
    for n in range(n_max, -1, -1):
        base = n * 1725.0
        for up in [0] + list(UPPER_PARTS):
            lo = base + up + top_min
            hi = base + up + top_max
            if rem < lo - 1e-6:
                cands.append((n, up, top_min, lo - rem))
            elif rem > hi + 1e-6:
                cands.append((n, up, top_max, hi - rem))
            else:
                cands.append((n, up, rem - base - up, 0.0))

    def _key(c):
        n, up, tp, err = c
        free = up + tp
        # 틈 등급 — 최우선. 하중 전달 자체가 걸린 문제라 미지지보다 앞이다.
        if abs(err) <= UPSLOPE_FIT_TOL:
            band = 0
        elif abs(err) <= UPSLOPE_GAP_MAX:
            band = 1
        else:
            band = 2
        # 짧은 쪽(err < 0) 은 멍에가 떠서 하중이 안 걸린다. 길면 눌려서라도
        # 지지되므로 "애매하면 긴 쪽". FIT_TOL 안이면 짧아도 정확으로 본다.
        short = 0 if ((not prefer_long) or err >= -UPSLOPE_FIT_TOL) else 1
        over  = 0 if free <= free_limit + 1e-6 else 1
        warn  = 0 if tp <= UPSLOPE_TOP_WARN + 1e-6 else 1
        return (band, short, over, warn, abs(err), -n, tp)

    cands.sort(key=_key)
    return cands[0]


def _upslope_score(jack, x_ordered, head_targets):
    """잭 하나에 대한 전 구간 구성과 점수. 점수가 작을수록 좋다."""
    cols = {}
    n_err = 0; n_free = 0; n_warn = 0; sum_err = 0.0
    for x in x_ordered:
        rem = float(head_targets[x]) - float(jack)
        n, up, tp, err = solve_upslope_column(rem)
        p17top = float(jack) + n * 1725.0
        cols[x] = {"rem": rem, "n_p17": n, "upper": up, "top": tp, "err": err,
                   "free": up + tp, "jacktop": float(jack),
                   "p17top": p17top, "jjo": p17top + up,
                   "head": p17top + up + tp}
        if abs(err) > UPSLOPE_ERR_TOL:
            n_err += 1
        if up + tp > UPSLOPE_FREE_LIMIT + 1e-6:
            n_free += 1
        if tp > UPSLOPE_TOP_WARN + 1e-6:
            n_warn += 1
        sum_err += abs(err)

    # 인접 기둥이 상부재 상단 레벨을 공유하면 거기에 수평재를 걸 수 있다.
    # 그런 스팬이 많을수록 미지지가 짧아지므로 가점(= 음수로 정렬).
    n_link = 0
    for k in range(len(x_ordered) - 1):
        a = cols[x_ordered[k]]; b = cols[x_ordered[k + 1]]
        if a["upper"] > 0 and abs(a["jjo"] - b["jjo"]) < 1e-6:
            n_link += 1

    jp = 0 if 300 <= jack <= 350 else (1 if jack < 300 else 2)
    score = (n_err, n_free, n_warn, round(sum_err, 1), -n_link, jp)
    return score, cols


def solve_upslope_jack(head_targets, jack_user=None,
                       jack_min=UPSLOPE_JACK_MIN, jack_max=UPSLOPE_JACK_MAX):
    """
    전 구간 공통 잭을 고른다. 10mm 단위 우선, 해가 시원찮으면 1mm 단위 재탐색.
    반환: (jack, cols, score, fallback)
    """
    x_ordered = sorted(float(x) for x in head_targets.keys())

    if jack_user is not None:
        ju = int(jack_user)
        sc_u, cols_u = _upslope_score(ju, x_ordered, head_targets)
        if sc_u[0] == 0 and sc_u[1] == 0:
            return ju, cols_u, sc_u, False
    else:
        sc_u = None; cols_u = None; ju = None

    best = None
    for step in (10, 1):
        for jack in range(int(jack_min), int(jack_max) + 1, step):
            sc, cols = _upslope_score(jack, x_ordered, head_targets)
            if best is None or sc < best[1]:
                best = (jack, sc, cols)
        if best is not None and best[1][0] == 0 and best[1][1] == 0:
            break

    if best is None:
        return (ju if ju is not None else jack_min), (cols_u or {}), None, False

    jack, sc, cols = best
    if ju is not None and sc >= sc_u:
        return ju, cols_u, sc_u, False        # 지정값이 더 낫거나 같으면 유지
    fb = (ju is not None and jack != ju)
    if fb:
        try:
            dlog("UPSLOPE_JACK_FALLBACK", requested=ju, used=jack,
                 score_req=list(sc_u), score_used=list(sc))
        except Exception:
            pass
        print(u"[상부경사] 잭 {0}mm 로는 해가 나빠 {1}mm 로 대체했습니다.".format(ju, jack))
    return jack, cols, sc, fb


def build_upper_slope_columns(head_targets, jack_user=None):
    """
    잭 선택 + 전 위치 구성 계산.
    반환: (jack, cols)  cols[x] = {rem,n_p17,upper,top,err,free,
                                   jacktop,p17top,jjo,head}
    """
    jack, cols, score, fb = solve_upslope_jack(head_targets, jack_user=jack_user)
    rows = []
    for x in sorted(cols.keys()):
        c = cols[x]
        ok = (abs(c["err"]) <= UPSLOPE_ERR_TOL
              and c["top"] <= UPSLOPE_TOP_WARN + 1e-6
              and c["free"] <= UPSLOPE_FREE_LIMIT + 1e-6)
        rows.append([x, c["rem"], c["n_p17"], c["upper"], c["top"], c["err"],
                     c["free"], c["head"], "OK" if ok else "CHK"])
    try:
        dlog("UPSLOPE_JACK", jack=jack, score=(list(score) if score else "-"),
             fallback=("Y" if fb else "N"), n=len(cols))
        dlog_table("UPSLOPE_COLUMNS",
                   ["x", "rem", "n_p17", "upper", "top", "err",
                    "free", "head", "status"], rows)
    except Exception:
        pass
    return jack, cols


def upslope_span_links(x_ordered, cols, jack):
    """
    스팬별로 실제 수평재를 걸 수 있는 레벨 목록.

    · 잭 상단부터 min(양쪽 P17 개수) 까지의 P17 경계 — 양쪽 모두 부재가 있다.
    · 양쪽 상부재 상단 레벨이 같으면 그 레벨도 추가.
    반환: [[레벨,...], ...]  (스팬 개수 = len(x_ordered)-1)
    """
    spans = []
    for k in range(len(x_ordered) - 1):
        a = cols[x_ordered[k]]; b = cols[x_ordered[k + 1]]
        nc = min(a["n_p17"], b["n_p17"])
        lv = [float(jack) + i * 1725.0 for i in range(nc + 1)]
        if a["upper"] > 0 and abs(a["jjo"] - b["jjo"]) < 1e-6:
            lv.append(a["jjo"])
        spans.append(sorted(set(round(v, 3) for v in lv)))
    return spans


def upslope_free_lengths(x_ordered, cols, spans):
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
            _log_exc(u"upslope_free_lengths")
        _sp.append(lv)
    spans = _sp
    out = {}
    for k, x in enumerate(x_ordered):
        tops = []
        if k > 0 and spans[k - 1]:
            tops.append(max(spans[k - 1]))
        if k < len(spans) and spans[k]:
            tops.append(max(spans[k]))
        hi = max(tops) if tops else cols[x]["p17top"]
        out[x] = cols[x]["head"] - hi
    return out


def check_upper_slope(cols, free_len=None, label="", parent=None,
                      tol=UPSLOPE_ERR_TOL):
    """
    상부 구성 검증. 문제가 없으면 True, 있으면 내용을 보여주고 진행 여부를 묻는다.

    · 틈 보정      : |err| > tol  — 상부재 216 단위 때문에 못 맞춘 양
    · 유헤드 과다  : top > 400
    · 미지지 과다  : free_len > 1725 (free_len 미제공 시 상부재+유헤드로 판정)
    """
    xs = sorted(cols.keys())
    bad_gap = []; bad_top = []; bad_free = []
    for x in xs:
        c = cols[x]
        fl = (free_len.get(x, c["free"]) if free_len else c["free"])
        if abs(c["err"]) > tol:
            bad_gap.append((x, c, fl))
        if c["top"] > UPSLOPE_TOP_WARN + 1e-6:
            bad_top.append((x, c, fl))
        if fl > UPSLOPE_FREE_LIMIT + 1e-6:
            bad_free.append((x, c, fl))

    if not (bad_gap or bad_top or bad_free):
        return True

    def _blk(title, items, fmt):
        out = [title]
        for x, c, fl in items[:8]:
            out.append(fmt(x, c, fl))
        if len(items) > 8:
            out.append(u"  ... 외 {0}곳".format(len(items) - 8))
        out.append(u"")
        return out

    ns = [cols[x]["n_p17"] for x in xs]
    msg = [u"{0}: 상부 구성에 확인할 항목이 있습니다.".format(label or u"상부 경사"),
           u"P17 개수 {0}~{1}개 / 총 {2}개소".format(min(ns), max(ns), len(xs)), u""]
    if bad_gap:
        msg += _blk(u"[상부재 216 단위 틈 — 긴 쪽으로 보정]", bad_gap,
                    lambda x, c, fl: u"  x={0:.0f}  필요 {1:.1f} → 실제 {2:.1f} ({3:+.1f})".format(
                        x, c["rem"], c["rem"] + c["err"], c["err"]))
    if bad_top:
        msg += _blk(u"[유헤드 {0:.0f} 초과]".format(UPSLOPE_TOP_WARN), bad_top,
                    lambda x, c, fl: u"  x={0:.0f}  유헤드 {1:.1f}  (P17 {2}개 + 상부재 {3})".format(
                        x, c["top"], c["n_p17"], int(c["upper"])))
    if bad_free:
        msg += _blk(u"[최상단 수평재 위 미지지 {0:.0f} 초과]".format(UPSLOPE_FREE_LIMIT),
                    bad_free,
                    lambda x, c, fl: u"  x={0:.0f}  미지지 {1:.1f}  (상부재 {2} + 유헤드 {3:.1f})".format(
                        x, fl, int(c["upper"]), c["top"]))
        msg.append(u"※ 좌굴 검토가 필요할 수 있습니다.")
        msg.append(u"")
    msg.append(u"그대로 진행하시겠습니까?")

    try:
        dlog("UPSLOPE_WARN", label=label, n_gap=len(bad_gap),
             n_top=len(bad_top), n_free=len(bad_free),
             n_p17_min=min(ns), n_p17_max=max(ns))
    except Exception:
        pass
    return messagebox.askyesno(u"상부 경사 확인", u"\n".join(msg), parent=parent)


def draw_section_stair(ms, ox, oy, sec, h_coords, h_spacings, floor_levels,
                       label="A-A", brace_start="l", uhead="_uha",
                       brace_from_right=False, brace_first_side=None,
                       no_cap_coords=None, brace_map=None):
    """
    계단실 단면 도면 생성.
    수평재: 전 구간 동일 레벨 (최상부 공통 단면 기준 — 상부 upper/top 레벨 고정).
    수직재: 끝부분(상부 U헤드 sec["upper"] + 유헤드 sec["top"])은 전 구간 공통/고정.
            그 아래(잭 + 하부 U헤드 + n×P17)를 위치별로 재탐색하여
            바닥 레벨(floor_levels) 차이를 흡수한다.
    floor_levels: {x좌표(float): 바닥_레벨(mm)} — 가장 낮은 위치를 0 기준으로 함
    """
    ox = float(ox); oy = float(oy)
    jack   = sec["jack"]    # 최상부 구간 기준 잭 길이(참고용, 위치별로 재계산됨)
    n_p17  = sec["n_p17"]   # 최상부 구간 기준 P17 개수(참고용, 위치별로 재계산됨)
    upper  = sec["upper"]   # 상부 U헤드 — 전 구간 공통(고정)
    top    = sec["top"]     # 유헤드 — 전 구간 공통(고정)
    upper_name = {1507:"p_15",1291:"p_12",1079:"p_10",863:"p_08",
                  648:"p_06",432:"p_04",216:"p_02"}
    # 데크 확장 수직재: 이 X 좌표의 기둥은 jjo/유헤드를 꽂지 않는다
    _no_cap_set = set(float(c) for c in (no_cap_coords or ()))

    # 최상부(floor_rise=0) 기준 전체 길이 및 절대 레벨 (oy 기준)
    base_total = jack + n_p17 * 1725  # 최상부의 잭~P17 합 (상부upper 시작점)
    jjo_y_abs  = base_total + upper    # 상부 U헤드 끝 = jjo 위치(공통, 전 구간 동일)
    uha_y_abs  = jjo_y_abs + top        # 유헤드 끝(공통)

    # ── 수직재 (상부 끝부분 공통 고정 + 하단 jack/하부upper/n_p17 위치별 재분해) ──
    # 가새/수평재 판단에 쓸 위치별 n_local을 미리 계산
    n_local_by_x = {}
    jacktop_by_x = {}
    _comp_rows = []
    for x in h_coords:
        xf = float(x)
        fr = floor_levels.get(xf, 0.0)
        rem = base_total - fr
        _jl, _ul, nl, _err = solve_stair_jack_composition(rem)
        n_local_by_x[xf] = nl
        # 잭 상단(= 첫 표준부재 시작점) 절대 레벨.
        # fr + _jl 과 같지만, base_total - n*1725 - upper 로 두면 바닥 레벨의
        # 소수점 오차가 섞이지 않아 가새 높이가 정확히 떨어진다.
        jacktop_by_x[xf] = base_total - nl * 1725 - _ul
        _comp_rows.append([xf, fr, rem, _jl, _ul, nl, _err,
                           _jl + _ul + nl * 1725 + upper + top,
                           "OK" if (190 <= _jl <= 400 and _err == 0) else "WARN"])

    dlog("SECSTAIR_HEADER", label=label, base_total=base_total,
         jjo_y=jjo_y_abs, uha_y=uha_y_abs,
         upper_common=upper, top_common=top,
         sec_jack=jack, sec_n_p17=n_p17,
         h_coords=list(h_coords), h_spacings=list(h_spacings))
    dlog_table("SECSTAIR_COMPOSITION",
               ["x", "floor_rise", "remaining", "jack", "upper_local",
                "n_p17_local", "err", "total_from_floor", "status"],
               _comp_rows)

    for x in h_coords:
        xf = float(x)
        floor_rise = floor_levels.get(xf, 0.0)
        col_x = ox + x
        base_y = oy + floor_rise  # 그 위치의 실제 바닥(잭 받침) Y좌표

        # 바닥에서 base_total(상부upper 시작점)까지 채워야 할 거리
        remaining = base_total - floor_rise
        jack_local, upper_local, n_local, err = solve_stair_jack_composition(remaining)

        insert_block(ms, "_jb", col_x, base_y)
        insert_block(ms, "p_02v", col_x, base_y + jack_local)
        cy = base_y + jack_local
        if upper_local > 0:
            insert_block(ms, upper_name.get(upper_local, "p_17"), col_x, cy)
        cy += upper_local
        for i in range(n_local):
            insert_block(ms, "p_17", col_x, cy + i * 1725)
        cy += n_local * 1725
        # cy == oy_base + base_total - floor_rise + floor_rise == base_total 위치(공통 지점)

        # 상부 끝부분(상부upper + jjo + 유헤드)은 전 구간 공통, 절대 레벨로 고정
        if upper > 0:
            insert_block(ms, upper_name.get(upper, "p_17"), col_x, oy + base_total)
        # 데크 확장 수직재(보 양옆)는 형틀에 닿지 않는 보조 지지대라 머리가 없다
        if xf not in _no_cap_set:
            insert_block(ms, "jjo", col_x, oy + jjo_y_abs)
            insert_block(ms, uhead, col_x, oy + uha_y_abs)

    # ── 수평재: 각 span마다, 그 레벨에 양쪽 수직재 모두 P17 부재가 실제로
    #            존재할 때만 연결한다. P17 레벨은 "위(jjo 쪽)에서부터 i번째"로
    #            카운트한다 — 모든 수직재의 P17은 항상 base_total에서 끝나고
    #            아래로 내려갈수록(n_local이 작을수록) 일찍 끊기기 때문에,
    #            절대좌표가 아니라 "위에서부터의 순서"로 비교해야 정확히 맞는다.
    #            상부 upper 레벨(jjo 바로 아래)과 jjo 레벨 자체는 전 구간
    #            공통이므로 항상 그린다. ──
    n_spans = len(h_coords) - 1
    max_n_local = max(n_local_by_x.values()) if n_local_by_x else 0

    for i in range(-1, max_n_local):
        # 위에서부터 i번째 P17 블록 경계의 절대 레벨(oy 기준)
        # i=-1: base_total 자체(jjo 바로 아래, 맨 위 P17의 윗면)
        # i=0..: base_total - (i+1)*1725 (그 아래 경계들)
        lvl_abs = base_total - (i + 1) * 1725
        for x_idx in range(n_spans):
            x_left  = float(h_coords[x_idx])
            x_right = float(h_coords[x_idx + 1])
            nl_left  = n_local_by_x.get(x_left, 0)
            nl_right = n_local_by_x.get(x_right, 0)
            left_ok  = (nl_left  - 1 - i) >= 0
            right_ok = (nl_right - 1 - i) >= 0
            if left_ok and right_ok:
                h_sp = h_spacings[x_idx] if x_idx < len(h_spacings) else h_spacings[-1]
                insert_block(ms, get_h_block_name_section(h_sp), ox + x_left, oy + lvl_abs)

    # 상부 upper 레벨(jjo 바로 아래, base_total+upper 지점)은 전 구간 공통이므로 항상 연결
    if upper > 0:
        for x_idx in range(n_spans):
            x_left = float(h_coords[x_idx])
            h_sp = h_spacings[x_idx] if x_idx < len(h_spacings) else h_spacings[-1]
            insert_block(ms, get_h_block_name_section(h_sp), ox + x_left, oy + base_total + upper)

    # ── 가새: 각 위치별 P17 보유 절대 레벨 범위를 구하고, 가새가 걸치는
    #         양쪽 수직재 모두에 해당 레벨의 P17이 존재할 때만 배치 ──
    # P17 절대 레벨 범위: [base_total - n_local*1725, base_total) (위치마다 다름)
    brace_offset = 130.25
    def get_first_side():
        if brace_start in ("l", "left"): return "l"
        return "r"
    def get_brace_side(side_idx, first_side):
        # brace_map 이 오면 그대로 따른다(데크: 양 끝 고정 + 가운데 %4).
        # 평면도(draw_plan_deck)와 같은 리스트를 쓰므로 어긋나지 않는다.
        if brace_map is not None:
            return brace_map[side_idx] if side_idx < len(brace_map) else None
        if first_side == "l":
            return "l" if side_idx % 4 == 0 else ("r" if side_idx % 4 == 2 else None)
        return "r" if side_idx % 4 == 0 else ("l" if side_idx % 4 == 2 else None)
    first_side = get_first_side()
    if brace_from_right:
        first_side = "r"
    # brace_from_right 는 "어느 끝에서부터 %4 를 세는가"이고, 첫 가새가 좌인지
    # 우인지는 별개다. 보 있는 단면의 좌측 슬래브 그룹처럼 "보쪽 끝에서부터
    # 세되 첫 가새는 l" 인 조합을 표현하기 위해 명시 지정을 허용한다.
    if brace_first_side in ("l", "r"):
        first_side = brace_first_side

    # Y방향(B-B)에서 스팬이 2개뿐이면 가새가 한 곳에만 들어가므로
    # 더 긴 수평재 쪽으로 잡는다. A-A / C-C 는 기존 규칙 그대로.
    _rev_idx = brace_from_right
    if (label == "B-B" and n_spans == 2 and len(h_spacings) >= 2
            and h_spacings[0] != h_spacings[1]):
        _rev_idx = (h_spacings[1] > h_spacings[0])

    def _sidx(x_idx):
        """가새 %4 패턴의 기준 스팬. 계단실은 동바리가 가장 높은 쪽
        (바닥이 가장 낮은 쪽) 끝 스팬에서부터 안쪽으로 센다.
        B-B 에서 스팬이 2개면 더 긴 수평재 쪽이 기준이 된다."""
        return (n_spans - 1 - x_idx) if _rev_idx else x_idx

    for i in range(max_n_local):
        # 이 P17 레벨의 절대 구간: [base_total - (i+1)*1725, base_total - i*1725]
        lvl_lo = base_total - (i + 1) * 1725
        v_base = oy + lvl_lo
        for x_idx in range(n_spans):
            x_left  = float(h_coords[x_idx])
            x_right = float(h_coords[x_idx + 1])
            # 양쪽 수직재 모두 이 레벨에 P17을 가지고 있는지 확인
            nl_left  = n_local_by_x.get(x_left, 0)
            nl_right = n_local_by_x.get(x_right, 0)
            level_idx_from_top_left  = nl_left - 1 - i   # 위에서부터 i번째가 존재하는지
            level_idx_from_top_right = nl_right - 1 - i
            if level_idx_from_top_left < 0 or level_idx_from_top_right < 0:
                continue
            h_sp = h_spacings[x_idx] if x_idx < len(h_spacings) else h_spacings[-1]
            if h_sp not in BRACE_H: continue
            side = get_brace_side(_sidx(x_idx), first_side)
            if side:
                bname = get_brace_name(1725, h_sp, side)
                if bname:
                    insert_block(ms, bname, ox + x_left + brace_offset, v_base)
                    _SECSTAIR_BRACES.append((ox + x_left + brace_offset, v_base))
    # ── 하부 가변 구간 연결 ──
    # 위 루프는 "모든 수직재가 공통으로 P17 노드를 갖는 레벨"만 연결하므로,
    # 그보다 아래(각 수직재의 잭 상단 = 첫 표준부재 시작점)는 비어 있었다.
    # 인접 두 수직재의 잭 상단 중 "높은 쪽" 레벨에서 수평재를 건다.
    #   - 낮은 쪽 수직재는 그 높이에서 부재가 이어지므로 클램프 가능
    #   - 양쪽 레벨이 같으면 기존 표준 블록(_H12/_H09/_H06)
    #   - 다르면 스팬 길이에 맞는 별도 블록(_H1219/_H914/_H609)
    # 가새는 (연결레벨 → 공통 노드 레벨) 높이가 BRACE_V 에 있을 때만 넣는다.
    for x_idx in range(n_spans):
        x_left  = float(h_coords[x_idx])
        x_right = float(h_coords[x_idx + 1])
        jt_l = jacktop_by_x.get(x_left)
        jt_r = jacktop_by_x.get(x_right)
        if jt_l is None or jt_r is None:
            continue
        nl_l = n_local_by_x.get(x_left, 0)
        nl_r = n_local_by_x.get(x_right, 0)
        lowest_common = base_total - min(nl_l, nl_r) * 1725
        y_conn = max(jt_l, jt_r)
        if y_conn >= lowest_common - 1e-6:
            continue  # 이미 공통 레벨 루프에서 연결된 구간

        h_sp = h_spacings[x_idx] if x_idx < len(h_spacings) else h_spacings[-1]
        if abs(jt_l - jt_r) < 1e-6:
            _blk = get_h_block_name_section(h_sp)      # 같은 높이 → 표준 블록
        else:
            _blk = "_H{0}".format(int(h_sp))           # 다른 높이 → 길이별 블록
        insert_block(ms, _blk, ox + x_left, oy + y_conn)

        _vh = int(round(lowest_common - y_conn))
        _bn = None
        if _vh in BRACE_V and h_sp in BRACE_H:
            _side = get_brace_side(_sidx(x_idx), first_side)
            if _side:
                _bn = get_brace_name(_vh, h_sp, _side)
                if _bn:
                    insert_block(ms, _bn, ox + x_left + brace_offset, oy + y_conn)
                    _SECSTAIR_BRACES.append((ox + x_left + brace_offset, oy + y_conn))
        try:
            dlog("SECSTAIR_LOWER_LINK", label=label, x_left=x_left, span=h_sp,
                 jacktop_left=jt_l, jacktop_right=jt_r, y_conn=y_conn,
                 block=_blk, brace_h=_vh, brace=(_bn if _bn else "-"))
        except Exception:
            pass

    # ── 상부 upper 레벨 가새 ──
    # 상부 U헤드(upper)는 전 구간 공통/고정이라 모든 수직재에 반드시 존재한다.
    # 따라서 P17 레벨과 동일한 좌우 규칙으로 가새를 넣어도 안전하다.
    # (기존에는 "부재 존재가 보장되지 않는다"는 이유로 통째로 생략되어 있었음)
    if upper in BRACE_V and upper > 0:
        for x_idx in range(n_spans):
            h_sp = h_spacings[x_idx] if x_idx < len(h_spacings) else h_spacings[-1]
            if h_sp not in BRACE_H:
                continue
            _side_u = get_brace_side(_sidx(x_idx), first_side)
            if not _side_u:
                continue
            _bn_u = get_brace_name(upper, h_sp, _side_u)
            if _bn_u:
                insert_block(ms, _bn_u,
                             ox + float(h_coords[x_idx]) + brace_offset,
                             oy + base_total)
                _SECSTAIR_BRACES.append((ox + float(h_coords[x_idx]) + brace_offset,
                                         oy + base_total))
        try:
            dlog("SECSTAIR_UPPER_BRACE", label=label, upper=upper,
                 level=base_total, n_spans=n_spans)
        except Exception:
            pass


def draw_dims_section_stair(ms, ox, oy, gap, coords, spacings, length, h, st, sec,
                            stair_R, stair_N, offset=0.0, floor_levels=None):
    """계단실 A-A/B-B 단면 치수 (수직 방향: 가장 높은 구간 기준).
    offset(stair_aa_offset/stair_bb_offset)만큼 실제 외곽선/부재가 위로 이동해
    그려지므로, 치수선(특히 층고선)도 동일하게 oy를 offset만큼 올리고 높이를
    그만큼 줄여서 그려야 실제 그림 범위와 어긋나지 않는다. (기존에는 치수선만
    offset 없는 원래 위치에 그려져, 실제 외곽선/부재보다 아래로 처져 보였음)"""
    # 수직 치수는 이 단면에서 가장 높은 수직재 기준 (기준 동바리가 없는 단면 대비)
    # 오프셋은 floor_levels 에 이미 들어 있다 -> 기준 바닥(oy) 에서 '가장 높은 수직재'
    # 구성으로 그린다 (C-C 와 같은 방식). 예전: oy 를 오프셋만큼 올리고 기준 구성을
    # 그대로 쌓아 슬래브를 넘어가고 글자가 겹쳤다.
    if floor_levels:
        _col = section_dims_col(floor_levels, coords, sec)
        draw_dims_section(ms, ox, oy, gap, coords, spacings, length, h, st, sec, col=_col)
        return
    _col = section_dims_col(floor_levels, coords, sec, offset=offset)
    draw_dims_section(ms, ox, oy + offset, gap, coords, spacings, length, h - offset, st, sec,
                      col=_col)

def stair_landing_center(prof):
    """
    계단 프로파일에서 계단참(가장 긴 수평 구간)의 중앙 지역 X(0~width)를 반환.
    되꺾임 계단에서 두 플라이트가 실제로 슬래브로 이어지는 구간이라,
    C-C(Y방향) 단면을 자를 기본 위치가 된다. 실패 시 None.
    """
    if not prof or not prof.get("seg"):
        return None
    a, b, y = max(prof["seg"], key=lambda s: (s[1] - s[0]))
    return (a + b) / 2.0 - prof["x_min"]


def draw_stair_markers(ms, ox, oy, ls, ys, label_a="A", label_b="B", label_c="C",
                       cc_x=None):
    """계단실 3단면 절단선 블록. cc_x 를 주면 C-C 선을 그 X 에 그린다."""
    ox = float(ox); oy = float(oy); ls = float(ls); ys = float(ys)
    # A-A선 (X방향, 높은 구간)
    y_aa = oy + ys * 0.75
    draw_line(ms, ox - 300, y_aa, ox + ls + 300, y_aa)
    insert_block(ms, "end-A", ox - 300, y_aa)
    insert_block(ms, "A-A",   ox + ls + 300, y_aa)
    # B-B선 (X방향, 리턴 플라이트) — 시작 end-A / 끝 B-B-T
    y_bb = oy + ys * 0.25
    draw_line(ms, ox - 300, y_bb, ox + ls + 300, y_bb)
    insert_block(ms, "end-A", ox - 300, y_bb)
    insert_block(ms, "B-B-T", ox + ls + 300, y_bb)
    # C-C선 (Y방향) — 시작 end-B / 끝 C-C
    # (기존에는 C-C 절단선인데 B-B 블록이 들어가 있었음)
    # C-C 절단선은 실제로 단면을 뽑은 X 와 같은 자리에 그려야 한다.
    # (cc_x 가 없으면 예전처럼 70% 지점)
    x_cc = ox + (float(cc_x) if cc_x is not None else ls * 0.7)
    draw_line(ms, x_cc, oy - 300, x_cc, oy + ys + 300)
    insert_block(ms, "end-B", x_cc, oy - 300)
    insert_block(ms, "C-C",   x_cc, oy + ys + 300)

def get_coords_stair(ls, max_hl, stair_T, stair_dir):
    """
    계단실 X방향(계단 진행방향) 수직재 좌표 계산.
    낮은 쪽(계단 시작점) gap은 계단참 폭의 절반(stair_T/2)으로 고정.
    높은 쪽(올라가는 방향, 끝점)만 calc_spacing_one_dir로 여유치를 계산.

    stair_dir="LR": x=0(좌측)이 낮은 쪽 → 좌측 gap=stair_T/2 고정, 우측 gap 계산
    stair_dir="RL": x=ls(우측)가 낮은 쪽 → 우측 gap=stair_T/2 고정, 좌측 gap 계산

    반환: (low_gap, high_gap, coords, spacings)
          coords: 0(좌측 끝)부터 ls(우측 끝)까지 절대 X좌표, 오름차순
          spacings: coords 사이 간격 리스트 (좌→우 순서, 화면표시용)
    """
    ls = float(ls); stair_T = float(stair_T)
    # 시작점(계단참 중앙) 여유 = stair_T/2 고정.
    # 주의: LS 에는 계단실 "전체 폭"을 넣어야 한다. 이미 stair_T/2 를 뺀 값을
    # 넣으면 여기서 한 번 더 빠져 배치가 어긋난다(609가 끼는 원인이었음).
    low_gap = stair_T / 2.0
    calc_length = ls - low_gap
    result = calc_spacing_one_dir(calc_length, max_hl)
    if result is None:
        return None, None, None, None
    high_gap, spacings_from_low = result  # spacings: 낮은쪽→높은쪽 순서

    if stair_dir == "LR":
        # 좌측(0)이 낮은 쪽: low_gap 고정, spacings_from_low 그대로(좌→우), high_gap이 우측 끝
        coords = [low_gap]
        pos = low_gap
        for sp in spacings_from_low:
            pos += sp
            coords.append(pos)
        spacings_display = list(spacings_from_low)
    else:
        # 우측(ls)이 낮은 쪽: low_gap이 우측 끝 고정, spacings_from_low는 우→좌 순서이므로
        # 화면표시(좌→우)를 위해 뒤집고, 좌측 끝이 high_gap이 됨
        coords = [high_gap]
        pos = high_gap
        for sp in reversed(spacings_from_low):
            pos += sp
            coords.append(pos)
        spacings_display = list(reversed(spacings_from_low))

    return low_gap, high_gap, coords, spacings_display


def stair_center_value(raw, default=305):
    """
    계단실 Y방향 중간 수평재 길이. 유저 지정값을 그대로 쓴다.

    표준 부재(305/609/914/1219)는 _H03/_H06/_H09/_H12 블록을 쓰고,
    그 외 길이(400, 500 등)는 _H{길이} 블록을 쓴다 — 도면에 해당 블록이
    있어야 한다. 값이 비었거나 숫자가 아니거나 범위를 벗어나면 기본값(305).
    """
    try:
        v = int(round(float(str(raw).strip())))
    except Exception:
        return int(default)
    if v < 100 or v > 1219:
        print(u"[계단실] 중간 수평재 {0} 은 범위(100~1219)를 벗어납니다. "
              u"{1} 로 진행합니다.".format(raw, int(default)))
        return int(default)
    return v


# 계단실 Y 에서 609 를 반복할 때의 끝단 여유 상한.
# 기본 규칙(check_gap)은 "부재의 절반 이하" 라 609 면 304.5 까지인데,
# 대칭 배치라 자유도가 n 하나뿐이어서 쓸 수 있는 YS 가 너무 좁아진다.
# 여기서만 올린다. 끝단 캔틸레버가 그만큼 길어지는 것을 감수한 값이다.
STAIR_Y_609_GAP_MAX = 400.0


def _stair_y_gap_ok(gap, sp):
    """
    계단실 Y 전용 끝단 여유 판정.
    609 반복일 때만 상한을 STAIR_Y_609_GAP_MAX 로 올리고, 914/1219 는
    기존 check_gap 그대로다. check_gap 자체는 X 방향·일반 단면·보 단면이
    모두 쓰므로 건드리지 않는다.
    """
    if gap < 200:
        return False
    if int(sp) == 609:
        return gap <= STAIR_Y_609_GAP_MAX + 1e-6
    return check_gap(gap, sp)


def calc_spacing_stair_y(ys, max_hy, center=305):
    """
    계단실 Y방향(계단 폭방향, B-B) 수평재 간격 계산.
    X방향과 달리 중심에 중간 수평재(center)가 하나 들어가고, 그 좌우로 914 또는
    1219(HY 이하 중 가장 큰 값 하나)를 대칭으로 n개씩 반복 배치. 양끝 여유(gap)는
    기존 규칙(check_gap: 200 이상, 부재 절반 이하)을 그대로 적용한다.

    center 는 유저 지정값(기본 305)이다. 지정한 값으로 조건을 만족하는 n 이
    없으면 다른 값을 자동으로 찾지 않고 None 을 돌려준다.

    반환 형식은 calc_spacing()과 동일: (gap, spacings) — spacings는 낮은쪽→
    높은쪽 순서이며 정중앙에 center 가 정확히 하나 포함된다.
    실패(조건을 만족하는 n이 없거나 YS가 center 보다 작음) 시 None.
    """
    ys = float(ys); max_hy = int(max_hy); center = int(center)
    # [수정] 609 를 후보에 넣는다. X 방향은 원래 609 를 쓰는데 계단실 Y 만
    # 914/1219 로 막혀 있어서 HY=609 가 통째로 실패했다.
    sp_candidates = [c for c in (1219, 914, 609) if c <= max_hy]
    if not sp_candidates:
        return None
    sp = sp_candidates[0]
    half = (ys - float(center)) / 2.0
    if half < 0:
        return None
    max_n = int(half // sp)
    for n in range(max_n, -1, -1):
        gap = half - n * sp
        if _stair_y_gap_ok(gap, sp):
            spacings = [sp] * n + [center] + [sp] * n
            return gap, spacings
    # 가장 큰 간격만으로 안 되면 섞어서 (일반 배치 calc_spacing 과 같은 순서, 좌우 대칭)
    return _stair_y_mixed(half, sp_candidates, center)


def _stair_y_mixed(half, sp_candidates, center):
    """
    계단실 Y 대칭 배치 확장 탐색. half = (YS - center) / 2 (한쪽 길이).
    큰 간격(main) n개 + 바깥쪽에 작은 간격(sub: 더 작은 간격 또는 305) k개(1 ~ 3) 를
    한쪽에 두고 반대쪽은 거울.
      한쪽(바깥 -> 중심) = [sub]*k + [main]*n
    main 을 큰 것부터, main 마다 '순수 main' -> 'main + sub' 순.
    양끝 여유는 _stair_y_gap_ok(gap, main). 못 찾으면 None.
    """
    for mi, main in enumerate(sp_candidates):
        max_n = int(half // main)
        if mi > 0:
            for n in range(max_n, -1, -1):
                gap = half - n * main
                if _stair_y_gap_ok(gap, main):
                    side = [main] * n
                    return gap, side + [center] + side[::-1]
        # 작은 간격 후보: HY 이하의 더 작은 간격 + 305 (일반 X 배치처럼 채움용)
        for sub in [c for c in sp_candidates if c < main] + ([305] if main > 305 else []):
            for n in range(max_n, 0, -1):
                for k in range(1, 4):
                    gap = half - n * main - k * sub
                    if gap < 0:
                        break
                    if _stair_y_gap_ok(gap, main):
                        side = [sub] * k + [main] * n
                        return gap, side + [center] + side[::-1]
    # 마지막 수단: 조건을 맞추는 조합이 없는 YS (609 / 914 / 305 가 거의 305 배수라 생기는 띠).
    #   끝 여유가 가장 작은 조합(200 이상) + 10mm 안쪽 조합 중 부재가 가장 적은 것.
    #   (예전: 305 만으로 촘촘하게 -> YS 7401 / HY 914 에서 21 @ 305. 그 여유 498 은
    #    914 x 3 + 305 (여유 501) 와 같으므로 부재가 적은 쪽을 쓴다.)
    pool = list(sp_candidates) + ([305] if 305 not in sp_candidates else [])
    cands = []
    for main in pool:
        for n in range(int(half // main), -1, -1):
            for sub in [None] + [c for c in pool if c < main]:
                for k in ([0] if sub is None else (1, 2, 3)):
                    if n == 0 and k == 0:
                        continue
                    gap = half - n * main - (k * sub if sub else 0)
                    if gap >= 200:
                        cands.append((gap, n + k, ([sub] * k if sub else []) + [main] * n))
    if cands:
        g0 = min(c[0] for c in cands)
        # 가장 작은 여유 + 10mm 안이면 같은 수준으로 보고, 부재가 적은 것 -> 여유가 작은 것
        pick = min([c for c in cands if c[0] <= g0 + 10.0], key=lambda c: (c[1], c[0]))
        side = pick[2]
        return pick[0], side + [center] + side[::-1]
    return None


def get_coords_stair_y(ys, max_hy, center=305):
    """calc_spacing_stair_y 결과를 get_coords()와 동일한 (gap, coords) 형태로 변환."""
    result = calc_spacing_stair_y(ys, max_hy, center=center)
    if result is None:
        return None, None
    gap, spacings = result
    coords = [gap]
    pos = gap
    for sp in spacings:
        pos += sp
        coords.append(pos)
    return gap, coords


def draw_dongbari_stair(ms, ox, oy, db, mgt_path, dan_idx=None):
    """
    계단실 모드 도면 생성.
    단면 3개:
      A-A: X방향, 계단을 따라가는 동바리 (수평재 수평 고정, 수직재 하단이
           계단 형상을 따라 단마다 짧아짐 — 한 장 안에 계단 전체 표현)
      B-B: X방향, A-A와 다른 Y위치(앞/뒤)의 동일 방식 단면
      C-C: Y방향, A-A의 가장 높은 구간 위치 기준 (균일 높이)
    """
    ls   = float(db["ls"]);  hl  = float(db["hl"])
    ys   = float(db["ys"]);  hy  = float(db["hy"])
    h    = float(db["h"]);   st  = float(db["st"])
    stair_R   = float(db.get("stair_R", 175))
    stair_T   = float(db.get("stair_T", 260))
    stair_N   = int(db.get("stair_N", 10))
    stair_dir = db.get("stair_dir", "LR")
    # Y방향 중간 수평재 — 유저 지정(기본 305)
    stair_center = stair_center_value(db.get("stair_center", 305))
    # 실측 오프셋(mm): 탭3 "A-A읽기"/"B-B오프셋읽기" 버튼으로 도면에서 직접 읽거나
    # 사용자가 수동 입력. 꺾인/회전형 계단은 A-A·B-B가 서로 다른 절대 높이에
    # 위치하므로(예: 8단×175 2개 플라이트 = 전체 낙차 2800인 경우 한쪽은 보통
    # 다른쪽보다 총 낙차/2만큼 떠 있음), 방향 반전만으로는 부족하고 이 오프셋을
    # floor_levels에 실제로 더해줘야 한다.
    stair_aa_offset = float(db.get("stair_aa_offset", 0) or 0)
    stair_bb_offset = float(db.get("stair_bb_offset", 0) or 0)
    jack_user_raw = db.get("jack_user")
    _jack_user = int(jack_user_raw) if jack_user_raw else None

    # 계단 전체 높이차 (최저점 기준 최고점까지)
    total_rise = stair_R * stair_N

    # ── [프로파일 우선] 도면에서 읽은 실측 외곽선이 있으면 그것을 진실로 삼는다.
    #    LS(전체 폭), T, R, 단수, 진행방향을 모두 프로파일에서 다시 뽑는다.
    _prof_aa = stair_profile_normalize(db.get("stair_profile_aa"))
    _prof_bb = stair_profile_normalize(db.get("stair_profile_bb"))
    _stair_shift = 0.0     # 기준 바닥 보정량 (아래 floor_levels 뒤에서 계산)
    _base_y = None
    if _prof_aa or _prof_bb:
        _ys_cand = [p["y_min"] for p in (_prof_aa, _prof_bb) if p]
        _base_y = min(_ys_cand)
        _ref = _prof_aa if _prof_aa else _prof_bb
        ls = float(_ref["width"])
        if _ref["T"]:
            stair_T = float(_ref["T"])
        if _ref["R"]:
            stair_R = float(_ref["R"])
        stair_N = int(_ref["N"]) if _ref["N"] else stair_N
        # 동바리는 바닥이 가장 낮은 쪽이 가장 높다. rise_dir="R"이면 X가 커질수록
        # 바닥이 높아지므로 낮은 쪽(=시작점)은 X=0 → 기존 정의의 "LR".
        stair_dir = "LR" if _ref["rise_dir"] == "R" else "RL"
        total_rise = (_ref["y_max"] - _ref["y_min"])
        # 상부 슬래브선을 함께 읽었으면 층고/슬래브두께를 실측값으로 대체한다.
        # 층고는 전역 최저 바닥(_base_y) 기준으로 다시 계산해야 A-A/B-B 가
        # 같은 기준을 쓴다.
        _slab_top = None
        for _pp in (_prof_aa, _prof_bb):
            if _pp and _pp.get("slab_top") is not None:
                _slab_top = (_pp["slab_top"] if _slab_top is None
                             else max(_slab_top, _pp["slab_top"]))
                if _pp.get("slab_t"):
                    st = float(_pp["slab_t"])
        if _slab_top is not None:
            _h_meas = float(_slab_top) - float(_base_y)
            if abs(_h_meas - h) > 1.0:
                print(u"[계단실] 층고 실측 {0:.1f} (입력 {1:.1f}) - 실측값으로 진행합니다."
                      .format(_h_meas, h))
            h = _h_meas
            try:
                dlog("STAIR_TOP_APPLY", slab_top=_slab_top, base_y=_base_y,
                     h_measured=_h_meas, st=st)
            except Exception:
                pass
        try:
            dlog("STAIR_PROFILE_APPLY", ls=ls, stair_T=stair_T, stair_R=stair_R,
                 stair_N=stair_N, stair_dir=stair_dir, base_y=_base_y,
                 total_rise=total_rise,
                 aa=("Y" if _prof_aa else "N"), bb=("Y" if _prof_bb else "N"))
        except Exception:
            pass

    # ── 수평재 배치 계산 ──
    # X방향(계단 진행방향): 낮은쪽 gap=stair_T/2 고정, 높은쪽만 여유치 계산
    aa_low_gap, aa_high_gap, aa_coords, aa_spacings = get_coords_stair(
        ls, hl, stair_T, stair_dir)
    # Y방향(측면, 계단 진행방향과 무관): 중심 305 고정 + 좌우 대칭 914/1219 반복 규칙
    bb_gap, bb_coords = get_coords_stair_y(ys, hy, center=stair_center)
    _, bb_spacings    = calc_spacing_stair_y(ys, hy, center=stair_center) or (None, None)
    dlog_section("STAIR dan_idx={0}".format(dan_idx))
    dlog("STAIR_INPUT", ls=ls, hl=hl, ys=ys, hy=hy, h=h, st=st,
         stair_R=stair_R, stair_T=stair_T, stair_N=stair_N, stair_dir=stair_dir,
         aa_offset=stair_aa_offset, bb_offset=stair_bb_offset,
         jack_user=_jack_user, total_rise=total_rise)
    dlog("STAIR_X_RESULT", low_gap=aa_low_gap, high_gap=aa_high_gap,
         coords=aa_coords, spacings=aa_spacings,
         sum_check=((aa_coords[-1] + aa_high_gap) if aa_coords else None))
    dlog("STAIR_Y_RESULT", gap=bb_gap, coords=bb_coords, spacings=bb_spacings,
         sum_check=((bb_coords[-1] + bb_gap) if bb_coords else None))

    if None in [aa_coords, bb_coords]:
        # 조용히 건너뛰지 않고 사유를 알린다
        _why = []
        if aa_coords is None:
            _why.append(u"X(계단 방향) 배치 실패 - LS {0:.0f} / HL {1:.0f}".format(ls, hl))
        if bb_coords is None:
            _why.append(u"Y(폭 방향) 배치 실패 - YS {0:.0f} / HY {1:.0f} / 중간재 {2}".format(
                ys, hy, stair_center))
        print(u"[계단실] {0}번 단면 도면 건너뜀: {1}".format(dan_idx or u"?", u", ".join(_why)))
        try:
            messagebox.showwarning(
                u"도면 생성 건너뜀",
                u"{0}번 계단실 단면: 수평재 배치를 찾지 못해 도면 / MGT 를 만들지 않았습니다.\n\n"
                u"{1}\n\nYS / HY 또는 중간재 값을 확인하세요.".format(
                    dan_idx or u"?", u"\n".join(_why)))
        except Exception:
            pass
        dlog("STAIR_ABORT", reason="coords_none",
             aa_ok=(aa_coords is not None), bb_ok=(bb_coords is not None))
        return 0
    # [수정] draw_plan / draw_dims_section 은 이 값을 "좌측 시작 여유"로 쓴다.
    # aa_low_gap 은 계단 낮은쪽(RL이면 우측) 여유라서, RL에서 수평재와 치수선이
    # 좌측으로 (high_gap - low_gap) 만큼 밀려 그려졌다. 실제 좌측 첫 수직재
    # 위치인 aa_coords[0] 을 넘긴다. (LR 에서는 coords[0] == low_gap 로 동일)
    aa_gap = float(aa_coords[0])

    # ── 공통 단면: 가장 높은 구간(=최고 층고 h) 기준으로 jack/P17/upper 확정 ──
    # 수평재는 이 레벨(절대 oy+jack ~ oy+jack+n_p17*1725+upper)로 전 구간 고정.
    sec_high = calc_stair_section(h, st, jack_user=_jack_user)
    if sec_high is None:
        dlog("STAIR_ABORT", reason="sec_high_none", h=h, st=st, jack_user=_jack_user)
        return 0
    dlog("STAIR_SEC_HIGH", real_h=(h - st - 187), jack=sec_high["jack"],
         n_p17=sec_high["n_p17"], upper=sec_high["upper"], top=sec_high["top"],
         sum_check=(sec_high["jack"] + sec_high["n_p17"] * 1725
                    + sec_high["upper"] + sec_high["top"]))

    # ── A-A: 각 수직재 위치별 바닥 레벨 ──
    if _prof_aa is not None:
        floor_levels_aa = stair_floor_levels_from_profile(_prof_aa, aa_coords, _base_y, label="AA")
    else:
        floor_levels_aa = calc_stair_floor_levels(
            stair_R, stair_N, stair_T, stair_dir, aa_coords, aa_spacings)
        if stair_aa_offset:
            floor_levels_aa = {x: v + stair_aa_offset for x, v in floor_levels_aa.items()}

    # ── B-B: 꺾인(180도 되꺾임)/회전형 계단의 "리턴 플라이트"를 표현.
    #         A-A와 반대 방향(stair_dir_bb)으로 올라가는 별도 계단이며, 실측
    #         오프셋(stair_bb_offset)만큼 절대 높이가 A-A와 다르다.
    stair_dir_bb = "RL" if stair_dir == "LR" else "LR"
    # B-B 를 안 읽었고 오프셋도 0 이면: A-A 계단이 끝나는 계단참에서 시작해
    # 반대 방향으로 오르는 계단으로 본다 (예전: 같은 높이에서 방향만 반대).
    _bb_auto = False
    if _prof_bb is None and not stair_bb_offset and STAIR_BB_AUTO_RISE:
        if _prof_aa is not None:
            stair_bb_offset = float(_prof_aa["y_max"]) - float(_base_y)
        else:
            stair_bb_offset = float(stair_R) * float(stair_N)
        _bb_auto = stair_bb_offset > 0
        if _bb_auto:
            print(u"[계단실] B-B 미읽음 - A-A 계단 끝(+{0:.0f}) 에서 반대 방향으로 오르는 "
                  u"계단으로 그립니다. 실제와 다르면 B-B 를 읽거나 B-B 오프셋을 넣으세요."
                  .format(stair_bb_offset))
    if _prof_bb is not None:
        floor_levels_bb = stair_floor_levels_from_profile(_prof_bb, aa_coords, _base_y, label="BB")
    else:
        floor_levels_bb = calc_stair_floor_levels(
            stair_R, stair_N, stair_T, stair_dir_bb, aa_coords, aa_spacings)
        if stair_bb_offset:
            floor_levels_bb = {x: v + stair_bb_offset for x, v in floor_levels_bb.items()}

    dlog("STAIR_FL_AA",
         levels=[floor_levels_aa[x] for x in sorted(floor_levels_aa.keys())])
    dlog("STAIR_FL_BB", dir_bb=stair_dir_bb,
         levels=[floor_levels_bb[x] for x in sorted(floor_levels_bb.keys())])

    # ── 기준 바닥 보정: '가장 낮은 선' 이 아니라 '수직재가 실제로 서는 최저'.
    #    중간 슬래브가 낮은 계단참을 덮으면 그 높이에 서는 수직재가 없다.
    #    그대로 두면 가장 높은 수직재도 잭+하부재 로 시작한다.
    #    읽은 단면(프로파일)만 보정한다. 수동 입력 단면은 예전 그대로.
    _stair_shift = stair_profile_shift(_prof_aa, _prof_bb, aa_coords)
    if _stair_shift:
        if _prof_aa is not None:
            floor_levels_aa = dict((x, v - _stair_shift) for x, v in floor_levels_aa.items())
        if _prof_bb is not None or (_bb_auto and _prof_aa is not None):
            floor_levels_bb = dict((x, v - _stair_shift) for x, v in floor_levels_bb.items())
        h = h - _stair_shift
        print(u"[계단실] 가장 낮은 바닥에 서는 수직재가 없어 기준을 {0:.0f} 올립니다 "
              u"(층고 {1:.0f}).".format(_stair_shift, h))
        sec_high = calc_stair_section(h, st, jack_user=_jack_user)
        if sec_high is None:
            dlog("STAIR_ABORT", reason="sec_high_none_after_shift", h=h, st=st,
                 shift=_stair_shift, jack_user=_jack_user)
            return 0
        try:
            dlog("STAIR_BASE_SHIFT", shift=_stair_shift, h=h,
                 jack=sec_high["jack"], n_p17=sec_high["n_p17"],
                 upper=sec_high["upper"], top=sec_high["top"])
        except Exception:
            pass

    load_data = read_load_data(dan_idx) if dan_idx else None

    # ═════════════════════════════════════
    # 평면도
    # ═════════════════════════════════════
    # ── C-C 절단 위치 확정 (평면 절단선과 단면이 같은 X 를 쓰도록 먼저 정한다) ──
    # 기본은 계단참 중앙. 두 플라이트가 실제로 슬래브로 이어지는 유일한 구간이라
    # 여기서 잘라야 단차가 실제값(보통 1단)으로 나온다.
    _cc_raw = str(db.get("cc_x") or "").strip().upper()
    _cc_mode = "landing"
    _cc_target = None
    if _cc_raw in ("H", "HIGH"):
        _cc_mode = "high"
    elif _cc_raw:
        try:
            _cc_target = float(_cc_raw)
            _cc_mode = "user"
        except Exception:
            _cc_mode = "landing"
    if _cc_mode == "landing":
        _cc_target = stair_landing_center(_prof_aa) if _prof_aa else None
        if _cc_target is None:
            _cc_mode = "high"      # 프로파일 없이 수동 입력이면 예전 동작

    if floor_levels_aa:
        if _cc_target is None:
            _cc_x = min(floor_levels_aa, key=lambda k: floor_levels_aa[k])
        else:
            _cc_x = min(floor_levels_aa, key=lambda k: abs(k - _cc_target))
    else:
        _cc_x = None
    try:
        dlog("STAIR_CC_PICK", mode=_cc_mode, raw=(_cc_raw if _cc_raw else "-"),
             target=(_cc_target if _cc_target is not None else "-"),
             x_cc=(_cc_x if _cc_x is not None else "-"))
    except Exception:
        pass

    _bfr_plan = (floor_levels_aa.get(float(aa_coords[-1]), 0.0)
                 < floor_levels_aa.get(float(aa_coords[0]), 0.0))
    draw_plan(ms, ox, oy, aa_gap, aa_coords, aa_spacings,
              bb_gap, bb_coords, bb_spacings, ls, ys,
              brace_from_right=_bfr_plan)
    draw_dims_plan(ms, ox, oy, aa_gap, aa_coords, aa_spacings, "x", ls, ys)
    draw_dims_plan(ms, ox, oy, bb_gap, bb_coords, bb_spacings, "y", ys, ys)
    draw_stair_markers(ms, ox, oy, ls, ys, cc_x=_cc_x)

    gap_between = 5000.0

    # ═════════════════════════════════════
    # A-A 단면 (계단 진행방향, 공통 jack/P17 기준 + 계단형 바닥)
    # ═════════════════════════════════════
    sec_ox_aa = ox + ls + gap_between
    # 외곽선(계단 형상 박스)도 실측 오프셋만큼 원점을 위로 이동 + 높이를 그만큼
    # 줄여야, draw_section_stair가 그리는 실제 부재(base_y = oy+floor_rise,
    # floor_rise에 오프셋 포함)와 위치가 일치한다. offset=0이면 기존 식과 동일.
    # A-A/B-B는 왕복 계단실의 서로 다른 플라이트(각각 좌→우, 우→좌)를 자른
    # 단면이므로, 외곽선도 각자 자기 플라이트 하나만 표시한다.
    if _prof_aa is not None:
        draw_stair_outline_profile(ms, sec_ox_aa, oy - _stair_shift, _prof_aa,
                                   _base_y, h + _stair_shift)
    else:
        draw_stair_outline(ms, sec_ox_aa, oy + stair_aa_offset, ls, stair_R, stair_N, stair_T, stair_dir,
                           h - stair_aa_offset)      # 박스: 계단 시작 ~ 슬래브 상단
    draw_stair_top_lines(ms, sec_ox_aa, oy, ls, h, st, with_joist=True)
    # 가새 기준점: 바닥이 가장 낮은 쪽(= 동바리 최고) 끝 스팬부터 %4 를 센다.
    _bfr_aa = (floor_levels_aa.get(float(aa_coords[-1]), 0.0)
               < floor_levels_aa.get(float(aa_coords[0]), 0.0))
    draw_section_stair(ms, sec_ox_aa, oy, sec_high, aa_coords, aa_spacings,
                       floor_levels_aa, label="A-A", brace_from_right=_bfr_aa)
    draw_dims_section_stair(ms, sec_ox_aa, oy, aa_gap, aa_coords, aa_spacings,
                            ls, h, st, sec_high, stair_R, stair_N, offset=stair_aa_offset,
                            floor_levels=floor_levels_aa)
    # 상세 표시 (ssa/ssb/ssc) - 잭은 좌측 첫 수직재의 실제 바닥 높이
    if aa_coords:
        draw_section_ss_blocks(ms, sec_ox_aa, oy, sec_high, aa_coords, aa_spacings,
                               floor_rise=_ss_floor_rise(floor_levels_aa, aa_coords),
                               ssb_at=_ss_pick_brace(sec_ox_aa, aa_coords))

    # ═════════════════════════════════════
    # B-B 단면 (리턴 플라이트 — 방향 반대 + 실측 오프셋만큼 절대 높이 다름)
    # ═════════════════════════════════════
    sec_ox_bb = sec_ox_aa + ls + gap_between
    if _prof_bb is not None:
        draw_stair_outline_profile(ms, sec_ox_bb, oy - _stair_shift, _prof_bb,
                                   _base_y, h + _stair_shift)
    else:
        draw_stair_outline(ms, sec_ox_bb, oy + stair_bb_offset, ls, stair_R, stair_N, stair_T, stair_dir_bb,
                           h - stair_bb_offset)      # 박스: 계단 시작 ~ 슬래브 상단
    draw_stair_top_lines(ms, sec_ox_bb, oy, ls, h, st, with_joist=True)
    # B-B 는 A-A 와 같은 X좌표 라인을 공유하므로 가새 기준도 A-A 와 동일하게
    # 맞춘다. (B-B 자체 바닥 최저점으로 판정하면 시작 끝이 반대가 되어 어긋남)
    draw_section_stair(ms, sec_ox_bb, oy, sec_high, aa_coords, aa_spacings,
                       floor_levels_bb, label="B-B", brace_from_right=_bfr_aa)
    draw_dims_section_stair(ms, sec_ox_bb, oy, aa_gap, aa_coords, aa_spacings,
                            ls, h, st, sec_high, stair_R, stair_N, offset=stair_bb_offset,
                            floor_levels=floor_levels_bb)
    if aa_coords:
        draw_section_ss_blocks(ms, sec_ox_bb, oy, sec_high, aa_coords, aa_spacings,
                               floor_rise=_ss_floor_rise(floor_levels_bb, aa_coords),
                               ssb_at=_ss_pick_brace(sec_ox_bb, aa_coords))

    # ═════════════════════════════════════
    # C-C 단면 (Y방향, A-A의 가장 높은 구간 위치 기준 — 균일 높이)
    # ═════════════════════════════════════
    sec_ox_cc = sec_ox_bb + ls + gap_between
    # C-C 절단 위치(_cc_x)는 평면도 앞에서 이미 확정했다. 여기서는 그 위치의
    # A-A / B-B 바닥 레벨만 읽는다.
    _lvl_aa = floor_levels_aa.get(_cc_x, 0.0) if _cc_x is not None else 0.0
    _lvl_bb = floor_levels_bb.get(_cc_x, 0.0) if _cc_x is not None else 0.0
    # 도면 좌측이 어느 플라이트인지는 현장/도면마다 다르므로 사용자가 선택한다.
    _cc_left = (db.get("cc_left") or "AA").upper()
    if _cc_left == "AA":
        _lv_l, _lv_r = _lvl_aa, _lvl_bb
    else:
        _lv_l, _lv_r = _lvl_bb, _lvl_aa
    _cc_levels = build_cc_floor_levels(bb_coords, bb_spacings, _lv_l, _lv_r)
    _cc_left_grp, _cc_right_grp, _cc_split = split_cc_groups(bb_coords, bb_spacings)
    try:
        dlog("STAIR_CC", x_cc=_cc_x, level_aa=_lvl_aa, level_bb=_lvl_bb,
             left_is=_cc_left, lv_left=_lv_l, lv_right=_lv_r, x_split=_cc_split,
             n_left=len(_cc_left_grp), n_right=len(_cc_right_grp))
        dlog_table("STAIR_CC_LEVELS", ["y", "level"],
                   [[c, _cc_levels[c]] for c in sorted(_cc_levels.keys())])
    except Exception:
        pass
    draw_section_stair(ms, sec_ox_cc, oy, sec_high, bb_coords, bb_spacings,
                       _cc_levels, label="C-C", uhead="_uhb")
    draw_section_outline(ms, sec_ox_cc, oy, ys, h, st, "B-B")
    draw_stair_step_floor(ms, sec_ox_cc, oy, ys, _lv_l, _lv_r, _cc_split)
    draw_dims_section(ms, sec_ox_cc, oy, bb_gap, bb_coords, bb_spacings,
                      ys, h, st, sec_high,
                      col=section_dims_col(_cc_levels, bb_coords, sec_high))
    if bb_coords:
        draw_section_ss_blocks(ms, sec_ox_cc, oy, sec_high, bb_coords, bb_spacings,
                               floor_rise=_ss_floor_rise(_cc_levels, bb_coords),
                               ssb_at=_ss_pick_brace(sec_ox_cc, bb_coords))

    # MGT — 도면과 동일 구조로 모델링(계단 형상/위치별 구성 반영)
    generate_mgt_stair(mgt_path, aa_coords, bb_coords, bb_spacings, sec_high,
                       floor_levels_aa, floor_levels_bb,
                       cc_left=(db.get("cc_left") or "AA"),
                       load_data=load_data)

    total_width = ls + gap_between + ls + gap_between + ls + gap_between + ys
    return total_width


def draw_plan_markers(ms, ox, oy, ls, ys):
    """평면도 단부 표시선 및 블록 (end-A/A-A, end-B/B-B)"""
    ox = float(ox); oy = float(oy); ls = float(ls); ys = float(ys)
    # X방향 수평선: 평면도 하부 X선(oy)에서 Y축으로 +800, 좌우 300씩 연장
    x_line_y  = oy + 800.0
    x_line_x1 = ox - 300.0
    x_line_x2 = ox + ls + 300.0
    draw_line(ms, x_line_x1, x_line_y, x_line_x2, x_line_y)
    insert_block(ms, "end-A", x_line_x1, x_line_y)
    insert_block(ms, "A-A",   x_line_x2, x_line_y)

    # Y방향 수직선: 평면도 우측 Y선(ox+ls)에서 X축으로 -800, 상하 300씩 연장
    y_line_x  = ox + ls - 800.0
    y_line_y1 = oy - 300.0
    y_line_y2 = oy + ys + 300.0
    draw_line(ms, y_line_x, y_line_y1, y_line_x, y_line_y2)
    insert_block(ms, "end-B", y_line_x, y_line_y1)
    insert_block(ms, "B-B",   y_line_x, y_line_y2)


def draw_plan_markers_beam(ms, plan_left_end, oy, plan_total, ys):
    """보 있는 경우 평면도 단부 표시선 및 블록"""
    draw_plan_markers(ms, plan_left_end, oy, plan_total, ys)


# 계단 단면(draw_section_stair)이 실제로 그린 가새 위치 [(x, y)].
# 상세 표시 ssb 를 '실제 가새' 위에 놓기 위해 쓴다. draw_dongbari 시작 때 비운다.
_SECSTAIR_BRACES = []


def _ss_pick_brace(sec_ox, h_coords, tol=1.0):
    # 이 단면(좌측 그룹) X 범위 안의 실제 가새 중 가장 높은 것, 같은 높이면
    # 가장 왼쪽. 없으면 () -> ssb 생략.
    if not h_coords:
        return ()
    x0 = float(sec_ox) + float(h_coords[0]) - tol
    x1 = float(sec_ox) + float(h_coords[-1]) + tol
    cand = [(x, y) for x, y in _SECSTAIR_BRACES if x0 <= x <= x1]
    if not cand:
        return ()
    ytop = max(y for x, y in cand)
    return min((x, y) for x, y in cand if abs(y - ytop) < tol)


def _ss_floor_rise(levels, h_coords):
    # 상세 표시(ssc) 높이: 단면 좌측 첫 수직재의 바닥 높이 (계단/경사용)
    if not levels or not h_coords:
        return 0.0
    c = h_coords[0]
    v = levels.get(float(c))
    if v is None:
        v = levels.get(c, 0.0)
    try:
        return float(v)
    except Exception:
        return 0.0


def draw_section_ss_blocks(ms, ox, oy, sec, h_coords, h_spacings,
                           has_beam=False, sec_beam=None,
                           beam_left_x=None, beam_right_x=None,
                           beam_h=0, beam_gap=0, beam_half=304.5,
                           outline_ox=None, height=0, ls=0, beam_w=0,
                           floor_rise=0.0, ssb_at=None):
    """단면도 ssa/ssb/ssc (공통) + ssd/sse/ssf (보 있는 경우) 블록 삽입"""
    ox = float(ox); oy = float(oy)
    jack   = sec["jack"]
    n_p17  = sec["n_p17"]
    upper  = sec["upper"]

    left_x = ox + h_coords[0]   # 좌측 첫 번째 수직재 X

    # ssa: 좌측 첫 번째 수직재 유헤드 위치
    top_y = jack + n_p17 * 1725 + upper + sec["top"]
    insert_block(ms, "ssa", left_x, oy + top_y)

    # ssb: 최상단 가새가 있는 레벨 (위에서부터 탐색)
    BRACE_H_SET = {609, 914, 1219}
    BRACE_V_SET = {1725, 1507, 1291, 1079, 863}
    last_brace_y = None
    # 수직 구간 목록 생성 (아래→위): P17 × n_p17 + upper
    v_levels = [1725] * n_p17
    if upper > 0: v_levels.append(upper)
    for i in range(len(v_levels) - 1, -1, -1):  # 위에서부터 탐색
        v_h = v_levels[i]
        h_sp = h_spacings[0] if h_spacings else 0
        if v_h in BRACE_V_SET and h_sp in BRACE_H_SET:
            last_brace_y = oy + jack + sum(v_levels[:i])
            break
    if ssb_at is not None:
        # 계단 단면: 실제로 그린 가새 위치 (없으면 () -> 생략)
        if ssb_at:
            insert_block(ms, "ssb", float(ssb_at[0]), float(ssb_at[1]))
    elif last_brace_y is not None:
        brace_offset = 130.25
        insert_block(ms, "ssb", left_x + brace_offset, last_brace_y)

    # ssc: 좌측 첫 번째 수직재 잭서포트(하부잭) 위치.
    # 하부가 경사면 이 기둥의 바닥이 oy(구간 최저 바닥)보다 위에 있으므로
    # floor_rise 만큼 올려 놓는다. 평탄 단면은 floor_rise=0 이라 기존과 동일.
    insert_block(ms, "ssc", left_x, oy + float(floor_rise))

    if has_beam and sec_beam is not None:
        # ssd: 보 하부 _uhb 블록과 동일 위치 (보 하부 첫 번째 수직재 유헤드)
        jb    = sec_beam["jack"]
        np17b = sec_beam["n_p17"]
        upb   = sec_beam["upper"]
        topb  = sec_beam["top"]
        beam_top_y = jb + np17b * 1725 + upb + topb
        # 보 하부 첫 번째 수직재: beam_coords 첫 번째 x (beam_left_x)
        if beam_left_x is not None:
            insert_block(ms, "ssd", ox + float(beam_left_x), oy + beam_top_y)

        # sse/ssf: A-A 단면 외곽선 기준 보 우측 하단
        # outline_ox 기준: bx2 = outline_ox + ls + beam_w, by_bot = oy + height - beam_h
        if outline_ox is not None and height > 0:
            bx2   = float(outline_ox) + float(ls) + float(beam_w)
            by_bot = oy + float(height) - float(beam_h)
            insert_block(ms, "sse", bx2, by_bot)
            insert_block(ms, "ssf", bx2, by_bot + 300.0)


def draw_beam_connect(ms,sec_ox,oy,sec_beam,last_left_x,first_right_x,beam_gap,upper_beam,beam_half=304.5,is_deck=False,beam_gap_r=None):
    jack=sec_beam["jack"]; n_p17=sec_beam["n_p17"]; upper=sec_beam["upper"]
    common_heights=[jack+i*1725 for i in range(n_p17+1)]
    top_heights=[jack+n_p17*1725+upper] if upper>0 else []
    half=beam_half; STANDARD_GAPS=[305,609,914,1219]
    gap_int=int(beam_gap)
    gap_int_r=int(beam_gap_r) if beam_gap_r is not None else gap_int
    SPECIAL_OFFSET = 34.5

    def _put(_gi, _x):
        """gap 하나(좌 또는 우)에 대해 연결 부재를 넣는다."""
        _special="_H{0}".format(_gi)
        if _gi not in STANDARD_GAPS:
            for cy_rel in common_heights+top_heights:
                insert_block(ms,_special,sec_ox+_x,oy+cy_rel+SPECIAL_OFFSET)
        else:
            _std=get_h_block_name_section(_gi)
            for cy_rel in common_heights:
                insert_block(ms,_std,sec_ox+_x,oy+cy_rel)
            for cy_rel in top_heights:
                insert_block(ms,_special,sec_ox+_x,oy+cy_rel+SPECIAL_OFFSET)

    _put(gap_int,   last_left_x)   # 좌측 gap
    _put(gap_int_r, half)          # 우측 gap
    # 데크: beam_gap 구간(305 고정 대신 1219)이 커지므로 BRACE_H에 해당하면 양옆에 가새 추가
    if is_deck and gap_int in BRACE_H:
        brace_offset=130.25
        for i in range(n_p17):
            v_base=oy+jack+i*1725
            bname_l=get_brace_name(1725,gap_int,'l')
            bname_r=get_brace_name(1725,gap_int,'r')
            if bname_l: insert_block(ms,bname_l,sec_ox+last_left_x+brace_offset,v_base)
            if bname_r: insert_block(ms,bname_r,sec_ox+half+brace_offset,v_base)

# ============================================================
# 보 거푸집 상세 (보를 가로로 자른 단면)
# ============================================================
BEAM_FORM_DETAIL    = True    # False 면 예전처럼 보 외곽만
BEAM_FORM_EURO_T    = 63.5    # 유로폼 두께
BEAM_FORM_EURO_L    = u"폼L"  # 왼쪽 유로폼 블록 (폭 63.5, 높이 1200, 삽입점 = 좌측 하단)
BEAM_FORM_EURO_R    = u"폼R"  # 오른쪽 유로폼 블록 (같은 크기, 삽입점 = 좌측 하단)
BEAM_FORM_EURO_H    = 1200.0  # 유로폼 블록 높이 -> 세로 배율로 거푸집 높이에 맞춘다
BEAM_FORM_TIE_COLOR = 2       # 플랫타이 가운데 선 색 (노랑)
BEAM_FORM_TIE_WIDTH = 2.45    # 플랫타이 가운데 선 전역폭
BEAM_FORM_PLY_T     = 12.0    # 보 하부 합판
BEAM_FORM_JOIST     = 50.0    # 장선 50x50 (js50 블록, 삽입점 = 아래 가운데)
BEAM_FORM_JOIST_SP  = 120.0   # 장선 간격
BEAM_FORM_PIPE_H    = 84.0    # 84 각관
BEAM_FORM_PIPE_OUT  = 250.0   # 각관 끝 / 가새 발끝: 보 옆면에서 바깥으로
BEAM_FORM_STRUT     = u"버팀목5050"   # 블록 이름 (삽입점 = 아래 가운데로 가정)
BEAM_FORM_STRUT_W   = 50.0    # 버팀목 폭 = 합판 내민 길이
BEAM_FORM_TIE_BLK   = u"플랫중앙"     # 플랫타이 양 끝 블록 (삽입점 = 유로폼 두께 가운데, 타이 중심선)
BEAM_FORM_TIE_SP    = 300.0   # 플랫타이 간격 (보 하단부터)
BEAM_FORM_TIE_TOP   = 150.0   # 플랫타이는 슬래브 하단에서 이만큼 아래까지만
BEAM_FORM_TIE_LOW   = 150.0   # 300 간격이 하나도 안 들어가면 보 하단에서 이 높이 한 단
BEAM_FORM_TIE_T     = 19.6    # 플랫타이 표기 폭
BEAM_FORM_BRACE_TOP = 600.0   # 가새 윗단: 보 하단에서 이 높이 (거푸집이 낮으면 슬래브 하단)
BEAM_FORM_BRACE_W   = 50.0    # 가새 표기 폭


def beam_form_tie_levels(form_h):
    """보 하단 기준 플랫타이 높이 목록. form_h = 보높이 - 슬래브두께."""
    out = []
    y = BEAM_FORM_TIE_SP
    while y <= form_h - BEAM_FORM_TIE_TOP + 1e-6:
        out.append(y)
        y += BEAM_FORM_TIE_SP
    if not out and form_h > BEAM_FORM_TIE_LOW + 1e-6:
        out = [BEAM_FORM_TIE_LOW]
    return out


def beam_form_joist_xs(span):
    """
    장선 중심 X (가운데 = 0). 가운데부터 120 간격 / 가운데 양쪽 60 부터 120 간격
    중 span(유로폼 바깥면 ~ 바깥면) 안에 장선이 통째로 더 많이 들어가는 쪽.
    """
    half = span / 2.0 - BEAM_FORM_JOIST / 2.0
    best = []
    for x0 in (0.0, BEAM_FORM_JOIST_SP / 2.0):
        xs = []
        x = x0
        while x <= half + 1e-6:
            xs.append(x)
            if x > 1e-6:
                xs.append(-x)
            x += BEAM_FORM_JOIST_SP
        if len(xs) > len(best):
            best = xs
    return sorted(best)


def draw_beam_form_detail(ms, xl, xr, yb, ytl, ytr=None):
    """
    보 거푸집 상세. xl / xr = 보 좌·우면, yb = 보 하단,
    ytl / ytr = 좌·우 보 옆면의 슬래브 하단 (상부경사면 서로 다름).
    반환: {"ties": 플랫타이 단수, "joists": 장선 개수}
    """
    xl = float(xl); xr = float(xr); yb = float(yb); ytl = float(ytl)
    ytr = ytl if ytr is None else float(ytr)
    e = BEAM_FORM_EURO_T; s = BEAM_FORM_STRUT_W
    y_ply = yb - BEAM_FORM_PLY_T                    # 합판 밑 = 장선 위
    y_pipe = y_ply - BEAM_FORM_JOIST                # 장선 밑 = 각관 위
    for x, sg, yt in ((xl, -1.0, ytl), (xr, 1.0, ytr)):
        xo = x + sg * e
        # 유로폼 블록: 좌측 하단 기준, 높이는 세로 배율로 (보높이 - 슬래브두께)
        insert_block(ms, BEAM_FORM_EURO_L if sg < 0 else BEAM_FORM_EURO_R,
                     min(x, xo), yb, yscale=(yt - yb) / BEAM_FORM_EURO_H)
        # 버팀목
        insert_block(ms, BEAM_FORM_STRUT, xo + sg * s / 2.0, yb)
        # 가새: 발끝은 각관 끝, 윗단은 유로폼 바깥면
        f_o = x + sg * BEAM_FORM_PIPE_OUT
        f_i = f_o - sg * BEAM_FORM_BRACE_W
        t_i = xo
        t_o = xo + sg * BEAM_FORM_BRACE_W
        y_top = min(yb + BEAM_FORM_BRACE_TOP, yt)
        draw_line(ms, f_i, y_pipe, t_i, y_top)
        draw_line(ms, f_o, y_pipe, t_o, y_top)
        draw_line(ms, f_o, y_pipe, f_i, y_pipe)
        draw_line(ms, t_o, y_top, t_i, y_top)
    # 합판 / 각관
    draw_rect(ms, xl - e - s, y_ply, xr + e + s, yb)
    draw_rect(ms, xl - BEAM_FORM_PIPE_OUT, y_pipe - BEAM_FORM_PIPE_H,
              xr + BEAM_FORM_PIPE_OUT, y_pipe)
    # 장선
    xc = (xl + xr) / 2.0
    js = beam_form_joist_xs(xr - xl + 2.0 * e)
    for dx in js:
        insert_block(ms, "js50", xc + dx, y_pipe)
    # 플랫타이
    ties = beam_form_tie_levels(min(ytl, ytr) - yb)
    h = BEAM_FORM_TIE_T / 2.0
    for lv in ties:
        y = yb + lv
        for dy in (-h, h):
            draw_line(ms, xl - e, y + dy, xr + e, y + dy)
        draw_wall_pline(ms, [(xl - e, y), (xr + e, y)],
                        width=BEAM_FORM_TIE_WIDTH, color=BEAM_FORM_TIE_COLOR)
        insert_block(ms, BEAM_FORM_TIE_BLK, xl - e / 2.0, y)
        insert_block(ms, BEAM_FORM_TIE_BLK, xr + e / 2.0, y)
    return {"ties": len(ties), "joists": len(js)}


def draw_section_outline(ms,ox,oy,length,height,slab_t,label="",has_beam=False,beam_x=0,beam_w=0,beam_h=0,is_deck=False,no_rect=False):
    # no_rect=True 면 외곽 사각형을 그리지 않는다. 하부 경사 단면처럼 외곽선을
    # draw_slope_outline 이 이미 그린 경우 상부 라인만 얹을 때 쓴다.
    if not no_rect:
        draw_rect(ms,ox,oy,ox+length,oy+height)
    if has_beam:
        bx1=ox+beam_x; bx2=ox+beam_x+beam_w
        by_top=oy+height-slab_t; by_bot=oy+height-beam_h
        draw_line(ms,bx1,by_top,bx1,by_bot); draw_line(ms,bx1,by_bot,bx2,by_bot); draw_line(ms,bx2,by_bot,bx2,by_top)
        if BEAM_FORM_DETAIL and not is_deck:
            draw_beam_form_detail(ms, bx1, bx2, by_bot, by_top)
        draw_line(ms,ox,oy+height-slab_t,ox+beam_x,oy+height-slab_t)
        draw_line(ms,ox+beam_x+beam_w,oy+height-slab_t,ox+length,oy+height-slab_t)
        left_x2=ox+beam_x-63.5; right_x1=ox+beam_x+beam_w+63.5
        # 데크 모드: 보만 받침(슬래브 미지지)이므로 슬래브구간 옵셋 라인(형틀 겹층 표시)은 그리지 않음
        if not is_deck:
            for offset in [slab_t+12,slab_t+62,slab_t+187]:
                y=oy+height-offset; draw_line(ms,ox,y,left_x2,y); draw_line(ms,right_x1,y,ox+length,y)
        if label=="A-A" and not is_deck:
            js_y=oy+height-slab_t-62
            for x1,x2 in [(ox,left_x2),(right_x1,ox+length)]:
                cx=x1+(x2-x1)/2.0; positions=[cx]
                pos=cx+180
                while pos<=x2: positions.append(pos); pos+=180
                pos=cx-180
                while pos>=x1: positions.append(pos); pos-=180
                for px in positions: insert_block(ms,"js50",px,js_y)
    else:
        if is_deck:
            # 데크 B-B: 슬래브 두께가 아니라 층고에서 보높이(beam_h)만큼 옵셋한 선을 기준으로
            # 그 선에서 12,62,146,271 옵셋한 선을 그린다 (슬래브 옵셋 12,62,187과는 별개)
            base_y = oy+height-beam_h
            draw_line(ms,ox,base_y,ox+length,base_y)
            for off in [12,62,146,271]:
                y=base_y-off
                draw_line(ms,ox,y,ox+length,y)
            if label=="A-A":
                js_y=base_y-62; center_x=ox+length/2.0; positions=[center_x]
                pos=center_x+180
                while pos<=ox+length: positions.append(pos); pos+=180
                pos=center_x-180
                while pos>=ox: positions.append(pos); pos-=180
                for px in positions: insert_block(ms,"js50",px,js_y)
        else:
            draw_line(ms,ox,oy+height-slab_t,ox+length,oy+height-slab_t)
            draw_line(ms,ox,oy+height-slab_t-12,ox+length,oy+height-slab_t-12)
            draw_line(ms,ox,oy+height-slab_t-62,ox+length,oy+height-slab_t-62)
            draw_line(ms,ox,oy+height-slab_t-187,ox+length,oy+height-slab_t-187)
            if label=="A-A":
                js_y=oy+height-slab_t-62; center_x=ox+length/2.0; positions=[center_x]
                pos=center_x+180
                while pos<=ox+length: positions.append(pos); pos+=180
                pos=center_x-180
                while pos>=ox: positions.append(pos); pos-=180
                for px in positions: insert_block(ms,"js50",px,js_y)

# ============================================================
# ============================================================
# MGT 파일 생성 (보 없는 경우)
# ============================================================
# ============================================================
# 하중 txt 읽기
# ============================================================
def read_load_data(n):
    """삼n 시트에서 추출한 load_n.txt 읽기
    반환: {slab_DL, slab_LL, slab_WX, slab_WY, beam_DL, beam_LL, beam_WX, beam_WY}
    실패시 None
    """
    temp_dir = os.environ.get("TEMP", r"C:\Temp")
    load_path = os.path.join(temp_dir, "load_{0}.txt".format(n))
    try:
        with open(load_path, "r", encoding="mbcs") as f:
            vals = [line.strip() for line in f.readlines()]
        def to_float(v):
            try: return float(v) if v not in ("","None","") else 0.0
            except: return 0.0
        keys = ["slab_DL","slab_LL","slab_WX","slab_WY",
                "beam_DL","beam_LL","beam_WX","beam_WY","wind"]
        _out = {k: to_float(vals[i]) if i < len(vals) else 0.0
                for i, k in enumerate(keys)}
        # 전부 0 이면 삼N 시트에서 값이 안 넘어온 것이다. 그대로 두면 하중 없는
        # 모델이 조용히 만들어져 알아채기 어렵다.
        if not any(abs(v) > 1e-9 for v in _out.values()):
            print(u"[경고] {0}번 하중이 전부 0 입니다. 삼{0} 시트의 "
                  u"BK21/BK22/BN21/BN22/BK25/BK26/BN25/BN26/BM18 을 "
                  u"확인하세요.".format(n))
        return _out
    except Exception as e:
        print("하중 파일 읽기 실패 ({0}): {1}".format(load_path, e))
        return None

# ============================================================
# MGT 하중 블록 생성 헬퍼
# ============================================================
def _wind_block(case, direction, w, elem_ids):
    """
    전 부재 등분포 풍하중 한 케이스. MCT BEAMLOAD/UNILOAD 형식.
    direction 은 "GX" 또는 "GY" (전역 좌표 기준).
    """
    out = ["",
           u"*USE-STLD, {0}".format(case),
           "",
           "*BEAMLOAD    ; Element Beam Loads",
           "; ELEM_LIST, CMD, TYPE, DIR, bPROJ, [ECCEN], [VALUE], GROUP",
           "; ELEM_LIST, CMD, TYPE, DIR, VX, VY, VZ, bPROJ, [ECCEN], [VALUE], GROUP",
           "; [VALUE] : D1, P1, D2, P2, D3, P3, D4, P4",
           "; [ECCEN] : bECCEN, ECCDIR, I-END, J-END, bJ-END"]
    for el in elem_ids:
        out.append("{0:>6}, BEAM   , UNILOAD, {1}, NO , NO, aDir[1], , , , "
                   "0, {2}, 1, {2}, 0, 0, 0, 0, ".format(el, direction, w))
    out += ["",
            u"; End of data for load case [{0}] -------------------------".format(case)]
    return out


def make_load_block(load_data, top_slab_nodes, top_beam_nodes=None, elem_ids=None):
    if load_data is None:
        return []

    lines = []

    # 하중케이스 선언 (*STLD)
    cases = [
        ("DL", u"\uace0\uc815\ud558\uc911", "DEAD"),
        ("LL", u"\ud65c\ud558\uc911",        "LIVE"),
        ("WX", u"\uc218\ud3c9\ud558\uc911X", "WIND"),
        ("WY", u"\uc218\ud3c9\ud558\uc911Y", "WIND"),
    ]
    lines += [""]  # 하중 블록 시작

    slab_dl = load_data["slab_DL"]
    slab_ll = load_data["slab_LL"]
    slab_wx = load_data["slab_WX"]
    slab_wy = load_data["slab_WY"]
    beam_dl = load_data.get("beam_DL", 0.0) if top_beam_nodes else 0.0
    beam_ll = load_data.get("beam_LL", 0.0) if top_beam_nodes else 0.0
    beam_wx = load_data.get("beam_WX", 0.0) if top_beam_nodes else 0.0
    beam_wy = load_data.get("beam_WY", 0.0) if top_beam_nodes else 0.0
    all_slab = list(top_slab_nodes)
    all_beam = list(top_beam_nodes) if top_beam_nodes else []

    # 고정하중
    lines += ["",
              "*USE-STLD, 고정하중",
              "",
              "*CONLOAD    ; Nodal Loads",
              "; NODE_LIST, FX, FY, FZ, MX, MY, MZ, GROUP"]
    for nid in all_slab:
        lines.append("  {0}, 0, 0, {1}, 0, 0, 0, ".format(nid, round(-slab_dl, 6)))
    for nid in all_beam:
        lines.append("  {0}, 0, 0, {1}, 0, 0, 0, ".format(nid, round(-beam_dl, 6)))
    lines += ["", "; End of data for load case [고정하중] -------------------------"]

    # 작업활하중
    lines += ["",
              "*USE-STLD, 작업활하중",
              "",
              "*CONLOAD    ; Nodal Loads",
              "; NODE_LIST, FX, FY, FZ, MX, MY, MZ, GROUP"]
    for nid in all_slab:
        lines.append("  {0}, 0, 0, {1}, 0, 0, 0, ".format(nid, round(-slab_ll, 6)))
    for nid in all_beam:
        lines.append("  {0}, 0, 0, {1}, 0, 0, 0, ".format(nid, round(-beam_ll, 6)))
    lines += ["", "; End of data for load case [작업활하중] -------------------------"]

    # 수평하중X
    lines += ["",
              "*USE-STLD, 수평하중X",
              "",
              "*CONLOAD    ; Nodal Loads",
              "; NODE_LIST, FX, FY, FZ, MX, MY, MZ, GROUP"]
    for nid in all_slab:
        lines.append("  {0}, {1}, 0, 0, 0, 0, 0, ".format(nid, round(slab_wx, 6)))
    for nid in all_beam:
        lines.append("  {0}, {1}, 0, 0, 0, 0, 0, ".format(nid, round(beam_wx, 6)))
    lines += ["", "; End of data for load case [수평하중X] -------------------------"]

    # 수평하중Y
    lines += ["",
              "*USE-STLD, 수평하중Y",
              "",
              "*CONLOAD    ; Nodal Loads",
              "; NODE_LIST, FX, FY, FZ, MX, MY, MZ, GROUP"]
    for nid in all_slab:
        lines.append("  {0}, 0, {1}, 0, 0, 0, 0, ".format(nid, round(slab_wy, 6)))
    for nid in all_beam:
        lines.append("  {0}, 0, {1}, 0, 0, 0, 0, ".format(nid, round(beam_wy, 6)))
    lines += ["", "; End of data for load case [수평하중Y] -------------------------"]

    # ── 풍하중 (삼N 시트 BM18) ──
    # 절점하중인 위 네 케이스와 달리 전 부재에 등분포로 건다.
    # 계단실 / 하부경사 / 보 유무와 무관하게 여기 한 곳에서 처리된다.
    _w = 0.0
    try:
        _w = float(load_data.get("wind", 0.0) or 0.0)
    except Exception:
        _w = 0.0
    if elem_ids and abs(_w) > 1e-12:
        _wv = round(_w, 6)
        _els = list(elem_ids)
        lines += _wind_block(u"풍하중X", "GX", _wv, _els)
        lines += _wind_block(u"풍하중Y", "GY", _wv, _els)
        try:
            dlog("MGT_WIND", value=_wv, elements=len(_els))
        except Exception:
            pass

    return lines


def generate_mgt(filepath, aa_coords, bb_coords, sec, load_data=None,
                 wall_tie=None):
    jack=sec["jack"]; n_p17=sec["n_p17"]; upper=sec["upper"]; top=sec["top"]
    def mm2m(v): return round(v/1000.0, 6)
    xs=[mm2m(x) for x in aa_coords]; ys=[mm2m(y) for y in bb_coords]
    z_levels=[jack]
    for i in range(n_p17): z_levels.append(jack+(i+1)*1725)
    if upper>0: z_levels.append(jack+n_p17*1725+upper)
    z_levels.append(jack+n_p17*1725+upper+top)
    zs=[mm2m(z) for z in z_levels]
    nx,ny,nz=len(xs),len(ys),len(zs)
    lines=["*NODE    ; Nodes","; iNO, X, Y, Z"]
    node_id=1; node_map={}
    for yi,y in enumerate(ys):
        for xi,x in enumerate(xs):
            lines.append("{0}, {1}, {2}, 0.0".format(node_id,x,y))
            node_map[("floor",xi,yi)]=node_id; node_id+=1
    for zi,z in enumerate(zs):
        for yi,y in enumerate(ys):
            for xi,x in enumerate(xs):
                lines.append("{0}, {1}, {2}, {3}".format(node_id,x,y,z))
                node_map[(zi,xi,yi)]=node_id; node_id+=1
    # ── 벽연결재 절점 ──
    # 주 절점을 다 찍은 뒤에 붙여 번호가 맨 뒤가 되게 한다.
    # (참조 MGT: 본체 1~275, 벽연결재 276~278)
    wall_tie_geom_reset()   # 도면용 좌표 기록 (draw_wall_ties 가 그린다)
    _wt = wall_tie_norm(wall_tie)
    _wt_items = []          # [(기둥절점, 벽절점, 면)]
    if _wt:
        for _f, _xi, _yi, _zi in wall_tie_points(nx, ny, nz, _wt["faces"],
                                                 _wt["z_multi"]):
            _cn = node_map.get((_zi, _xi, _yi))
            if _cn is None:
                continue
            _dx, _dy = wall_tie_offset(_f, _wt["dist"])
            lines.append("{0}, {1}, {2}, {3}".format(
                node_id, mm2m(aa_coords[_xi] + _dx),
                mm2m(bb_coords[_yi] + _dy), zs[_zi]))
            _wt_items.append((_cn, node_id, _f)); node_id += 1
            wall_tie_geom_add(_f, aa_coords[_xi], bb_coords[_yi],
                              z_levels[_zi], _dx, _dy)
    lines+=["","*ELEMENT    ; Elements",
            "; iEL, TYPE, iMAT, iPRO, iN1, iN2, ANGLE, iSUB, EXVAL, iOPT(EXVAL2)"]
    el_id=1; release_els=[]
    for yi in range(ny):
        for xi in range(nx):
            n1=node_map[("floor",xi,yi)]; n2=node_map[(0,xi,yi)]
            lines.append("{0}, BEAM  ,    2,     6,    {1},    {2},    0".format(el_id,n1,n2)); el_id+=1
    for zi in range(nz-1):
        for yi in range(ny):
            for xi in range(nx):
                n1=node_map[(zi,xi,yi)]; n2=node_map[(zi+1,xi,yi)]
                ipro = 6 if zi == nz-2 else 1
                lines.append("{0}, BEAM  ,    1,     {1},    {2},    {3},    0".format(el_id,ipro,n1,n2)); el_id+=1
    for zi in range(nz-1):
        for yi in range(ny):
            for xi in range(nx-1):
                n1=node_map[(zi,xi,yi)]; n2=node_map[(zi,xi+1,yi)]
                lines.append("{0}, BEAM  ,    2,     2,    {1},    {2},    0".format(el_id,n1,n2))
                release_els.append(el_id); el_id+=1
    for zi in range(nz-1):
        for xi in range(nx):
            for yi in range(ny-1):
                n1=node_map[(zi,xi,yi)]; n2=node_map[(zi,xi,yi+1)]
                lines.append("{0}, BEAM  ,    2,     2,    {1},    {2},    0".format(el_id,n1,n2))
                release_els.append(el_id); el_id+=1
    brace_levels=[]
    for zi in range(nz-1):
        # 구간(zi) 구성: 0~n_p17-1 = P17(1725), n_p17 = 상부재(upper),
        # n_p17+1 = 최상단 유헤드(받침 철물). 유헤드 구간은 가새 대상이 아니다.
        # (기존에는 else 가 zi 를 구분하지 않아 유헤드 구간에도 upper 값이
        #  들어가, 상부재가 863 이상이면 가새가 생겼음)
        if zi < n_p17:
            v_h = 1725
        elif upper > 0 and zi == n_p17:
            v_h = upper
        else:
            v_h = 0
        if v_h>=863: brace_levels.append(zi)
    # 가새재가 없는 간격(305 등)에는 넣지 않는다 — 도면과 같은 기준.
    _sp_x=[int(round(float(aa_coords[i+1])-float(aa_coords[i]))) for i in range(nx-1)]
    _sp_y=[int(round(float(bb_coords[i+1])-float(bb_coords[i]))) for i in range(ny-1)]
    for zi in brace_levels:
        side_idx=0
        for xi in range(nx-1):
            if _sp_x[xi] not in BRACE_H:
                side_idx+=1; continue
            if side_idx%4==0:
                for yi in range(ny):
                    n1=node_map[(zi,xi,yi)]; n2=node_map[(zi+1,xi+1,yi)]
                    lines.append("{0}, BEAM  ,    2,     3,    {1},    {2},    0".format(el_id,n1,n2))
                    release_els.append(el_id); el_id+=1
            elif side_idx%4==2:
                for yi in range(ny):
                    n1=node_map[(zi,xi+1,yi)]; n2=node_map[(zi+1,xi,yi)]
                    lines.append("{0}, BEAM  ,    2,     3,    {1},    {2},    0".format(el_id,n1,n2))
                    release_els.append(el_id); el_id+=1
            side_idx+=1
    _ybc=mgt_y_brace_class(_sp_y)   # Y가새 자리 = 도면(평면/B-B)과 동일
    for zi in brace_levels:
        for yi in range(ny-1):
            side_idx=_ybc[yi]
            if side_idx is None: continue
            if side_idx%4==0:
                for xi in range(nx):
                    n1=node_map[(zi,xi,yi)]; n2=node_map[(zi+1,xi,yi+1)]
                    lines.append("{0}, BEAM  ,    2,     3,    {1},    {2},    0".format(el_id,n1,n2))
                    release_els.append(el_id); el_id+=1
            elif side_idx%4==2:
                for xi in range(nx):
                    n1=node_map[(zi,xi,yi+1)]; n2=node_map[(zi+1,xi,yi)]
                    lines.append("{0}, BEAM  ,    2,     3,    {1},    {2},    0".format(el_id,n1,n2))
                    release_els.append(el_id); el_id+=1
            side_idx+=1
    # ── 벽연결재 부재 ──
    # 주 부재 전부 뒤에 둔다. 아래 하중 블록이 range(1, _wt_first_el) 로
    # 끊어서 풍하중이 벽연결재에 안 걸리게 한다(참조 MGT 와 동일).
    _wt_first_el = el_id
    _wt_els = []
    for _cn, _wn, _f in _wt_items:
        lines.append(wall_tie_elem_line(el_id, _cn, _wn))
        _wt_els.append(el_id); el_id += 1

    lines+=["","*CONSTRAINT","; NODE_LIST, CONST, GROUP"]
    for yi in range(ny):
        for xi in range(nx):
            lines.append("{0}, 111000".format(node_map[("floor",xi,yi)]))
    for _cn, _wn, _f in _wt_items:
        lines.append(wall_tie_const_line(_wn))
    lines+=["","*FRAME-RLS",
            "; ELEM_LIST, bVALUE, FLAG-i, Fxi, Fyi, Fzi, Mxi, Myi, Mzi",
            ";                    FLAG-j, Fxj, Fyj, Fzj, Mxj, Myj, Mzj, GROUP"]
    for el in release_els:
        lines.append("   {0},  NO, 000011, 0, 0, 0, 0, 0.1, 0.1".format(el))
        lines.append("             000011, 0, 0, 0, 0, 0.1, 0.1, ")
    for el in _wt_els:
        lines += wall_tie_rls_lines(el)
    # 하중 블록 추가
    if load_data is not None:
        # 슬래브 최상단 절점: zi=nz-1 레벨
        top_slab = [node_map[(nz-1, xi, yi)] for yi in range(ny) for xi in range(nx)]
        # 벽연결재에도 풍하중을 건다 (부재 번호 끝까지).
        lines += make_load_block(load_data, top_slab, None,
                                 elem_ids=range(1, el_id))
    with open(filepath,"w",encoding="utf-8") as f: f.write("\n".join(lines))
    print("MGT 생성: {0}, 노드:{1}, 부재:{2}".format(filepath,node_id-1,el_id-1))

# ============================================================
# MGT 파일 생성 (보 있는 경우)
# ============================================================
def generate_mgt_beam(filepath, left_coords, beam_coords, right_coords,
                      bb_coords, sec_slab, sec_beam, load_data=None, is_deck=False,
                      brace_map=None, wall_tie=None):
    def mm2m(v): return round(v/1000.0, 6)
    jack=sec_slab["jack"]
    n_slab=sec_slab["n_p17"]; upper_slab=sec_slab["upper"]; top_slab=sec_slab["top"]
    n_beam=sec_beam["n_p17"]; upper_beam=sec_beam["upper"]; top_beam=sec_beam["top"]
    z_slab=[jack]
    for i in range(n_slab): z_slab.append(jack+(i+1)*1725)
    if upper_slab>0: z_slab.append(jack+n_slab*1725+upper_slab)
    z_slab.append(jack+n_slab*1725+upper_slab+top_slab)
    z_beam=[jack]
    for i in range(n_beam): z_beam.append(jack+(i+1)*1725)
    if upper_beam>0: z_beam.append(jack+n_beam*1725+upper_beam)
    z_beam.append(jack+n_beam*1725+upper_beam+top_beam)
    beam_x=[mm2m(x) for x in beam_coords]
    ys=[mm2m(y) for y in bb_coords]
    zs_slab=[mm2m(z) for z in z_slab]; zs_beam=[mm2m(z) for z in z_beam]
    left_xs=[mm2m(x) for x in left_coords]; right_xs=[mm2m(x) for x in right_coords]
    nxl=len(left_xs); nxr=len(right_xs); nxb=len(beam_x)
    ny=len(ys); nzs=len(zs_slab); nzb=len(zs_beam)
    lines=["*NODE    ; Nodes","; iNO, X, Y, Z"]
    node_id=1; node_map={}
    for yi,y in enumerate(ys):
        for xi,x in enumerate(left_xs):
            lines.append("{0}, {1}, {2}, 0.0".format(node_id,x,y))
            node_map[("fl_left",xi,yi)]=node_id; node_id+=1
    for yi,y in enumerate(ys):
        for xi,x in enumerate(beam_x):
            lines.append("{0}, {1}, {2}, 0.0".format(node_id,x,y))
            node_map[("fl_beam",xi,yi)]=node_id; node_id+=1
    for yi,y in enumerate(ys):
        for xi,x in enumerate(right_xs):
            lines.append("{0}, {1}, {2}, 0.0".format(node_id,x,y))
            node_map[("fl_right",xi,yi)]=node_id; node_id+=1
    # 데크: 양옆 확장 수직재는 형틀에 닿지 않는다(도면의 no_cap_coords).
    # 유헤드가 없으므로 최상단 절점 자체를 만들지 않는다. 그래야 받침철물
    # 개수가 도면 및 하중 절점 개수(보 하부만)와 일치한다.
    nzs_col = (nzs - 1) if is_deck else nzs
    for zi,z in enumerate(zs_slab):
        if zi >= nzs_col:
            continue
        for yi,y in enumerate(ys):
            for xi,x in enumerate(left_xs):
                lines.append("{0}, {1}, {2}, {3}".format(node_id,x,y,z))
                node_map[("sl_left",zi,xi,yi)]=node_id; node_id+=1
        for yi,y in enumerate(ys):
            for xi,x in enumerate(right_xs):
                lines.append("{0}, {1}, {2}, {3}".format(node_id,x,y,z))
                node_map[("sl_right",zi,xi,yi)]=node_id; node_id+=1
    for zi,z in enumerate(zs_beam):
        for yi,y in enumerate(ys):
            for xi,x in enumerate(beam_x):
                lines.append("{0}, {1}, {2}, {3}".format(node_id,x,y,z))
                node_map[("bm",zi,xi,yi)]=node_id; node_id+=1
    # ── 보 상부재 상단 절점 (경계 슬래브 기둥) ──
    # gap 수평재는 보 기둥의 레벨에 걸린다. 보 상부재 상단이 슬래브 격자
    # (jack + i*1725)와 어긋나면 슬래브 기둥에는 그 높이에 절점이 없다.
    # 도면은 이 자리에 _H{gap} 특수 블록으로 기둥 몸통에 클램프하므로,
    # 모델에서도 같은 높이에 절점을 만들고 수직재를 둘로 쪼갠다.
    gap_extra = {}
    lvl_bu = None
    if upper_beam > 0:
        _lv = jack + n_beam*1725 + upper_beam
        if (z_slab[0] < _lv < z_slab[-1]
                and all(abs(_lv - _v) > 1e-6 for _v in z_slab)):
            lvl_bu = _lv
    if lvl_bu is not None:
        _zbu = mm2m(lvl_bu)
        for yi,y in enumerate(ys):
            lines.append("{0}, {1}, {2}, {3}".format(node_id, left_xs[nxl-1], y, _zbu))
            gap_extra[("L",yi)] = node_id; node_id += 1
            lines.append("{0}, {1}, {2}, {3}".format(node_id, right_xs[0], y, _zbu))
            gap_extra[("R",yi)] = node_id; node_id += 1
    # ── 벽연결재 절점 ──
    # 슬래브를 받치는 기둥(좌·우 그룹)의 수직재 최상단에서만 뻗는다.
    # 보 하부 기둥은 레벨이 달라(슬래브를 안 받침) 제외한다.
    # 정면/배면(Y면)은 좌·우 슬래브 기둥을 X 로 이어 붙인 목록에서
    # 하나 걸러 하나로 고른다.
    wall_tie_geom_reset()   # 도면용 좌표 기록 (draw_wall_ties 가 그린다)
    _wt = wall_tie_norm(wall_tie)
    _wt_items = []
    if _wt:
        _slab_cols = ([("sl_left", _i, left_coords[_i]) for _i in range(nxl)]
                      + [("sl_right", _i, right_coords[_i]) for _i in range(nxr)])
        _zs_wt = wall_tie_z_indices(nzs, _wt["z_multi"])
        _picks = []
        for _f in WALL_TIE_FACES:
            if not _wt["faces"].get(_f):
                continue
            if _f == "L" and nxl:
                _picks += [(_f, _slab_cols[0], _yi)
                           for _yi in range(0, ny, WALL_TIE_STEP)]
            elif _f == "R" and nxr:
                _picks += [(_f, _slab_cols[-1], _yi)
                           for _yi in range(0, ny, WALL_TIE_STEP)]
            elif _f in ("F", "B") and _slab_cols:
                _yi = 0 if _f == "F" else ny - 1
                _picks += [(_f, _slab_cols[_k], _yi)
                           for _k in range(0, len(_slab_cols), WALL_TIE_STEP)]
        for _f, (_grp, _xi, _xmm), _yi in _picks:
            for _zi in _zs_wt:
                _cn = node_map.get((_grp, _zi, _xi, _yi))
                if _cn is None:
                    continue
                _dx, _dy = wall_tie_offset(_f, _wt["dist"])
                lines.append("{0}, {1}, {2}, {3}".format(
                    node_id, mm2m(_xmm + _dx),
                    mm2m(bb_coords[_yi] + _dy), zs_slab[_zi]))
                _wt_items.append((_cn, node_id, _f)); node_id += 1
                wall_tie_geom_add(_f, _xmm, bb_coords[_yi],
                                  z_slab[_zi], _dx, _dy)

    lines+=["","*ELEMENT    ; Elements",
            "; iEL, TYPE, iMAT, iPRO, iN1, iN2, ANGLE, iSUB, EXVAL, iOPT(EXVAL2)"]
    el_id=1; release_els=[]
    for yi in range(ny):
        for xi in range(nxl):
            n1=node_map[("fl_left",xi,yi)]; n2=node_map[("sl_left",0,xi,yi)]
            lines.append("{0}, BEAM  ,    2,     6,    {1},    {2},    0".format(el_id,n1,n2)); el_id+=1
        for xi in range(nxr):
            n1=node_map[("fl_right",xi,yi)]; n2=node_map[("sl_right",0,xi,yi)]
            lines.append("{0}, BEAM  ,    2,     6,    {1},    {2},    0".format(el_id,n1,n2)); el_id+=1
    for yi in range(ny):
        for xi in range(nxb):
            n1=node_map[("fl_beam",xi,yi)]; n2=node_map[("bm",0,xi,yi)]
            lines.append("{0}, BEAM  ,    2,     6,    {1},    {2},    0".format(el_id,n1,n2)); el_id+=1
    # 추가 절점(lvl_bu)이 끼는 구간 번호
    _seg_bu = None
    if lvl_bu is not None:
        for _zi in range(nzs-1):
            if z_slab[_zi] < lvl_bu < z_slab[_zi+1]:
                _seg_bu = _zi; break
    # 데크면 한 구간 짧다. zi 가 nzs-2 에 닿지 않으므로 아래 ipro 식에서
    # 최상단 받침철물(6)이 자연히 빠지고 전부 일반 수직재(1)가 된다.
    for zi in range(nzs_col-1):
        for yi in range(ny):
            for xi in range(nxl):
                n1=node_map[("sl_left",zi,xi,yi)]; n2=node_map[("sl_left",zi+1,xi,yi)]
                ipro = 6 if zi == nzs-2 else 1
                if zi == _seg_bu and xi == nxl-1:
                    nm = gap_extra[("L",yi)]
                    lines.append("{0}, BEAM  ,    1,     {1},    {2},    {3},    0".format(el_id,ipro,n1,nm)); el_id+=1
                    lines.append("{0}, BEAM  ,    1,     {1},    {2},    {3},    0".format(el_id,ipro,nm,n2)); el_id+=1
                else:
                    lines.append("{0}, BEAM  ,    1,     {1},    {2},    {3},    0".format(el_id,ipro,n1,n2)); el_id+=1
            for xi in range(nxr):
                n1=node_map[("sl_right",zi,xi,yi)]; n2=node_map[("sl_right",zi+1,xi,yi)]
                ipro = 6 if zi == nzs-2 else 1
                if zi == _seg_bu and xi == 0:
                    nm = gap_extra[("R",yi)]
                    lines.append("{0}, BEAM  ,    1,     {1},    {2},    {3},    0".format(el_id,ipro,n1,nm)); el_id+=1
                    lines.append("{0}, BEAM  ,    1,     {1},    {2},    {3},    0".format(el_id,ipro,nm,n2)); el_id+=1
                else:
                    lines.append("{0}, BEAM  ,    1,     {1},    {2},    {3},    0".format(el_id,ipro,n1,n2)); el_id+=1
    for zi in range(nzb-1):
        for yi in range(ny):
            for xi in range(nxb):
                n1=node_map[("bm",zi,xi,yi)]; n2=node_map[("bm",zi+1,xi,yi)]
                ipro = 6 if zi == nzb-2 else 1
                lines.append("{0}, BEAM  ,    1,     {1},    {2},    {3},    0".format(el_id,ipro,n1,n2)); el_id+=1
    for zi in range(nzs-1):
        for yi in range(ny):
            for xi in range(nxl-1):
                n1=node_map[("sl_left",zi,xi,yi)]; n2=node_map[("sl_left",zi,xi+1,yi)]
                lines.append("{0}, BEAM  ,    2,     2,    {1},    {2},    0".format(el_id,n1,n2))
                release_els.append(el_id); el_id+=1
    for zi in range(nzs-1):
        for yi in range(ny):
            for xi in range(nxr-1):
                n1=node_map[("sl_right",zi,xi,yi)]; n2=node_map[("sl_right",zi,xi+1,yi)]
                lines.append("{0}, BEAM  ,    2,     2,    {1},    {2},    0".format(el_id,n1,n2))
                release_els.append(el_id); el_id+=1
    for zi in range(nzs-1):
        for xi in range(nxl):
            for yi in range(ny-1):
                n1=node_map[("sl_left",zi,xi,yi)]; n2=node_map[("sl_left",zi,xi,yi+1)]
                lines.append("{0}, BEAM  ,    2,     2,    {1},    {2},    0".format(el_id,n1,n2))
                release_els.append(el_id); el_id+=1
    for zi in range(nzs-1):
        for xi in range(nxr):
            for yi in range(ny-1):
                n1=node_map[("sl_right",zi,xi,yi)]; n2=node_map[("sl_right",zi,xi,yi+1)]
                lines.append("{0}, BEAM  ,    2,     2,    {1},    {2},    0".format(el_id,n1,n2))
                release_els.append(el_id); el_id+=1
    for zi in range(nzb-1):
        for xi in range(nxb):
            for yi in range(ny-1):
                n1=node_map[("bm",zi,xi,yi)]; n2=node_map[("bm",zi,xi,yi+1)]
                lines.append("{0}, BEAM  ,    2,     2,    {1},    {2},    0".format(el_id,n1,n2))
                release_els.append(el_id); el_id+=1
    for zi in range(nzb-1):
        for yi in range(ny):
            for bxi in range(nxb-1):
                n1=node_map[("bm",zi,bxi,yi)]; n2=node_map[("bm",zi,bxi+1,yi)]
                lines.append("{0}, BEAM  ,    2,     2,    {1},    {2},    0".format(el_id,n1,n2))
                release_els.append(el_id); el_id+=1
    # ── 보-슬래브 gap 수평재 ──
    # z 인덱스가 아니라 실제 레벨로 짝짓는다. 예전에는 인덱스로 묶어서 슬래브와
    # 보의 상부재가 다를 때 수백 mm 기울어진 사재가 만들어졌다.
    # 보 유헤드 최상단(z_beam[-1])은 연결 대상이 아니다(도면과 동일).
    _slab_at = dict((round(_v,6), _i) for _i,_v in enumerate(z_slab))
    _n_gap = 0; _n_skip = 0
    for bzi in range(nzb-1):
        _key = round(z_beam[bzi],6)
        for yi in range(ny):
            if _key in _slab_at:
                _szi = _slab_at[_key]
                if _szi >= nzs-1:
                    _n_skip += 1; continue     # 슬래브 유헤드 상단
                nl = node_map[("sl_left",_szi,nxl-1,yi)]
                nr = node_map[("sl_right",_szi,0,yi)]
            elif lvl_bu is not None and abs(z_beam[bzi]-lvl_bu) < 1e-6:
                nl = gap_extra[("L",yi)]       # 기둥 몸통에 클램프
                nr = gap_extra[("R",yi)]
            else:
                _n_skip += 1; continue         # 슬래브 쪽에 받을 레벨이 없음
            n2=node_map[("bm",bzi,0,yi)]
            lines.append("{0}, BEAM  ,    2,     2,    {1},    {2},    0".format(el_id,nl,n2))
            release_els.append(el_id); el_id+=1
            n1=node_map[("bm",bzi,nxb-1,yi)]
            lines.append("{0}, BEAM  ,    2,     2,    {1},    {2},    0".format(el_id,n1,nr))
            release_els.append(el_id); el_id+=1
            _n_gap += 2
    try:
        dlog("MGT_BEAM_GAP", levels=(nzb-1), members=_n_gap, skipped=_n_skip,
             lvl_bu=(lvl_bu if lvl_bu is not None else "-"),
             z_slab=z_slab, z_beam=z_beam)
    except Exception:
        pass
    brace_levels_slab=[]
    for zi in range(nzs-1):
        v_h=1725 if zi<n_slab else (upper_slab if zi==n_slab and upper_slab>0 else 0)
        if v_h>=863: brace_levels_slab.append(zi)
    for zi in brace_levels_slab:
        for xi in range(nxl-1):
            side_idx=nxl-2-xi
            for yi in range(ny):
                if side_idx%4==0:
                    n1=node_map[("sl_left",zi,xi,yi)]; n2=node_map[("sl_left",zi+1,xi+1,yi)]
                    lines.append("{0}, BEAM  ,    2,     3,    {1},    {2},    0".format(el_id,n1,n2))
                    release_els.append(el_id); el_id+=1
                elif side_idx%4==2:
                    n1=node_map[("sl_left",zi,xi+1,yi)]; n2=node_map[("sl_left",zi+1,xi,yi)]
                    lines.append("{0}, BEAM  ,    2,     3,    {1},    {2},    0".format(el_id,n1,n2))
                    release_els.append(el_id); el_id+=1
    for zi in brace_levels_slab:
        for xi in range(nxr-1):
            side_idx=xi
            for yi in range(ny):
                if side_idx%4==0:
                    n1=node_map[("sl_right",zi,xi+1,yi)]; n2=node_map[("sl_right",zi+1,xi,yi)]
                    lines.append("{0}, BEAM  ,    2,     3,    {1},    {2},    0".format(el_id,n1,n2))
                    release_els.append(el_id); el_id+=1
                elif side_idx%4==2:
                    n1=node_map[("sl_right",zi,xi,yi)]; n2=node_map[("sl_right",zi+1,xi+1,yi)]
                    lines.append("{0}, BEAM  ,    2,     3,    {1},    {2},    0".format(el_id,n1,n2))
                    release_els.append(el_id); el_id+=1
    brace_levels_beam=[]
    for zi in range(nzb-1):
        v_h=1725 if zi<n_beam else (upper_beam if zi==n_beam and upper_beam>0 else 0)
        if v_h>=863: brace_levels_beam.append(zi)
    # 보 하부 X방향 가새 (구간별, side_idx 기준)
    for zi in brace_levels_beam:
        for yi in range(ny):
            for xi in range(nxb-1):
                side_idx = xi  # 보쪽 첫칸=0
                if side_idx%4==0:
                    n1=node_map[("bm",zi,xi,yi)]; n2=node_map[("bm",zi+1,xi+1,yi)]
                elif side_idx%4==2:
                    n1=node_map[("bm",zi,xi+1,yi)]; n2=node_map[("bm",zi+1,xi,yi)]
                else:
                    continue
                lines.append("{0}, BEAM  ,    2,     3,    {1},    {2},    0".format(el_id,n1,n2))
                release_els.append(el_id); el_id+=1
    # Y가새 자리 = 도면(평면/B-B)과 동일 (305 제외, 2칸이면 긴 쪽)
    _ybc=mgt_y_brace_class([float(bb_coords[_k+1])-float(bb_coords[_k])
                            for _k in range(len(bb_coords)-1)])
    for zi in brace_levels_beam:
        for yi in range(ny-1):
            side_idx=_ybc[yi]
            if side_idx is None: continue
            if side_idx%4==0:
                for xi in range(nxb):
                    n1=node_map[("bm",zi,xi,yi)]; n2=node_map[("bm",zi+1,xi,yi+1)]
                    lines.append("{0}, BEAM  ,    2,     3,    {1},    {2},    0".format(el_id,n1,n2))
                    release_els.append(el_id); el_id+=1
            elif side_idx%4==2:
                for xi in range(nxb):
                    n1=node_map[("bm",zi,xi,yi+1)]; n2=node_map[("bm",zi+1,xi,yi)]
                    lines.append("{0}, BEAM  ,    2,     3,    {1},    {2},    0".format(el_id,n1,n2))
                    release_els.append(el_id); el_id+=1
            side_idx+=1
    for zi in brace_levels_slab:
        for yi in range(ny-1):
            side_idx=_ybc[yi]
            if side_idx is None: continue
            for xi in range(nxl):
                if side_idx%4==0:
                    n1=node_map[("sl_left",zi,xi,yi)]; n2=node_map[("sl_left",zi+1,xi,yi+1)]
                    lines.append("{0}, BEAM  ,    2,     3,    {1},    {2},    0".format(el_id,n1,n2))
                    release_els.append(el_id); el_id+=1
                elif side_idx%4==2:
                    n1=node_map[("sl_left",zi,xi,yi+1)]; n2=node_map[("sl_left",zi+1,xi,yi)]
                    lines.append("{0}, BEAM  ,    2,     3,    {1},    {2},    0".format(el_id,n1,n2))
                    release_els.append(el_id); el_id+=1
    for zi in brace_levels_slab:
        for yi in range(ny-1):
            side_idx=_ybc[yi]
            if side_idx is None: continue
            for xi in range(nxr):
                if side_idx%4==0:
                    n1=node_map[("sl_right",zi,xi,yi)]; n2=node_map[("sl_right",zi+1,xi,yi+1)]
                    lines.append("{0}, BEAM  ,    2,     3,    {1},    {2},    0".format(el_id,n1,n2))
                    release_els.append(el_id); el_id+=1
                elif side_idx%4==2:
                    n1=node_map[("sl_right",zi,xi,yi+1)]; n2=node_map[("sl_right",zi+1,xi,yi)]
                    lines.append("{0}, BEAM  ,    2,     3,    {1},    {2},    0".format(el_id,n1,n2))
                    release_els.append(el_id); el_id+=1
            side_idx+=1

    # ── 데크 경계 가새 ──
    # 위 브레이스 로직은 "그룹 내부"(sl_left끼리, bm끼리, sl_right끼리) 인접 칸
    # 쌍(range(nxl-1) 등)에만 대각 가새를 만든다. 그런데 데크는 좌우 확장 수직재가
    # 각각 1개(nxl=nxr=1)라 그룹 내부 가새가 아예 생기지 않고, 실제 도면에서
    # 가새가 있는 자리(확장 수직재 ↔ 보 첫 칸, 보 마지막 칸 ↔ 확장 수직재, 즉
    # sl_left/bm 경계와 bm/sl_right 경계)는 어느 그룹 내부 루프에도 안 걸려서
    # 통째로 빠져 있었다. 도면의 brace_map(첫 칸='l', 마지막 칸='r' 고정)과
    # 동일한 규칙으로 경계를 넘는 가새를 여기서 별도로 추가한다.
    if is_deck and brace_map:
        left_side = brace_map[0] if len(brace_map) > 0 else None
        if left_side in ('l', 'r'):
            for zi in brace_levels_slab:
                for yi in range(ny):
                    if left_side == 'l':
                        n1 = node_map[("sl_left", zi, nxl-1, yi)]
                        n2 = node_map[("bm", zi+1, 0, yi)]
                    else:
                        n1 = node_map[("sl_left", zi+1, nxl-1, yi)]
                        n2 = node_map[("bm", zi, 0, yi)]
                    lines.append("{0}, BEAM  ,    2,     3,    {1},    {2},    0".format(el_id,n1,n2))
                    release_els.append(el_id); el_id+=1
        right_side = brace_map[-1] if len(brace_map) > 0 else None
        if right_side in ('l', 'r'):
            for zi in brace_levels_beam:
                for yi in range(ny):
                    if right_side == 'l':
                        n1 = node_map[("bm", zi, nxb-1, yi)]
                        n2 = node_map[("sl_right", zi+1, 0, yi)]
                    else:
                        n1 = node_map[("bm", zi+1, nxb-1, yi)]
                        n2 = node_map[("sl_right", zi, 0, yi)]
                    lines.append("{0}, BEAM  ,    2,     3,    {1},    {2},    0".format(el_id,n1,n2))
                    release_els.append(el_id); el_id+=1

    # ── 벽연결재 부재 (주 부재 전부 뒤) ──
    _wt_first_el = el_id
    _wt_els = []
    for _cn, _wn, _f in _wt_items:
        lines.append(wall_tie_elem_line(el_id, _cn, _wn))
        _wt_els.append(el_id); el_id += 1

    lines+=["","*CONSTRAINT","; NODE_LIST, CONST, GROUP"]
    for yi in range(ny):
        for xi in range(nxl): lines.append("{0}, 111000".format(node_map[("fl_left",xi,yi)]))
        for xi in range(nxb): lines.append("{0}, 111000".format(node_map[("fl_beam",xi,yi)]))
        for xi in range(nxr): lines.append("{0}, 111000".format(node_map[("fl_right",xi,yi)]))
    for _cn, _wn, _f in _wt_items:
        lines.append(wall_tie_const_line(_wn))
    lines+=["","*FRAME-RLS",
            "; ELEM_LIST, bVALUE, FLAG-i, Fxi, Fyi, Fzi, Mxi, Myi, Mzi",
            ";                    FLAG-j, Fxj, Fyj, Fzj, Mxj, Myj, Mzj, GROUP"]
    for el in release_els:
        lines.append("   {0},  NO, 000011, 0, 0, 0, 0, 0.1, 0.1".format(el))
        lines.append("             000011, 0, 0, 0, 0, 0.1, 0.1, ")
    for el in _wt_els:
        lines += wall_tie_rls_lines(el)
    # 하중 블록 추가
    if load_data is not None:
        # 슬래브 최상단: sl_left/sl_right zi=nzs-1
        # 데크 모드: 슬래브를 안 받치고 보만 받치므로 슬래브 하중은 적재하지 않음
        top_slab_nodes = []
        if not is_deck:
            for yi in range(ny):
                for xi in range(nxl): top_slab_nodes.append(node_map[("sl_left", nzs-1, xi, yi)])
                for xi in range(nxr): top_slab_nodes.append(node_map[("sl_right", nzs-1, xi, yi)])
        # 보 최상단: bm zi=nzb-1
        top_beam_nodes = [node_map[("bm", nzb-1, xi, yi)]
                          for yi in range(ny) for xi in range(nxb)]
        # 벽연결재에도 풍하중을 건다 (부재 번호 끝까지).
        lines += make_load_block(load_data, top_slab_nodes, top_beam_nodes,
                                 elem_ids=range(1, el_id))
    with open(filepath,"w",encoding="utf-8") as f: f.write("\n".join(lines))
    print("MGT(보) 생성: {0}, 노드:{1}, 부재:{2}".format(filepath,node_id-1,el_id-1))

# ZWCAD 도면 생성 (단면별)
# ============================================================
def generate_mgt_stair(filepath, aa_coords, bb_coords, bb_spacings, sec,
                       floor_levels_aa, floor_levels_bb, cc_left="AA",
                       load_data=None, no_cap_coords=None, y_split=True,
                       brace_map=None, label=u"계단실"):
    """계단실 MGT 생성 — 도면(draw_section_stair)과 동일한 구조로 모델링."""
    def mm2m(v):
        return round(v / 1000.0, 6)

    jack = sec["jack"]; n_p17 = sec["n_p17"]
    upper = sec["upper"]; top = sec["top"]
    base_total = jack + n_p17 * 1725
    z_top = base_total + upper + top

    xs = [float(x) for x in aa_coords]
    ys = [float(y) for y in bb_coords]
    nx = len(xs); ny = len(ys)

    # Y방향 좌/우 플라이트 그룹 (중심 305 구간이 경계)
    # 데크/평탄 Y 에서는 두 플라이트로 쪼개면 안 된다 (y_split=False)
    _no_cap_set = set(round(float(c), 3) for c in (no_cap_coords or ()))
    if y_split:
        _lg, _rg, _ = split_cc_groups(ys, bb_spacings)
    else:
        _lg, _rg = list(ys), []
    right_set = set(_rg)
    # 두 플라이트를 나누는 중심 305 구간의 Y 스팬 인덱스.
    # 이 스팬은 Y방향 제한 규칙(고유 절점만 연결)의 예외다.
    _split_span = len(_lg) - 1
    fl_left  = floor_levels_aa if str(cc_left).upper() == "AA" else floor_levels_bb
    fl_right = floor_levels_bb if str(cc_left).upper() == "AA" else floor_levels_aa

    # ── 1차: 기둥별 바닥/잭상단/절점 레벨 ──
    col = {}
    for yi in range(ny):
        _fl = fl_right if ys[yi] in right_set else fl_left
        for xi in range(nx):
            fr = float(_fl.get(xs[xi], 0.0))
            jl, ul, nl, err = solve_stair_jack_composition(base_total - fr)
            jacktop = base_total - nl * 1725 - ul
            zs = [jacktop]
            if ul > 0:
                zs.append(jacktop + ul)
            for k in range(1, nl + 1):
                zs.append(jacktop + ul + k * 1725)
            if upper > 0:
                zs.append(base_total + upper)
            # 데크 확장 수직재는 유헤드가 없으므로 꼭대기 절점도 없다.
            # 그러면 아래 하중 절점(nd(...,z_top))도 None 이 되어 자동으로 빠진다.
            _nocap = (round(float(xs[xi]), 3) in _no_cap_set)
            if not _nocap:
                zs.append(z_top)
            # P17(1725) 부재가 차지하는 구간 — 이 안쪽 절점은 Y방향 연결 허용
            _p17 = []
            _p0 = jacktop + ul
            for k in range(nl):
                _p17.append((_p0 + k * 1725, _p0 + (k + 1) * 1725))
            col[(xi, yi)] = {"fr": fr, "jack": jl, "upper_local": ul,
                             "n": nl, "jacktop": jacktop, "zset": set(zs),
                             "zbase": set(round(z, 6) for z in zs),
                             "p17": _p17}

    # ── 2차: 하부 가변구간 연결 레벨을 양쪽 기둥에 절점으로 추가 ──
    def _add_link(a, b):
        ja = col[a]["jacktop"]; jb = col[b]["jacktop"]
        y_conn = max(ja, jb)
        col[a]["zset"].add(y_conn)
        col[b]["zset"].add(y_conn)

    for yi in range(ny):
        for xi in range(nx - 1):
            _add_link((xi, yi), (xi + 1, yi))
    for xi in range(nx):
        for yi in range(ny - 1):
            _add_link((xi, yi), (xi, yi + 1))

    for key in col:
        col[key]["z"] = sorted(col[key]["zset"])

    # ── 절점 ──
    lines = ["*NODE    ; Nodes", "; iNO, X, Y, Z"]
    node_id = 1
    node_map = {}
    floor_nodes = []
    for yi in range(ny):
        for xi in range(nx):
            c = col[(xi, yi)]
            lines.append("{0}, {1}, {2}, {3}".format(
                node_id, mm2m(xs[xi]), mm2m(ys[yi]), mm2m(c["fr"])))
            node_map[("fl", xi, yi)] = node_id
            floor_nodes.append(node_id)
            node_id += 1
            for z in c["z"]:
                lines.append("{0}, {1}, {2}, {3}".format(
                    node_id, mm2m(xs[xi]), mm2m(ys[yi]), mm2m(z)))
                node_map[(xi, yi, round(z, 3))] = node_id
                node_id += 1

    def nd(xi, yi, z):
        return node_map.get((xi, yi, round(z, 3)))

    # ── 부재 ──
    lines += ["", "*ELEMENT    ; Elements",
              "; iEL, TYPE, iMAT, iPRO, iN1, iN2, ANGLE, iSUB, EXVAL, iOPT(EXVAL2)"]
    el_id = 1
    release_els = []

    # 수직재 (잭 → 잭상단 → ... → 유헤드)
    for yi in range(ny):
        for xi in range(nx):
            zl = col[(xi, yi)]["z"]
            _nocap_c = (round(float(xs[xi]), 3) in _no_cap_set)
            n1 = node_map[("fl", xi, yi)]
            n2 = nd(xi, yi, zl[0])
            lines.append("{0}, BEAM  ,    2,     6,    {1},    {2},    0".format(el_id, n1, n2))
            el_id += 1
            for k in range(len(zl) - 1):
                # 맨 위 구간만 받침철물(유헤드). 확장 수직재는 유헤드가 없다.
                ipro = 6 if (k == len(zl) - 2 and not _nocap_c) else 1
                lines.append("{0}, BEAM  ,    1,     {1},    {2},    {3},    0".format(
                    el_id, ipro, nd(xi, yi, zl[k]), nd(xi, yi, zl[k + 1])))
                el_id += 1

    def conn_levels(a, b):
        """두 기둥이 함께 갖는 연결 레벨(유헤드 최상단 제외), 낮은 순."""
        return sorted(z for z in (col[a]["zset"] & col[b]["zset"])
                      if z < z_top - 1e-6)

    def _y_ok(c, z):
        """
        Y방향 연결 허용 여부 (계단/경사 구간 특수 규칙).
        그 기둥의 고유 절점(잭 상단 / 부재 경계 / 상부 U헤드 / 유헤드)일 때만
        허용한다. X방향 연결 때문에 부재 중간에 생긴 절점은 부재 길이와 무관하게
        차단한다 — 어떤 기둥도 Y방향으로 부재 중간에 수평재가 걸리지 않는다.
        (X방향은 계단 경사를 따라가야 하므로 제한하지 않는다)
        """
        return round(z, 6) in col[c]["zbase"]

    def conn_levels_y(a, b):
        return [z for z in conn_levels(a, b) if _y_ok(a, z) and _y_ok(b, z)]

    # 수평재 X방향
    x_panels = {}
    for yi in range(ny):
        for xi in range(nx - 1):
            a = (xi, yi); b = (xi + 1, yi)
            zs_c = conn_levels(a, b)
            x_panels[(xi, yi)] = zs_c
            for z in zs_c:
                n1 = nd(xi, yi, z); n2 = nd(xi + 1, yi, z)
                lines.append("{0}, BEAM  ,    2,     2,    {1},    {2},    0".format(el_id, n1, n2))
                release_els.append(el_id); el_id += 1

    # 수평재 Y방향
    y_panels = {}
    for xi in range(nx):
        for yi in range(ny - 1):
            a = (xi, yi); b = (xi, yi + 1)
            # 305 경계 스팬은 서로 다른 플라이트를 잇는 자리이므로 제한 없이 연결
            zs_c = conn_levels(a, b) if yi == _split_span else conn_levels_y(a, b)
            y_panels[(xi, yi)] = zs_c
            for z in zs_c:
                n1 = nd(xi, yi, z); n2 = nd(xi, yi + 1, z)
                lines.append("{0}, BEAM  ,    2,     2,    {1},    {2},    0".format(el_id, n1, n2))
                release_els.append(el_id); el_id += 1

    # 가새 X방향 — 연결 레벨로 나뉜 패널 높이가 BRACE_V 에 들 때만
    _sp_x = []
    for xi in range(nx - 1):
        _sp_x.append(int(round(xs[xi + 1] - xs[xi])))
    # 가새 기준은 전 열 공통(A-A 기준). 열마다 판정하면 플라이트별로 시작 끝이
    # 달라져 도면과 어긋난다.
    _fl_ref = floor_levels_aa
    _bfr = (_fl_ref.get(xs[-1], 0.0) < _fl_ref.get(xs[0], 0.0))
    for yi in range(ny):
        for xi in range(nx - 1):
            if _sp_x[xi] not in BRACE_H:
                continue
            si = (nx - 2 - xi) if _bfr else xi
            if brace_map is not None:
                # 도면(draw_section_stair)과 같은 리스트를 쓴다. 데크는 좌→우
                # 순서로 정해져 있으므로 _bfr 반전을 적용하지 않는다.
                _bm = brace_map[xi] if xi < len(brace_map) else None
                if _bm is None:
                    continue
                fwd = (_bm == "l")
            else:
                r = si % 4
                if r not in (0, 2):
                    continue
                fwd = (r == 0)
                if _bfr:
                    fwd = not fwd      # 기준 방향이 "r" 이므로 대각 방향도 반전
            zs_c = x_panels.get((xi, yi), [])
            for k in range(len(zs_c) - 1):
                vh = int(round(zs_c[k + 1] - zs_c[k]))
                if vh not in BRACE_V:
                    continue
                if fwd:
                    n1 = nd(xi, yi, zs_c[k]); n2 = nd(xi + 1, yi, zs_c[k + 1])
                else:
                    n1 = nd(xi + 1, yi, zs_c[k]); n2 = nd(xi, yi, zs_c[k + 1])
                lines.append("{0}, BEAM  ,    2,     3,    {1},    {2},    0".format(el_id, n1, n2))
                release_els.append(el_id); el_id += 1

    # 가새 Y방향
    _sp_y = []
    for yi in range(ny - 1):
        _sp_y.append(int(round(ys[yi + 1] - ys[yi])))
    _ybc = mgt_y_brace_class(_sp_y)    # Y가새 자리 = 도면과 동일
    for xi in range(nx):
        for yi in range(ny - 1):
            r = _ybc[yi]
            if r is None:
                continue
            zs_c = y_panels.get((xi, yi), [])
            for k in range(len(zs_c) - 1):
                vh = int(round(zs_c[k + 1] - zs_c[k]))
                if vh not in BRACE_V:
                    continue
                if r == 0:
                    n1 = nd(xi, yi, zs_c[k]); n2 = nd(xi, yi + 1, zs_c[k + 1])
                else:
                    n1 = nd(xi, yi + 1, zs_c[k]); n2 = nd(xi, yi, zs_c[k + 1])
                lines.append("{0}, BEAM  ,    2,     3,    {1},    {2},    0".format(el_id, n1, n2))
                release_els.append(el_id); el_id += 1

    # ── 구속 / 단부해제 ──
    lines += ["", "*CONSTRAINT", "; NODE_LIST, CONST, GROUP"]
    for nid in floor_nodes:
        lines.append("{0}, 111000".format(nid))

    lines += ["", "*FRAME-RLS",
              "; ELEM_LIST, bVALUE, FLAG-i, Fxi, Fyi, Fzi, Mxi, Myi, Mzi",
              ";                    FLAG-j, Fxj, Fyj, Fzj, Mxj, Myj, Mzj, GROUP"]
    for el in release_els:
        lines.append("   {0},  NO, 000011, 0, 0, 0, 0, 0.1, 0.1".format(el))
        lines.append("             000011, 0, 0, 0, 0, 0.1, 0.1, ")

    # ── 하중 (유헤드 최상단 절점) ──
    if load_data is not None:
        top_nodes = [nd(xi, yi, z_top) for yi in range(ny) for xi in range(nx)]
        top_nodes = [n for n in top_nodes if n]
        lines += make_load_block(load_data, top_nodes, None,
                                 elem_ids=range(1, el_id))

    with open(filepath, "w", encoding="utf-8") as f:
        f.write("\n".join(lines))
    try:
        dlog("MGT_STAIR", path=filepath, nodes=node_id - 1, elements=el_id - 1,
             base_total=base_total, z_top=z_top, nx=nx, ny=ny, cc_left=cc_left)
    except Exception:
        pass
    print(u"MGT({0}) 생성: {1}, 노드:{2}, 부재:{3}".format(
        label, filepath, node_id - 1, el_id - 1))


def build_slope_profile(line_pairs, tol=1e-3):
    """
    바닥 선분에서 경사 프로파일을 만든다.
    수평 구간은 상수 레벨, 경사 구간은 양 끝점을 그대로 보관해 선형 보간한다.

    반환 dict:
        seg  : [(x1, y1, x2, y2), ...] X 오름차순, x1 < x2
        x_min/x_max/width, y_min/y_max
        n_flat / n_slope : 수평·경사 구간 개수
    실패 시 None.
    """
    seg = []
    for (x1, y1), (x2, y2) in line_pairs:
        if abs(x2 - x1) < tol:
            continue                      # 수직선(단코 등)은 구간이 아니다
        if x1 <= x2:
            seg.append((x1, y1, x2, y2))
        else:
            seg.append((x2, y2, x1, y1))
    if not seg:
        return None
    seg.sort(key=lambda s: (s[0], s[2]))

    n_flat = sum(1 for s in seg if abs(s[3] - s[1]) < tol)
    ys_all = []
    for a, ya, b, yb in seg:
        ys_all.append(ya); ys_all.append(yb)

    return {"seg": seg,
            "x_min": seg[0][0], "x_max": max(s[2] for s in seg),
            "width": max(s[2] for s in seg) - seg[0][0],
            "y_min": min(ys_all), "y_max": max(ys_all),
            "n_flat": n_flat, "n_slope": len(seg) - n_flat}


def slope_level_at(prof, abs_x, tol=1e-6):
    """절대 X 좌표의 바닥 레벨. 경사 구간은 선형 보간, 범위 밖은 가까운 끝값."""
    for a, ya, b, yb in prof["seg"]:
        if a - tol <= abs_x <= b + tol:
            if abs(b - a) < tol:
                return ya
            return ya + (yb - ya) * (abs_x - a) / (b - a)
    if abs_x < prof["x_min"]:
        s = prof["seg"][0]
        return s[1]
    s = prof["seg"][-1]
    return s[3]


def draw_slope_outline(ms, ox, oy, prof, base_y, h):
    """경사 바닥 외곽선. 수평 구간은 수평선, 경사 구간은 대각선으로 그린다."""
    ox = float(ox); oy = float(oy)
    draw_rect(ms, ox, oy, ox + prof["width"], oy + float(h))
    x0 = prof["x_min"]
    prev_end = None
    for a, ya, b, yb in prof["seg"]:
        draw_line(ms, ox + (a - x0), oy + (ya - base_y),
                  ox + (b - x0), oy + (yb - base_y))
        if prev_end is not None:
            pb, pyb = prev_end
            if abs(a - pb) < 1e-6 and abs(ya - pyb) > 1e-6:
                xj = ox + (a - x0)
                draw_line(ms, xj, oy + (pyb - base_y), xj, oy + (ya - base_y))
        prev_end = (b, yb)


def read_slope_profile_from_cad():
    """바닥 경사선을 화면에서 선택받아 프로파일을 반환. 취소/실패 시 None."""
    line_pairs, all_points = _pick_cad_line_points()
    if line_pairs is None:
        return None
    prof = build_slope_profile(line_pairs)
    if prof is None:
        messagebox.showwarning(u"인식 실패",
            u"바닥 구간을 찾지 못했습니다.\n"
            u"경사/평탄 바닥선을 선택했는지 확인하세요.")
        return None
    try:
        dlog("SLOPE_PROFILE_READ", width=prof["width"], y_min=prof["y_min"],
             y_max=prof["y_max"], drop=(prof["y_max"] - prof["y_min"]),
             n_flat=prof["n_flat"], n_slope=prof["n_slope"])
    except Exception:
        pass
    return prof


def _slope_link_levels(h_coords, floor_levels, base_total):
    """
    draw_section_stair 가 실제로 거는 수평재 레벨을 기둥별로 재현한다.
    (공통 P17 경계 레벨 + 하부 가변구간 링크 레벨)
    반환: (n_local dict, jacktop dict, levels dict {x: set})
    """
    n_local = {}
    jacktop = {}
    for x in h_coords:
        xf = float(x)
        fr = floor_levels.get(xf, 0.0)
        jl, ul, nl, err = solve_stair_jack_composition(base_total - fr)
        n_local[xf] = nl
        jacktop[xf] = base_total - nl * 1725 - ul

    lv = dict((float(x), set()) for x in h_coords)
    for k in range(len(h_coords) - 1):
        a = float(h_coords[k]); b = float(h_coords[k + 1])
        na = n_local[a]; nb = n_local[b]
        for i in range(-1, min(na, nb)):
            y = base_total - (i + 1) * 1725
            lv[a].add(y); lv[b].add(y)
        lowest_common = base_total - min(na, nb) * 1725
        y_conn = max(jacktop[a], jacktop[b])
        if y_conn < lowest_common - 1e-6:
            lv[a].add(y_conn); lv[b].add(y_conn)
    return n_local, jacktop, lv


def check_lower_link(h_coords, floor_levels, base_total, upper=0,
                     label="", limit=1725.0, extra_levels=None, parent=None):
    """
    수직재별로 수평재가 걸리는 레벨 사이의 최대 간격(미지지 구간)을 검사한다.

    평탄 단면은 바닥->잭상단(=잭) 이후 1725 등간격이라 최대 간격이 정확히
    1725 다. 하부가 경사면 위치별 구성이 달라져 한 부재 길이를 넘는 구간이
    생길 수 있으므로, 한도를 넘는 수직재를 모아 보여주고 진행 여부를 묻는다.

    extra_levels: {x: [레벨,...]} - 그룹 경계(보-슬래브 gap) 처럼 이 함수가
        재현하지 못하는 수평재를 외부에서 넣어줄 때 사용.
    문제가 없으면 True.
    """
    if h_coords is None or len(h_coords) < 2:
        return True
    n_local, jacktop, lv = _slope_link_levels(h_coords, floor_levels, base_total)
    if extra_levels:
        for _k in extra_levels:
            _kf = float(_k)
            if _kf in lv:
                lv[_kf].update(extra_levels[_k])

    bad = []
    rows = []
    for x in h_coords:
        xf = float(x)
        fr = floor_levels.get(xf, 0.0)
        seq = [fr] + sorted(lv[xf])
        if upper > 0:
            seq.append(base_total + upper)
        gap = 0.0; y_lo = fr; y_hi = fr
        for i in range(len(seq) - 1):
            d = seq[i + 1] - seq[i]
            if d > gap:
                gap = d; y_lo = seq[i]; y_hi = seq[i + 1]
        rows.append([xf, fr, jacktop[xf], n_local[xf], gap, y_lo, y_hi])
        if gap > limit + 1e-6:
            bad.append((xf, fr, gap, y_lo, y_hi))

    try:
        dlog_table("SLOPE_LINK_{0}".format(label or "?"),
                   ["x", "floor", "jacktop", "n_p17", "max_free", "from", "to"],
                   rows)
    except Exception:
        pass

    if not bad:
        return True

    try:
        dlog("SLOPE_LINK_WARN", label=label, count=len(bad),
             worst=max(b[2] for b in bad), limit=limit)
    except Exception:
        pass

    msg = [u"{0}: 수평재 사이 미지지 구간이 {1:.0f}mm 를 넘는 수직재가 있습니다.".format(
        label or u"단면", limit), u""]
    for xf, fr, gap, y_lo, y_hi in bad[:8]:
        msg.append(u"  x={0:.0f}  바닥={1:.1f}  ->  미지지 {2:.0f}mm "
                   u"(레벨 {3:.0f} ~ {4:.0f})".format(xf, fr, gap, y_lo, y_hi))
    if len(bad) > 8:
        msg.append(u"  ... 외 {0}곳".format(len(bad) - 8))
    msg += [u"", u"좌굴 검토가 필요할 수 있습니다. 그대로 진행하시겠습니까?"]
    return messagebox.askyesno(u"하부 미지지 구간 확인", u"\n".join(msg),
                               parent=parent)


def check_jack_range(floor_levels, base_total, parent=None):
    """
    위치별 하부 구성에서 잭이 190~400 을 벗어나는 곳이 있으면 경고한다.
    벗어난 위치와, 그 위치에서 잭이 범위에 들도록 하는 낙차 후보를 함께 알린다.
    문제가 없으면 True.
    """
    bad = []
    for x in sorted(floor_levels.keys()):
        rem = base_total - floor_levels[x]
        jl, ul, nl, err = solve_stair_jack_composition(rem)
        if err > 0 or not (190 <= jl <= 400):
            bad.append((x, floor_levels[x], jl, ul, nl))
    if not bad:
        return True
    msg = [u"잭이 190~400 범위를 벗어나는 위치가 있습니다.", u""]
    for x, fr, jl, ul, nl in bad[:8]:
        msg.append(u"  x={0:.0f}  바닥={1:.1f}  →  잭 {2:.1f} / 하부재 {3} / P17 {4}개"
                   .format(x, fr, jl, ul, nl))
    if len(bad) > 8:
        msg.append(u"  ... 외 {0}곳".format(len(bad) - 8))
    msg += [u"", u"그대로 진행하시겠습니까?"]
    try:
        dlog("SLOPE_JACK_WARN", count=len(bad))
    except Exception:
        pass
    return messagebox.askyesno(u"잭 범위 확인", u"\n".join(msg), parent=parent)


# ============================================================
# 하부 경사 + 보 있는 단면
# ============================================================
def slope_column_composition(base_total, floor_rise):
    """
    기둥 하나의 하부 구성. 상부(상부재+유헤드)는 그룹 공통으로 고정이고
    잭 상단까지의 구간만 위치별로 재분해한다.
    반환: (jack, upper_local, n_local, jacktop, err)
    """
    jl, ul, nl, err = solve_stair_jack_composition(base_total - floor_rise)
    jacktop = base_total - nl * 1725 - ul
    return jl, ul, nl, jacktop, err


def beam_gap_link_levels(base_slab, fr_slab, base_beam, fr_beam):
    # draw_beam_connect_slope 가 슬래브 그룹 <-> 보 그룹 사이(gap)에 거는
    # 수평재 레벨 (상부재 특수 레벨 제외). 미지지 검사용 - 도면과 같은 식.
    _js, ul_s, nl_s, jt_s, _es = slope_column_composition(base_slab, fr_slab)
    _jb, ul_b, nl_b, jt_b, _eb = slope_column_composition(base_beam, fr_beam)
    top = min(base_slab, base_beam)
    bot = max(base_slab - nl_s * 1725, base_beam - nl_b * 1725)
    out = []
    lv = bot
    while lv <= top + 1e-6:
        out.append(lv)
        lv += 1725
    y_conn = max(jt_s, jt_b)
    if y_conn < bot - 1e-6:
        out.append(y_conn)
    return out


def draw_beam_connect_slope(ms, sec_ox, oy, x_ins, gap,
                            base_slab, upper_slab, fr_slab,
                            base_beam, upper_beam, fr_beam, label=""):
    """
    경사 하부에서 슬래브 그룹 <-> 보 그룹 사이(gap 구간) 수평재.

    두 그룹은 같은 잭을 공유하므로(calc_section_pair) base_total 차이가 1725
    배수 -> 절점이 같은 격자에 놓인다. 따라서 양쪽 기둥이 모두 부재를 갖는
    레벨(공통 P17 경계)에만 수평재를 걸면 된다. 그 아래 가변 구간은 두 잭
    상단 중 높은 쪽에서 한 단 연결한다(낮은 쪽은 그 높이에서 부재가 이어지므로
    클램프 가능). 잭 상단이 서로 다르면 표준 블록 대신 길이별 블록을 쓴다.
    """
    gi = int(round(float(gap)))
    blk_std = (get_h_block_name_section(gi) if gi in (305, 609, 914, 1219)
               else "_H{0}".format(gi))
    SPECIAL_OFFSET = 34.5

    _js, ul_s, nl_s, jt_s, _es = slope_column_composition(base_slab, fr_slab)
    _jb, ul_b, nl_b, jt_b, _eb = slope_column_composition(base_beam, fr_beam)

    top = min(base_slab, base_beam)
    bot = max(base_slab - nl_s * 1725, base_beam - nl_b * 1725)
    n_lv = 0
    lv = bot
    while lv <= top + 1e-6:
        insert_block(ms, blk_std, sec_ox + x_ins, oy + lv)
        n_lv += 1
        lv += 1725

    y_conn = max(jt_s, jt_b)
    blk_low = None
    if y_conn < bot - 1e-6:
        blk_low = blk_std if abs(jt_s - jt_b) < 1e-6 else "_H{0}".format(gi)
        insert_block(ms, blk_low, sec_ox + x_ins, oy + y_conn)

    # 보 상부재 레벨: 슬래브 기둥 부재 구간 안에 들면 특수 블록으로 한 단 더.
    # (평탄 단면의 draw_beam_connect 가 top_heights 를 SPECIAL_OFFSET 으로
    #  거는 것과 같은 처리)
    lvl_bu = base_beam + upper_beam
    if upper_beam > 0 and (top + 1e-6) < lvl_bu <= base_slab + upper_slab + 1e-6:
        insert_block(ms, "_H{0}".format(gi), sec_ox + x_ins,
                     oy + lvl_bu + SPECIAL_OFFSET)
    try:
        dlog("SLOPE_BEAM_LINK", label=label, x=x_ins, gap=gi, block=blk_std,
             top=top, bot=bot, n_levels=n_lv, jacktop_slab=jt_s,
             jacktop_beam=jt_b, y_conn=(y_conn if blk_low else "-"),
             block_low=(blk_low if blk_low else "-"), upper_beam_lvl=lvl_bu)
    except Exception:
        pass


def find_common_jacks(h, st, beam_h, step=10, jack_min=190, jack_max=400):
    """슬래브와 보 하부가 동시에 풀리는 잭 목록. 10mm 단위 우선, 없으면 1mm."""
    for _st in (int(step), 1):
        vals = [j for j in range(int(jack_min), int(jack_max) + 1, _st)
                if calc_section(h, st, jack_fixed=j)
                and calc_section(h - beam_h, 84, jack_fixed=j)]
        if vals:
            return vals
    return []


def calc_section_pair_common_jack(h, st, beam_h, jack_user=None):
    """
    슬래브와 보가 '같은 잭'을 쓰는 단면 조합을 찾는다.

    경사+보 단면은 두 그룹의 base_total 차이가 1725 배수여야 보-슬래브
    수평재가 성립한다. base_total = jack + n*1725 이므로 잭이 같아야 한다
    (190~400 범위에서 jack 이 1725 만큼 차이날 수는 없으므로).

    - jack_user 로 둘 다 풀리면 그대로 사용
    - 안 풀리면 둘 다 풀리는 잭 중 요청값에 가장 가까운 값으로 대체
    반환: (sec_slab, sec_beam, used_jack, fallback)
          공통 해가 없으면 (None, None, None, False)
    """
    if jack_user is not None:
        _ju = int(jack_user)
        s = calc_section(h, st, jack_user=_ju)
        b = calc_section(h - beam_h, 84, jack_user=_ju)
        if s and b:
            return s, b, _ju, False

    cands = find_common_jacks(h, st, beam_h)
    if not cands:
        return None, None, None, False

    if jack_user is None:
        # 기존 calc_section_pair 와 같은 선호 순서: 300~350 → 190~299 → 350~400
        pref = ([j for j in cands if 300 <= j <= 350]
                or [j for j in cands if j < 300]
                or cands)
        best = pref[0]
        fb = False
    else:
        best = min(cands, key=lambda j: (abs(j - int(jack_user)), j))
        fb = (best != int(jack_user))

    s = calc_section(h, st, jack_fixed=best)
    b = calc_section(h - beam_h, 84, jack_fixed=best)
    if not (s and b):
        return None, None, None, False
    return s, b, best, fb


def generate_mgt_slope_beam(filepath, left_coords, beam_coords, right_coords,
                            aa_spacings, bb_coords, bb_spacings,
                            sec_slab, sec_beam, floor_levels,
                            base_total_slab, base_total_beam, load_data=None):
    """하부 경사 + 보 MGT — 도면(draw_dongbari_slope_beam)과 같은 구조로 모델링."""
    def mm2m(v):
        return round(v / 1000.0, 6)

    xs = [float(c) for c in (list(left_coords) + list(beam_coords) + list(right_coords))]
    ys = [float(c) for c in bb_coords]
    nx = len(xs); ny = len(ys)
    nxl = len(left_coords); nxb = len(beam_coords)
    beam_lo = nxl; beam_hi = nxl + nxb - 1

    def is_beam(xi):
        return beam_lo <= xi <= beam_hi

    # ── 기둥별 구성 (Y방향은 평탄이므로 X 에만 의존) ──
    col = {}
    for xi in range(nx):
        _s = sec_beam if is_beam(xi) else sec_slab
        bt = base_total_beam if is_beam(xi) else base_total_slab
        up = _s["upper"]; tp = _s["top"]
        fr = float(floor_levels.get(xs[xi], 0.0))
        jl, ul, nl, err = solve_stair_jack_composition(bt - fr)
        jacktop = bt - nl * 1725 - ul
        z = [jacktop]
        if ul > 0:
            z.append(jacktop + ul)
        for k in range(1, nl + 1):
            z.append(jacktop + ul + k * 1725)
        if up > 0:
            z.append(bt + up)
        ztop = bt + up + tp
        z.append(ztop)
        col[xi] = {"fr": fr, "n": nl, "jack": jl, "upper_local": ul,
                   "jacktop": jacktop, "ztop": ztop, "beam": is_beam(xi),
                   "zset": set(z), "zbase": set(round(v, 6) for v in z)}

    # 하부 가변구간 링크 레벨을 양쪽 기둥에 절점으로 추가
    for xi in range(nx - 1):
        y_conn = max(col[xi]["jacktop"], col[xi + 1]["jacktop"])
        col[xi]["zset"].add(y_conn)
        col[xi + 1]["zset"].add(y_conn)

    # 보 상부재 레벨(도면의 특수 블록) — 경계 슬래브 기둥에 절점 추가
    if sec_beam["upper"] > 0:
        _lvl_bu = base_total_beam + sec_beam["upper"]
        _lim = base_total_slab + sec_slab["upper"]
        for xi in (beam_lo - 1, beam_hi + 1):
            if 0 <= xi < nx and not is_beam(xi):
                if col[xi]["jacktop"] + 1e-6 < _lvl_bu < _lim - 1e-6:
                    col[xi]["zset"].add(_lvl_bu)

    for xi in range(nx):
        col[xi]["z"] = sorted(col[xi]["zset"])

    # ── 절점 ──
    lines = ["*NODE    ; Nodes", "; iNO, X, Y, Z"]
    node_id = 1
    node_map = {}
    floor_nodes = []
    for yi in range(ny):
        for xi in range(nx):
            c = col[xi]
            lines.append("{0}, {1}, {2}, {3}".format(
                node_id, mm2m(xs[xi]), mm2m(ys[yi]), mm2m(c["fr"])))
            node_map[("fl", xi, yi)] = node_id
            floor_nodes.append(node_id)
            node_id += 1
            for z in c["z"]:
                lines.append("{0}, {1}, {2}, {3}".format(
                    node_id, mm2m(xs[xi]), mm2m(ys[yi]), mm2m(z)))
                node_map[(xi, yi, round(z, 3))] = node_id
                node_id += 1

    def nd(xi, yi, z):
        return node_map.get((xi, yi, round(z, 3)))

    def conn_x(a, b):
        za = set(v for v in col[a]["zset"] if v < col[a]["ztop"] - 1e-6)
        zb = set(v for v in col[b]["zset"] if v < col[b]["ztop"] - 1e-6)
        return sorted(za & zb)

    def conn_y(xi):
        c = col[xi]
        return sorted(v for v in c["zset"]
                      if round(v, 6) in c["zbase"] and v < c["ztop"] - 1e-6)

    # ── 부재 ──
    lines += ["", "*ELEMENT    ; Elements",
              "; iEL, TYPE, iMAT, iPRO, iN1, iN2, ANGLE, iSUB, EXVAL, iOPT(EXVAL2)"]
    el_id = 1
    release_els = []

    # 수직재
    for yi in range(ny):
        for xi in range(nx):
            zl = col[xi]["z"]
            lines.append("{0}, BEAM  ,    2,     6,    {1},    {2},    0".format(
                el_id, node_map[("fl", xi, yi)], nd(xi, yi, zl[0])))
            el_id += 1
            for k in range(len(zl) - 1):
                ipro = 6 if k == len(zl) - 2 else 1
                lines.append("{0}, BEAM  ,    1,     {1},    {2},    {3},    0".format(
                    el_id, ipro, nd(xi, yi, zl[k]), nd(xi, yi, zl[k + 1])))
                el_id += 1

    # 수평재 X
    x_panels = {}
    for xi in range(nx - 1):
        zc = conn_x(xi, xi + 1)
        for yi in range(ny):
            x_panels[(xi, yi)] = zc
            for z in zc:
                lines.append("{0}, BEAM  ,    2,     2,    {1},    {2},    0".format(
                    el_id, nd(xi, yi, z), nd(xi + 1, yi, z)))
                release_els.append(el_id); el_id += 1

    # 수평재 Y
    y_panels = {}
    for xi in range(nx):
        zc = conn_y(xi)
        for yi in range(ny - 1):
            y_panels[(xi, yi)] = zc
            for z in zc:
                lines.append("{0}, BEAM  ,    2,     2,    {1},    {2},    0".format(
                    el_id, nd(xi, yi, z), nd(xi, yi + 1, z)))
                release_els.append(el_id); el_id += 1

    # ── 가새 ──
    def _side_of(side_idx, first):
        if first == "l":
            return "l" if side_idx % 4 == 0 else ("r" if side_idx % 4 == 2 else None)
        return "r" if side_idx % 4 == 0 else ("l" if side_idx % 4 == 2 else None)

    def _brace_rule(xi):
        """스팬 xi 의 (side_idx, first_side). gap 구간은 (None, None)."""
        if xi <= nxl - 2:
            return (nxl - 2 - xi), "l"      # 좌슬래브: 보쪽 끝에서부터
        if xi == nxl - 1:
            return None, None               # 좌 gap
        if xi <= beam_hi - 1:
            return (xi - beam_lo), "l"      # 보 하부
        if xi == beam_hi:
            return None, None               # 우 gap
        return (xi - (beam_hi + 1)), "r"    # 우슬래브

    for xi in range(nx - 1):
        sp = int(round(aa_spacings[xi])) if xi < len(aa_spacings) else 0
        if sp not in BRACE_H:
            continue
        si, first = _brace_rule(xi)
        if si is None:
            continue
        side = _side_of(si, first)
        if not side:
            continue
        for yi in range(ny):
            zc = x_panels.get((xi, yi), [])
            for k in range(len(zc) - 1):
                vh = int(round(zc[k + 1] - zc[k]))
                if vh not in BRACE_V:
                    continue
                if side == "l":
                    n1 = nd(xi, yi, zc[k]); n2 = nd(xi + 1, yi, zc[k + 1])
                else:
                    n1 = nd(xi + 1, yi, zc[k]); n2 = nd(xi, yi, zc[k + 1])
                lines.append("{0}, BEAM  ,    2,     3,    {1},    {2},    0".format(
                    el_id, n1, n2))
                release_els.append(el_id); el_id += 1

    for yi in range(ny - 1):
        sp = int(round(bb_spacings[yi])) if yi < len(bb_spacings) else 0
        if sp not in BRACE_H:
            continue
        r = mgt_y_brace_class(bb_spacings, ny - 1)[yi]   # 도면과 동일
        if r is None:
            continue
        for xi in range(nx):
            zc = y_panels.get((xi, yi), [])
            for k in range(len(zc) - 1):
                vh = int(round(zc[k + 1] - zc[k]))
                if vh not in BRACE_V:
                    continue
                if r == 0:
                    n1 = nd(xi, yi, zc[k]); n2 = nd(xi, yi + 1, zc[k + 1])
                else:
                    n1 = nd(xi, yi + 1, zc[k]); n2 = nd(xi, yi, zc[k + 1])
                lines.append("{0}, BEAM  ,    2,     3,    {1},    {2},    0".format(
                    el_id, n1, n2))
                release_els.append(el_id); el_id += 1

    # ── 구속 / 단부해제 ──
    lines += ["", "*CONSTRAINT", "; NODE_LIST, CONST, GROUP"]
    for nid in floor_nodes:
        lines.append("{0}, 111000".format(nid))

    lines += ["", "*FRAME-RLS",
              "; ELEM_LIST, bVALUE, FLAG-i, Fxi, Fyi, Fzi, Mxi, Myi, Mzi",
              ";                    FLAG-j, Fxj, Fyj, Fzj, Mxj, Myj, Mzj, GROUP"]
    for el in release_els:
        lines.append("   {0},  NO, 000011, 0, 0, 0, 0, 0.1, 0.1".format(el))
        lines.append("             000011, 0, 0, 0, 0, 0.1, 0.1, ")

    # ── 하중 ──
    if load_data is not None:
        top_slab_nodes = []
        top_beam_nodes = []
        for yi in range(ny):
            for xi in range(nx):
                _n = nd(xi, yi, col[xi]["ztop"])
                if _n is None:
                    continue
                if col[xi]["beam"]:
                    top_beam_nodes.append(_n)
                else:
                    top_slab_nodes.append(_n)
        lines += make_load_block(load_data, top_slab_nodes, top_beam_nodes,
                                 elem_ids=range(1, el_id))

    with open(filepath, "w", encoding="utf-8") as f:
        f.write("\n".join(lines))
    try:
        dlog("MGT_SLOPE_BEAM", path=filepath, nodes=node_id - 1,
             elements=el_id - 1, nx=nx, ny=ny, nxl=nxl, nxb=nxb,
             base_slab=base_total_slab, base_beam=base_total_beam)
    except Exception:
        pass
    print("MGT(경사+보) 생성: {0}, 노드:{1}, 부재:{2}".format(
        filepath, node_id - 1, el_id - 1))


def generate_mgt_stair_beam(filepath, left_coords, beam_coords, right_coords,
                            aa_spacings, bb_coords, bb_spacings,
                            sec_slab, sec_beam, fl_aa, fl_bb,
                            base_total_slab, base_total_beam,
                            cc_left="AA", load_data=None):
    # 계단실 + 상부 보 MGT. 도면(draw_dongbari_stair_beam)과 같은 규칙.
    #   X : 좌슬래브 / 보 하부 / 우슬래브 (generate_mgt_slope_beam 과 같음)
    #   Y : 두 플라이트 행 그룹 (generate_mgt_stair 와 같음)
    def mm2m(v):
        return round(v / 1000.0, 6)

    xs = [float(c) for c in (list(left_coords) + list(beam_coords) + list(right_coords))]
    ys = [float(c) for c in bb_coords]
    nx = len(xs); ny = len(ys)
    nxl = len(left_coords); nxb = len(beam_coords)
    beam_lo = nxl; beam_hi = nxl + nxb - 1

    def is_beam(xi):
        return beam_lo <= xi <= beam_hi

    _lg, _rg, _ = split_cc_groups(ys, bb_spacings)
    right_set = set(_rg)
    _split_span = len(_lg) - 1
    fl_left = fl_aa if str(cc_left).upper() == "AA" else fl_bb
    fl_right = fl_bb if str(cc_left).upper() == "AA" else fl_aa

    # ── 수직재별 구성 ──
    col = {}
    for yi in range(ny):
        _fl = fl_right if ys[yi] in right_set else fl_left
        for xi in range(nx):
            _s = sec_beam if is_beam(xi) else sec_slab
            bt = base_total_beam if is_beam(xi) else base_total_slab
            up = _s["upper"]; tp = _s["top"]
            fr = float(_fl.get(xs[xi], 0.0))
            jl, ul, nl, err = solve_stair_jack_composition(bt - fr)
            jacktop = bt - nl * 1725 - ul
            z = [jacktop]
            if ul > 0:
                z.append(jacktop + ul)
            for k in range(1, nl + 1):
                z.append(jacktop + ul + k * 1725)
            if up > 0:
                z.append(bt + up)
            ztop = bt + up + tp
            z.append(ztop)
            col[(xi, yi)] = {"fr": fr, "n": nl, "jack": jl, "upper_local": ul,
                             "jacktop": jacktop, "ztop": ztop,
                             "beam": is_beam(xi), "err": err,
                             "zset": set(z),
                             "zbase": set(round(v, 6) for v in z)}

    # ── 하부 가변구간 연결 (X, Y 모두 잭 상단 중 높은 쪽) ──
    def _add_link(a, b):
        y_conn = max(col[a]["jacktop"], col[b]["jacktop"])
        col[a]["zset"].add(y_conn)
        col[b]["zset"].add(y_conn)

    for yi in range(ny):
        for xi in range(nx - 1):
            _add_link((xi, yi), (xi + 1, yi))
    for xi in range(nx):
        for yi in range(ny - 1):
            _add_link((xi, yi), (xi, yi + 1))

    # 보 상부재 레벨(도면 특수 블록) - 경계 슬래브 수직재에 절점 추가
    if sec_beam["upper"] > 0:
        _lvl_bu = base_total_beam + sec_beam["upper"]
        _lim = base_total_slab + sec_slab["upper"]
        for yi in range(ny):
            for xi in (beam_lo - 1, beam_hi + 1):
                if 0 <= xi < nx and not is_beam(xi):
                    c = col[(xi, yi)]
                    if c["jacktop"] + 1e-6 < _lvl_bu < _lim - 1e-6:
                        c["zset"].add(_lvl_bu)

    for key in col:
        col[key]["z"] = sorted(col[key]["zset"])

    # ── 절점 ──
    lines = ["*NODE    ; Nodes", "; iNO, X, Y, Z"]
    node_id = 1
    node_map = {}
    floor_nodes = []
    for yi in range(ny):
        for xi in range(nx):
            c = col[(xi, yi)]
            lines.append("{0}, {1}, {2}, {3}".format(
                node_id, mm2m(xs[xi]), mm2m(ys[yi]), mm2m(c["fr"])))
            node_map[("fl", xi, yi)] = node_id
            floor_nodes.append(node_id)
            node_id += 1
            for z in c["z"]:
                lines.append("{0}, {1}, {2}, {3}".format(
                    node_id, mm2m(xs[xi]), mm2m(ys[yi]), mm2m(z)))
                node_map[(xi, yi, round(z, 3))] = node_id
                node_id += 1

    def nd(xi, yi, z):
        return node_map.get((xi, yi, round(z, 3)))

    def conn(a, b):
        za = set(v for v in col[a]["zset"] if v < col[a]["ztop"] - 1e-6)
        zb = set(v for v in col[b]["zset"] if v < col[b]["ztop"] - 1e-6)
        return sorted(za & zb)

    def conn_y(a, b, yi):
        zc = conn(a, b)
        if yi == _split_span:            # 두 플라이트 사이: 공통 절점 전부
            return zc
        return [z for z in zc if round(z, 6) in col[a]["zbase"]
                and round(z, 6) in col[b]["zbase"]]

    # ── 부재 ──
    lines += ["", "*ELEMENT    ; Elements",
              "; iEL, TYPE, iMAT, iPRO, iN1, iN2, ANGLE, iSUB, EXVAL, iOPT(EXVAL2)"]
    el_id = 1
    release_els = []

    for yi in range(ny):
        for xi in range(nx):
            zl = col[(xi, yi)]["z"]
            lines.append("{0}, BEAM  ,    2,     6,    {1},    {2},    0".format(
                el_id, node_map[("fl", xi, yi)], nd(xi, yi, zl[0])))
            el_id += 1
            for k in range(len(zl) - 1):
                ipro = 6 if k == len(zl) - 2 else 1
                lines.append("{0}, BEAM  ,    1,     {1},    {2},    {3},    0".format(
                    el_id, ipro, nd(xi, yi, zl[k]), nd(xi, yi, zl[k + 1])))
                el_id += 1

    x_panels = {}
    for yi in range(ny):
        for xi in range(nx - 1):
            zc = conn((xi, yi), (xi + 1, yi))
            x_panels[(xi, yi)] = zc
            for z in zc:
                lines.append("{0}, BEAM  ,    2,     2,    {1},    {2},    0".format(
                    el_id, nd(xi, yi, z), nd(xi + 1, yi, z)))
                release_els.append(el_id); el_id += 1

    y_panels = {}
    for xi in range(nx):
        for yi in range(ny - 1):
            zc = conn_y((xi, yi), (xi, yi + 1), yi)
            y_panels[(xi, yi)] = zc
            for z in zc:
                lines.append("{0}, BEAM  ,    2,     2,    {1},    {2},    0".format(
                    el_id, nd(xi, yi, z), nd(xi, yi + 1, z)))
                release_els.append(el_id); el_id += 1

    # ── 가새 X (도면: 좌슬래브는 보 쪽 끝부터, 보 하부, 우슬래브) ──
    def _side_of(side_idx, first):
        if first == "l":
            return "l" if side_idx % 4 == 0 else ("r" if side_idx % 4 == 2 else None)
        return "r" if side_idx % 4 == 0 else ("l" if side_idx % 4 == 2 else None)

    def _brace_rule(xi):
        if xi <= nxl - 2:
            return (nxl - 2 - xi), "l"
        if xi == nxl - 1:
            return None, None
        if xi <= beam_hi - 1:
            return (xi - beam_lo), "l"
        if xi == beam_hi:
            return None, None
        return (xi - (beam_hi + 1)), "r"

    for xi in range(nx - 1):
        sp = int(round(aa_spacings[xi])) if xi < len(aa_spacings) else 0
        if sp not in BRACE_H:
            continue
        si, first = _brace_rule(xi)
        if si is None:
            continue
        side = _side_of(si, first)
        if not side:
            continue
        for yi in range(ny):
            zc = x_panels.get((xi, yi), [])
            for k in range(len(zc) - 1):
                vh = int(round(zc[k + 1] - zc[k]))
                if vh not in BRACE_V:
                    continue
                if side == "l":
                    n1 = nd(xi, yi, zc[k]); n2 = nd(xi + 1, yi, zc[k + 1])
                else:
                    n1 = nd(xi + 1, yi, zc[k]); n2 = nd(xi, yi, zc[k + 1])
                lines.append("{0}, BEAM  ,    2,     3,    {1},    {2},    0".format(
                    el_id, n1, n2))
                release_els.append(el_id); el_id += 1

    # ── 가새 Y (= 평면/B-B 도면) ──
    _ybc = mgt_y_brace_class(bb_spacings, ny - 1)
    for yi in range(ny - 1):
        r = _ybc[yi]
        if r is None:
            continue
        for xi in range(nx):
            zc = y_panels.get((xi, yi), [])
            for k in range(len(zc) - 1):
                vh = int(round(zc[k + 1] - zc[k]))
                if vh not in BRACE_V:
                    continue
                if r == 0:
                    n1 = nd(xi, yi, zc[k]); n2 = nd(xi, yi + 1, zc[k + 1])
                else:
                    n1 = nd(xi, yi + 1, zc[k]); n2 = nd(xi, yi, zc[k + 1])
                lines.append("{0}, BEAM  ,    2,     3,    {1},    {2},    0".format(
                    el_id, n1, n2))
                release_els.append(el_id); el_id += 1

    # ── 구속 / 단부해제 ──
    lines += ["", "*CONSTRAINT", "; NODE_LIST, CONST, GROUP"]
    for nid in floor_nodes:
        lines.append("{0}, 111000".format(nid))
    lines += ["", "*FRAME-RLS",
              "; ELEM_LIST, bVALUE, FLAG-i, Fxi, Fyi, Fzi, Mxi, Myi, Mzi",
              ";                    FLAG-j, Fxj, Fyj, Fzj, Mxj, Myj, Mzj, GROUP"]
    for el in release_els:
        lines.append("   {0},  NO, 000011, 0, 0, 0, 0, 0.1, 0.1".format(el))
        lines.append("             000011, 0, 0, 0, 0, 0.1, 0.1, ")

    # ── 하중 (슬래브 / 보 유헤드 최상단) ──
    if load_data is not None:
        top_slab_nodes = []
        top_beam_nodes = []
        for yi in range(ny):
            for xi in range(nx):
                c = col[(xi, yi)]
                _n = nd(xi, yi, c["ztop"])
                if _n is None:
                    continue
                if c["beam"]:
                    top_beam_nodes.append(_n)
                else:
                    top_slab_nodes.append(_n)
        lines += make_load_block(load_data, top_slab_nodes, top_beam_nodes,
                                 elem_ids=range(1, el_id))

    with open(filepath, "w", encoding="utf-8") as f:
        f.write("\n".join(lines))
    try:
        dlog("MGT_STAIR_BEAM", path=filepath, nodes=node_id - 1,
             elements=el_id - 1, nx=nx, ny=ny, nxl=nxl, nxb=nxb,
             base_slab=base_total_slab, base_beam=base_total_beam,
             cc_left=cc_left, split_span=_split_span)
    except Exception:
        pass
    print(u"MGT(계단실+보) 생성: {0}, 노드:{1}, 부재:{2}".format(
        filepath, node_id - 1, el_id - 1))
    return True


def draw_dongbari_slope_beam(ms, ox, oy, db, prof, mgt_path, dan_idx=None):
    """
    하부 경사 + 보 있는 단면 도면 생성.

    - X(A-A)만 경사, Y(B-B)는 평탄으로 본다.
    - 상부(상부재 + 유헤드)는 슬래브/보 그룹 각각 고정, 하단(잭 + 하부재 +
      P17)만 위치별로 재분해해 경사를 흡수한다 - 계단실과 같은 방식.
    - 두 그룹이 같은 잭을 공유해야 보-슬래브 수평재가 성립한다. 다르면 중단.
    - 층고는 실제 수직재 위치 기준(h_eff) - 슬래브 전용 경사와 동일 규칙.
    """
    ls = float(db["ls"]); hl = float(db["hl"])
    ys = float(db["ys"]); hy = float(db["hy"])
    h  = float(db["h"]);  st = float(db["st"])
    rs         = float(db.get("rs") or 0)
    beam_w     = float(db.get("beam_w") or 0)
    beam_h     = float(db.get("beam_h") or 0)
    beam_gap   = float(db.get("beam_gap") or 305)
    beam_gap_r = float(db.get("beam_gap_r") or beam_gap)
    _jack_raw  = db.get("jack_user")
    _jack_user = int(_jack_raw) if _jack_raw else None

    total_ls = ls + beam_w + rs
    if abs(total_ls - float(prof["width"])) > 50.0:
        print(u"[경사/보] LS+보폭+RS={0:.0f} 와 하부읽기 구간폭={1:.0f} 이 다릅니다. "
              u"입력값 기준으로 배치합니다.".format(total_ls, prof["width"]))

    beam_result = calc_spacing_with_beam(ls, rs, beam_w, beam_gap, hl,
                                         beam_gap_r=beam_gap_r)
    if beam_result[0] is None:
        print(u"[경사/보] X방향 배치 계산 실패 - LS/RS/보폭/gap 확인")
        try:
            messagebox.showwarning(
                u"도면 생성 건너뜀",
                u"경사+보 단면: X방향 배치 계산이 실패했습니다.\n\n"
                u"LS={0:.0f}, RS={1:.0f}, 보폭={2:.0f}, gap={3:.0f}/{4:.0f}".format(
                    ls, rs, beam_w, beam_gap, beam_gap_r))
        except Exception:
            pass
        return 0
    left_gap, aa_coords, aa_spacings, left_sp, right_sp, right_gap, beam_half = beam_result

    bb_gap, bb_coords = get_coords(ys, hy)
    _, bb_spacings = calc_spacing(ys, hy)
    if bb_coords is None:
        print(u"[경사/보] Y방향 배치 계산 실패 - YS/HY 확인")
        return 0

    x_off = ls + beam_w / 2.0          # 보 중심 기준 좌표 -> 구간 좌측 끝 기준
    left_coords  = [c for c in aa_coords if c < -beam_half]
    beam_coords  = [-beam_half + k * 609.0
                    for k in range(get_beam_vert_count(beam_w))]
    right_coords = [c for c in aa_coords if c > +beam_half]
    beam_spacings = [609] * (len(beam_coords) - 1)

    # -- 바닥 레벨: 실제 수직재 위치에서 읽고 가장 낮은 바닥을 0 기준으로 --
    _raw = {}
    for c in aa_coords:
        _raw[float(c)] = slope_level_at(prof, prof["x_min"] + float(c) + x_off)
    _lv_min = min(_raw.values())
    _delta = _lv_min - prof["y_min"]
    h_eff = float(h) - _delta
    floor_levels = {x: (_raw[x] - _lv_min) for x in _raw}

    # 슬래브·보는 같은 잭을 써야 절점 격자가 맞는다. 지정 잭으로 공통 해가
    # 없으면 가장 가까운 공통 잭으로 자동 대체한다(계단실과 동일한 폴백).
    sec_slab, sec_beam, _jack_used, _jack_fb = calc_section_pair_common_jack(
        h_eff, st, beam_h, jack_user=_jack_user)
    if sec_slab is None or sec_beam is None:
        print(u"[경사/보] 단면 계산 실패 - 슬래브와 보가 동시에 풀리는 잭이 "
              u"없습니다 (유효층고 {0:.1f} / 슬래브 {1:.0f} / 보높이 {2:.0f})".format(
                  h_eff, st, beam_h))
        _s_ok = [j for j in range(190, 401, 10) if calc_section(h_eff, st, jack_fixed=j)]
        _b_ok = [j for j in range(190, 401, 10)
                 if calc_section(h_eff - beam_h, 84, jack_fixed=j)]
        print(u"  슬래브 가능 잭: {0}".format(_s_ok if _s_ok else u"없음"))
        print(u"  보 가능 잭    : {0}".format(_b_ok if _b_ok else u"없음"))
        try:
            dlog("SLOPE_BEAM_NO_COMMON_JACK", h_eff=h_eff, st=st, beam_h=beam_h,
                 slab_jacks=_s_ok, beam_jacks=_b_ok)
        except Exception:
            pass
        try:
            messagebox.showwarning(
                u"도면 생성 건너뜀",
                u"경사+보 단면: 슬래브와 보가 동시에 성립하는 잭이 없습니다.\n\n"
                u"유효층고={0:.0f}, 슬래브={1:.0f}, 보높이={2:.0f}\n\n"
                u"슬래브 가능 잭: {3}\n보 가능 잭: {4}\n\n"
                u"층고 / 슬래브두께 / 보높이를 조정해주세요.".format(
                    h_eff, st, beam_h,
                    (u", ".join(str(j) for j in _s_ok) if _s_ok else u"없음"),
                    (u", ".join(str(j) for j in _b_ok) if _b_ok else u"없음")))
        except Exception:
            pass
        return 0
    if _jack_fb:
        print(u"[경사/보] 잭 {0}mm 로는 슬래브·보 공통 해가 없어 {1}mm 로 "
              u"대체했습니다. (가능한 공통 잭: {2})".format(
                  _jack_user, _jack_used,
                  u", ".join(str(j) for j in find_common_jacks(h_eff, st, beam_h))))
        try:
            dlog("SLOPE_BEAM_JACK_FALLBACK", requested=_jack_user, used=_jack_used,
                 slab_top=sec_slab["top"], beam_top=sec_beam["top"])
        except Exception:
            pass
    if int(sec_slab["jack"]) != int(sec_beam["jack"]):
        print(u"[경사/보] 슬래브 잭({0})과 보 잭({1})이 달라 절점 격자가 어긋납니다.".format(
            sec_slab["jack"], sec_beam["jack"]))
        try:
            messagebox.showwarning(
                u"도면 생성 건너뜀",
                u"경사+보 단면: 슬래브 잭 {0} / 보 잭 {1} 이 달라\n"
                u"보-슬래브 수평재가 성립하지 않습니다.\n\n"
                u"잭값을 직접 지정하거나 층고/보높이를 조정해주세요.".format(
                    sec_slab["jack"], sec_beam["jack"]))
        except Exception:
            pass
        return 0

    base_total_slab = sec_slab["jack"] + sec_slab["n_p17"] * 1725
    base_total_beam = sec_beam["jack"] + sec_beam["n_p17"] * 1725

    try:
        dlog_section("SLOPE_BEAM dan_idx={0}".format(dan_idx))
        dlog("SLOPE_BEAM_INPUT", ls=ls, rs=rs, beam_w=beam_w, beam_h=beam_h,
             total_ls=total_ls, prof_width=prof["width"], hl=hl, ys=ys, hy=hy,
             h=h, h_eff=h_eff, delta=_delta, st=st,
             gap_l=beam_gap, gap_r=beam_gap_r, jack_user=_jack_user,
             drop=(prof["y_max"] - prof["y_min"]))
        dlog("SLOPE_BEAM_SEC", jack=sec_slab["jack"],
             n_slab=sec_slab["n_p17"], upper_slab=sec_slab["upper"],
             top_slab=sec_slab["top"], n_beam=sec_beam["n_p17"],
             upper_beam=sec_beam["upper"], top_beam=sec_beam["top"],
             base_slab=base_total_slab, base_beam=base_total_beam,
             diff=(base_total_slab - base_total_beam))
        _rows = []
        for c in aa_coords:
            _grp = "beam" if (-beam_half - 1e-6 <= c <= beam_half + 1e-6) else "slab"
            _bt = base_total_beam if _grp == "beam" else base_total_slab
            _jl, _ul, _nl, _jt, _er = slope_column_composition(
                _bt, floor_levels[float(c)])
            _rows.append([c + x_off, _grp, floor_levels[float(c)], _jl, _ul, _nl,
                          _jt, "OK" if (190 <= _jl <= 400 and _er == 0) else "WARN"])
        dlog_table("SLOPE_BEAM_COLUMNS",
                   ["x", "group", "floor", "jack", "upper_local",
                    "n_p17", "jacktop", "status"], _rows)
    except Exception:
        pass

    # -- 잭 범위 확인(그룹별) --
    _fl_slab = dict((c, floor_levels[float(c)]) for c in (left_coords + right_coords))
    _fl_beam = dict((c, floor_levels[float(c)]) for c in beam_coords)
    if not check_jack_range(_fl_slab, base_total_slab):
        print(u"[경사/보] 사용자가 중단(슬래브 잭 범위)")
        return 0
    if not check_jack_range(_fl_beam, base_total_beam):
        print(u"[경사/보] 사용자가 중단(보 잭 범위)")
        return 0

    # -- 하부 미지지 구간 검사 --
    # 그룹 경계(보-슬래브 gap)에 걸리는 수평재는 그룹 내부 재현으로는 안 잡히므로
    # draw_beam_connect_slope 와 같은 규칙으로 계산해 넣어준다(과다 경고 방지).
    def _gap_link_levels(_base_a, _fr_a, _base_b, _fr_b):
        _ja, _ua, _na, _jta, _ea = slope_column_composition(_base_a, _fr_a)
        _jb, _ub, _nb, _jtb, _eb = slope_column_composition(_base_b, _fr_b)
        _top = min(_base_a, _base_b)
        _bot = max(_base_a - _na * 1725, _base_b - _nb * 1725)
        _out = []
        _y = _bot
        while _y <= _top + 1e-6:
            _out.append(_y); _y += 1725
        _yc = max(_jta, _jtb)
        if _yc < _bot - 1e-6:
            _out.append(_yc)
        return _out

    _extra = {}
    def _add_extra(_x, _levels):
        _k = float(_x)
        if _k not in _extra:
            _extra[_k] = []
        _extra[_k].extend(_levels)

    if left_coords and beam_coords:
        _gl = _gap_link_levels(
            base_total_slab, floor_levels[float(left_coords[-1])],
            base_total_beam, floor_levels[float(beam_coords[0])])
        _add_extra(left_coords[-1], _gl)
        _add_extra(beam_coords[0], _gl)
    if right_coords and beam_coords:
        _gl = _gap_link_levels(
            base_total_slab, floor_levels[float(right_coords[0])],
            base_total_beam, floor_levels[float(beam_coords[-1])])
        _add_extra(right_coords[0], _gl)
        _add_extra(beam_coords[-1], _gl)

    for _lbl, _cs, _bt, _up in (
            (u"A-A 좌슬래브", left_coords, base_total_slab, sec_slab["upper"]),
            (u"A-A 보하부", beam_coords, base_total_beam, sec_beam["upper"]),
            (u"A-A 우슬래브", right_coords, base_total_slab, sec_slab["upper"])):
        if not check_lower_link(_cs, floor_levels, _bt, upper=_up,
                                label=_lbl, extra_levels=_extra):
            print(u"[경사/보] 사용자가 중단(하부 미지지 구간: {0})".format(_lbl))
            return 0

    gap_between = 5000.0

    # ===== 평면도 =====
    plan_left_end = ox
    plan_ox = ox + x_off
    draw_plan_beam(ms, plan_ox, oy, aa_coords, aa_spacings,
                   bb_gap, bb_coords, bb_spacings, ls, rs, beam_w, ys,
                   left_sp, right_sp, left_gap, right_gap, beam_gap,
                   sec_beam, beam_half, beam_gap_r=beam_gap_r)
    draw_dims_plan(ms, plan_left_end, oy, left_gap,
                   [c + x_off for c in aa_coords], aa_spacings,
                   "x", total_ls, ys)
    draw_dims_plan(ms, plan_left_end, oy, bb_gap, bb_coords, bb_spacings,
                   "y", ys, ys)
    draw_plan_markers_beam(ms, plan_left_end, oy, total_ls, ys)

    # ===== A-A (경사) =====
    outline_ox = plan_left_end + total_ls + gap_between
    sec_ox = outline_ox + x_off
    # 외곽 박스 + 경사 바닥선 (원점을 _delta 만큼 내려 슬래브 상단을 맞춘다)
    draw_slope_outline(ms, outline_ox, oy - _delta, prof, prof["y_min"], h)
    # 상부 보/슬래브 라인 + 장선 (외곽 사각형은 위에서 이미 그렸으므로 생략)
    draw_section_outline(ms, outline_ox, oy, total_ls, h_eff, st, "A-A",
                         has_beam=True, beam_x=ls, beam_w=beam_w,
                         beam_h=beam_h, no_rect=True)

    draw_section_stair(ms, sec_ox, oy, sec_slab, left_coords, left_sp,
                       floor_levels, label="A-A",
                       brace_from_right=True, brace_first_side="l")
    draw_section_stair(ms, sec_ox, oy, sec_beam, beam_coords, beam_spacings,
                       floor_levels, label="A-A", uhead="_uhb",
                       brace_first_side="l")
    draw_section_stair(ms, sec_ox, oy, sec_slab, right_coords, right_sp,
                       floor_levels, label="A-A", brace_first_side="r")

    if left_coords and beam_coords:
        draw_beam_connect_slope(
            ms, sec_ox, oy, left_coords[-1], beam_gap,
            base_total_slab, sec_slab["upper"], floor_levels[float(left_coords[-1])],
            base_total_beam, sec_beam["upper"], floor_levels[float(beam_coords[0])],
            label="L")
    if right_coords and beam_coords:
        draw_beam_connect_slope(
            ms, sec_ox, oy, beam_coords[-1], beam_gap_r,
            base_total_slab, sec_slab["upper"], floor_levels[float(right_coords[0])],
            base_total_beam, sec_beam["upper"], floor_levels[float(beam_coords[-1])],
            label="R")

    draw_dims_section(ms, outline_ox, oy, left_gap,
                      [c + x_off for c in aa_coords], aa_spacings,
                      total_ls, h_eff, st, sec_slab,
                      gap_off=300, beam_gap=beam_gap)
    if left_coords:
        draw_section_ss_blocks(ms, sec_ox, oy, sec_slab, left_coords, left_sp,
                               has_beam=True, sec_beam=sec_beam,
                               beam_left_x=beam_coords[0],
                               beam_h=beam_h, beam_gap=beam_gap,
                               beam_half=beam_half,
                               outline_ox=outline_ox, height=h_eff,
                               ls=ls, beam_w=beam_w,
                               floor_rise=floor_levels.get(
                                   float(left_coords[0]), 0.0))

    # ===== B-B (Y방향, 평탄 - 바닥이 가장 낮은 위치 기준) =====
    sec_ox2 = outline_ox + total_ls + gap_between
    draw_section(ms, sec_ox2, oy, sec_slab, bb_coords, bb_spacings, "B-B")
    draw_section_outline(ms, sec_ox2, oy, ys, h_eff, st, "B-B")
    draw_dims_section(ms, sec_ox2, oy, bb_gap, bb_coords, bb_spacings,
                      ys, h_eff, st, sec_slab)
    draw_section_ss_blocks(ms, sec_ox2, oy, sec_slab, bb_coords, bb_spacings)

    generate_mgt_slope_beam(mgt_path, left_coords, beam_coords, right_coords,
                            aa_spacings, bb_coords, bb_spacings,
                            sec_slab, sec_beam, floor_levels,
                            base_total_slab, base_total_beam,
                            load_data=(read_load_data(dan_idx) if dan_idx else None))
    try:
        dlog("SLOPE_BEAM_DONE", mgt=mgt_path, total_ls=total_ls, ys=ys)
    except Exception:
        pass

    return total_ls + gap_between + total_ls + gap_between + ys


# ============================================================
# 상부 경사 — 도면 생성
# ============================================================
# 바닥이 평탄하므로 잭은 전 구간 공통이고, 수평재 격자 jack + i*1725 도
# 모든 기둥에서 일치한다. P17 개수만 위치별로 달라져 짧은 기둥이 위에서
# 먼저 끊기므로, 수평재/가새는 "양쪽 다 부재가 있는 레벨"에만 넣는다.

# True  : P17 개수가 달라 상부재 상단이 어긋난 스팬에도 낮은 쪽 레벨에 한 단 건다
# False : 걸지 않고 비운다(미지지 경고만)
UPSLOPE_LINK_ODD = True


def upslope_h_at(h_high, drop, high, length, x):
    """직선 1구간 경사에서 위치 x 의 슬래브 상단 레벨.
    high="R" 이면 x=length 쪽이 높고, "L" 이면 x=0 쪽이 높다."""
    length = float(length)
    if length <= 0:
        return float(h_high)
    r = (1.0 - float(x) / length) if str(high).upper() == "R" else (float(x) / length)
    return float(h_high) - float(drop) * r


UPSLOPE_BEAM_MIN_RISE = 100.0     # 바닥에서 이만큼 위의 수평선부터 보 하단 후보
UPSLOPE_BEAM_SNAP     = 30.0      # 보 하단 끝에서 이 안의 수직선에 좌/우면을 맞춘다


def upslope_detect_beam(horiz, verts, top, base_y, st=None):
    """
    상부 경사 단면 선에서 보(경사와 직교, 하단 수평) 하나를 찾는다.
    horiz : 수평선 [((x0,y),(x1,y)), ...]   verts : 수직선 [((x,ylo),(x,yhi)), ...]
    top   : 슬래브 상단 경사선 ((ax,ay),(bx,by)), ax < bx
    반환  : None(보 없음) / {"error": 사유} /
            {"has_beam", "beam_x0", "beam_w", "beam_h", "ls_l", "rs", "beam_y", "msg"}
    """
    (ax, ay), (bx, by) = top

    def ytop(x):
        return ay + (by - ay) * (float(x) - ax) / (bx - ax)

    cands = []
    for (p, q) in horiz:
        y = float(p[1])
        x0 = min(p[0], q[0]); x1 = max(p[0], q[0])
        if y < float(base_y) + UPSLOPE_BEAM_MIN_RISE:
            continue                         # 바닥선
        if x1 - x0 < 100.0 or x0 < ax - 1.0 or x1 > bx + 1.0:
            continue                         # 구간 밖 / 너무 짧음
        if y >= min(ytop(x0), ytop(x1)) - 1.0:
            continue                         # 슬래브 상단보다 위
        cands.append((x0, x1, y))
    if not cands:
        return None

    # 같은 X 범위끼리 묶고 가장 위의 선(= 보 하단)만 남긴다 (아래는 형틀선)
    groups = []
    for c in sorted(cands, key=lambda c: -c[2]):
        for g in groups:
            if c[0] < g[1] - 1.0 and c[1] > g[0] + 1.0:
                break
        else:
            groups.append(c)
    if len(groups) > 1:
        return {"error": u"보 하단으로 보이는 수평선이 {0}곳입니다 "
                         u"(X {1}).\n상부경사+보는 보 1개만 지원합니다.".format(
                             len(groups), u", ".join(u"{0:.0f}~{1:.0f}".format(
                                 g[0] - ax, g[1] - ax) for g in groups))}
    x0, x1, yb = groups[0]

    # 보 측면 수직선이 있으면 거기에 맞춘다 (보 하단에서 위로 올라가는 선)
    def _snap(xe):
        best = None
        for (p, q) in verts:
            vx = float(p[0]); ylo = min(p[1], q[1]); yhi = max(p[1], q[1])
            if abs(vx - xe) > UPSLOPE_BEAM_SNAP:
                continue
            if ylo > yb + 1.0 or yhi < yb + 10.0:
                continue
            if best is None or abs(vx - xe) < abs(best - xe):
                best = vx
        return xe if best is None else best

    x0 = _snap(x0); x1 = _snap(x1)
    bw = x1 - x0
    bh = ytop((x0 + x1) / 2.0) - yb
    if bw < 150.0:
        return {"error": u"보폭이 {0:.0f} 로 너무 작습니다. 보 하단선을 확인하세요.".format(bw)}
    if st is not None and bh <= float(st) + 1.0:
        return {"error": u"보춤 {0:.0f} 이 슬래브 두께 {1:.0f} 보다 얕습니다.\n"
                         u"보 하단선이 아니라 형틀선이 잡힌 게 아닌지 확인하세요.".format(bh, st)}
    ls_l = x0 - ax
    rs = bx - x1
    msg = (u"\n\n[보] LS {0:.0f} / 보폭 {1:.0f} / RS {2:.0f}\n"
           u"보춤 {3:.0f} (보 중심 슬래브 상단 기준, 하단 수평)".format(ls_l, bw, rs, bh))
    return {"has_beam": True, "beam_x0": ls_l, "beam_w": bw, "beam_h": bh,
            "ls_l": ls_l, "rs": rs, "beam_y": yb - float(base_y), "msg": msg}


def build_upslope_info(line_pairs, tol=1e-3):
    """
    선분 리스트에서 상부 경사 정보를 뽑는다(순수 계산 — ZWCAD 불필요).

    기대 입력: 바닥선(수평) + 경사선 1줄 이상.
      경사선은 위에서부터 슬래브 상단 / 슬래브 하단 / 합판 / 장선 / 멍에 순이며,
      맨 위 두 줄만 두께 산정에 쓴다. 수직선은 무시한다.

    슬래브 두께는 상부 두 선의 '직선 거리'(경사면 직교 거리)다. 도면에서
    수직으로 재면 1/cos 배로 나오므로 cos 를 곱해 환산한다.

    반환: 정보 dict, 실패 시 {"error": 사유}
    """
    horiz = []
    slope = []
    verts = []                             # 보 측면 확인용
    for (x1, y1), (x2, y2) in (line_pairs or []):
        if abs(x2 - x1) < tol:
            verts.append(((x1, min(y1, y2)), (x2, max(y1, y2))))
            continue                       # 수직선(외곽 양 끝 등)은 무시
        a, b = ((x1, y1), (x2, y2)) if x1 <= x2 else ((x2, y2), (x1, y1))
        if abs(b[1] - a[1]) < tol:
            horiz.append((a, b))
        else:
            slope.append((a, b))

    if not horiz:
        return {"error": u"바닥선(수평선)을 찾지 못했습니다.\n"
                         u"바닥선과 경사선을 함께 선택해주세요."}
    if not slope:
        return {"error": u"경사선을 찾지 못했습니다.\n"
                         u"슬래브 상단·하단선이 선택되었는지 확인하세요."}

    base_y = min(min(a[1], b[1]) for a, b in horiz)

    def _y_at(seg, x):
        (ax, ay), (bx, by) = seg
        if abs(bx - ax) < tol:
            return ay
        return ay + (by - ay) * (x - ax) / (bx - ax)

    x_ref = min(a[0] for a, b in slope)
    slope.sort(key=lambda s: -_y_at(s, x_ref))   # 위에서 아래로

    (ax, ay), (bx, by) = slope[0]               # 최상단 = 슬래브 상단
    ls = bx - ax
    if ls <= tol:
        return {"error": u"경사선의 수평 길이를 읽지 못했습니다."}
    dy = by - ay
    drop = abs(dy)
    high = "R" if dy > 0 else "L"
    cosv = ls / ((ls * ls + dy * dy) ** 0.5)
    h = max(ay, by) - base_y                    # 높은 쪽 끝 층고

    st = None
    if len(slope) >= 2:
        st = (_y_at(slope[0], x_ref) - _y_at(slope[1], x_ref)) * cosv

    warn = u""
    if st is not None and st > 400:
        warn = (u"\n\n※ 두께가 {0:.0f} 로 큽니다. 슬래브 상단·하단이 아니라 "
                u"합판/장선/멍에선이 위로 잡힌 게 아닌지 확인하세요.".format(st))
    # 보(경사와 직교, 하단 수평) 인식
    beam = upslope_detect_beam(horiz, verts, slope[0], base_y, st)
    if beam is not None and "error" in beam:
        return {"error": beam["error"]}
    if beam is None and len(horiz) > 1:
        warn += u"\n\n※ 수평선이 {0}개입니다. 가장 낮은 선을 바닥으로 봤습니다.".format(
            len(horiz))

    msg = (u"구간폭 {0:.0f} / 낙차 {1:.1f} / 높은쪽 {2}\n"
           u"층고(높은쪽 끝) {3:.0f} / 경사선 {4}줄\n"
           u"슬래브 두께 {5}{6}".format(
               ls, drop, high, h, len(slope),
               (u"{0:.1f} (직교 거리)".format(st) if st is not None
                else u"미확인 — 경사선이 1줄뿐"), warn))

    out = {"ls": ls, "drop": drop, "high": high, "h": h, "st": st,
           "cos": cosv, "base_y": base_y,
           "n_slope": len(slope), "n_horiz": len(horiz), "msg": msg,
           "has_beam": False}
    if beam is not None:
        out.update(beam)
        out["msg"] = msg + beam["msg"]
    return out


def read_upslope_from_cad():
    """상부 경사 단면을 화면에서 선택받아 읽는다. 취소/실패 시 None."""
    line_pairs, all_points = _pick_cad_line_points()
    if line_pairs is None:
        return None
    info = build_upslope_info(line_pairs)
    if "error" in info:
        messagebox.showwarning(u"인식 실패", info["error"])
        return None
    try:
        dlog("UPSLOPE_READ", ls=info["ls"], drop=info["drop"], high=info["high"],
             h=info["h"], st=(info["st"] if info["st"] is not None else "-"),
             cos=info["cos"], base_y=info["base_y"],
             n_slope=info["n_slope"], n_horiz=info["n_horiz"])
    except Exception:
        pass
    return info


def upslope_cos(drop, length):
    """
    경사선의 수평 대비 cos. 직교 옵셋을 수직 간격으로 환산할 때 쓴다.

    형틀(합판 12 + 장선 50 + 멍에 125)과 슬래브 두께는 경사면에 직교로 재므로,
    도면에서는 경사선을 직교 옵셋한 평행선이 된다. 수직 방향 간격은 1/cos 배다.
    """
    length = float(length); drop = float(drop)
    if length <= 0:
        return 1.0
    return length / ((length * length + drop * drop) ** 0.5)


def upslope_bb_height(db):
    """
    상부 경사 단면의 B-B 기준 층고.

      = 가장 높은 기둥의 동바리 상단(잭+P17+상부재+유헤드)
        + UPSLOPE_FORM_H(187 = 멍에125 + 장선50 + 합판12)
        + 슬래브두께

    도면(draw_dongbari_upper_slope 의 h_bb)과 엑셀 기입이 같은 값을 쓰도록
    한 곳에 모아 둔다. ZWCAD 없이 순수 계산이라 run_vba 에서도 부를 수 있다.

    상부경사가 아니거나 보가 있거나 계산이 안 되면 None — 호출부는 기존
    입력값을 그대로 쓰면 된다.
    """
    try:
        if not db.get("upslope_mode"):
            return None
        if db.get("has_beam"):
            # 상부경사+보: 도면과 같은 배치 계산의 B-B 층고 (슬래브 쪽 가장 높은 기둥)
            _Lb = upslope_beam_layout(db)
            return _Lb["h_bb"] if _Lb.get("ok") else None
        drop = float(db.get("upslope_drop") or 0)
        if drop <= 0:
            return None
        ls = float(db["ls"]); hl = float(db["hl"] or 1219)
        h  = float(db["h"]);  st = float(db["st"])
        high = (db.get("upslope_high") or "R").upper()
        _jr = db.get("jack_user")
        ju  = int(_jr) if _jr else None

        aa_gap, aa_coords = get_coords(ls, hl)
        if not aa_coords:
            return None
        _cos    = upslope_cos(drop, ls)
        _form_v = (st + UPSLOPE_FORM_H) / _cos
        targets = {}
        for c in aa_coords:
            targets[float(c)] = upslope_h_at(h, drop, high, ls, float(c)) - _form_v
        jack, cols = build_upper_slope_columns(targets, jack_user=ju)
        if not cols:
            return None
        head = max(cols[x]["head"] for x in cols)
        return head + UPSLOPE_FORM_H + st
    except Exception:
        return None


def draw_upslope_outline(ms, ox, oy, length, h_high, drop, high, slab_t,
                         with_joist=True):
    """
    상부 경사 A-A 외곽선. 바닥은 수평, 슬래브 상/하단과 형틀 옵셋선(12/62/187)은
    모두 같은 기울기로 그린다. 멍에가 기울어 얹히므로 장선(js50)도 그만큼 회전한다.
    """
    import math
    ox = float(ox); oy = float(oy); length = float(length)
    slab_t = float(slab_t)
    y0 = upslope_h_at(h_high, drop, high, length, 0.0)
    y1 = upslope_h_at(h_high, drop, high, length, length)

    draw_line(ms, ox, oy, ox + length, oy)                 # 바닥(평탄)
    draw_line(ms, ox, oy, ox, oy + y0)                     # 좌측
    draw_line(ms, ox + length, oy, ox + length, oy + y1)   # 우측
    draw_line(ms, ox, oy + y0, ox + length, oy + y1)       # 슬래브 상단(경사)

    # 형틀/슬래브는 경사면에 직교로 재므로 수직 간격은 1/cos 배가 된다.
    _cos = 1.0
    if length > 0:
        _cos = length / ((length * length + (y1 - y0) * (y1 - y0)) ** 0.5)
    for off in (slab_t, slab_t + 12, slab_t + 62, slab_t + 187):
        _v = off / _cos
        draw_line(ms, ox, oy + y0 - _v, ox + length, oy + y1 - _v)

    if not with_joist:
        return

    ang = math.atan2(y1 - y0, length)
    # 장선은 기울어진 멍에 위에 얹히므로 간격 180 은 경사면을 따라 잰다.
    # 수평 투영 스텝은 180 * cos 가 된다.
    _step = 180.0 * _cos
    cx = length / 2.0
    positions = [cx]
    p = cx + _step
    while p <= length:
        positions.append(p); p += _step
    p = cx - _step
    while p >= 0:
        positions.append(p); p -= _step
    for px in positions:
        yy = y0 + (y1 - y0) * (px / length) - (slab_t + 62) / _cos
        insert_block(ms, "js50", ox + px, oy + yy, rotation=ang)


def draw_section_upslope(ms, ox, oy, jack, cols, x_ord, h_spacings,
                         label="A-A", uhead="_uha", brace_from_right=False,
                         brace_sides=None, uhead_map=None):
    """
    상부 경사 단면. cols 는 build_upper_slope_columns() 결과.
    수직재는 위치별 (P17 개수 + 상부재 + 유헤드) 가변, 잭은 전 구간 공통.
    """
    ox = float(ox); oy = float(oy); jack = float(jack)
    upper_name = {1507: "p_15", 1291: "p_12", 1079: "p_10", 863: "p_08",
                  648: "p_06", 432: "p_04", 216: "p_02"}

    # ── 수직재 ──
    for x in x_ord:
        c = cols[x]
        col_x = ox + float(x)
        insert_block(ms, "_jb", col_x, oy)
        insert_block(ms, "p_02v", col_x, oy + jack)
        for i in range(c["n_p17"]):
            insert_block(ms, "p_17", col_x, oy + jack + i * 1725)
        if c["upper"] > 0:
            insert_block(ms, upper_name.get(c["upper"], "p_17"),
                         col_x, oy + c["p17top"])
        insert_block(ms, "jjo", col_x, oy + c["jjo"])
        insert_block(ms, (uhead_map or {}).get(x, uhead), col_x, oy + c["head"])

    spans = upslope_span_links(x_ord, cols, jack)
    n_spans = len(x_ord) - 1

    # ── 수평재 ──
    for k in range(n_spans):
        sp = h_spacings[k] if k < len(h_spacings) else h_spacings[-1]
        a = cols[x_ord[k]]; b = cols[x_ord[k + 1]]
        lv = spans[k]
        _hb = (get_h_block_name_section(sp) if int(round(sp)) in (305, 609, 914, 1219)
               else "_H{0}".format(int(round(sp))))      # 보 옆 gap 이 비표준일 때
        for y in lv:
            insert_block(ms, _hb, ox + float(x_ord[k]), oy + y)

        # 상부재 상단이 어긋난 스팬: 낮은 쪽 레벨에 길이별 블록으로 한 단.
        # (높은 쪽 기둥은 상부재 몸통에 클램프 — 하부 경사 링크와 같은 처리)
        if not UPSLOPE_LINK_ODD:
            continue
        if abs(a["jjo"] - b["jjo"]) < 1e-6:
            continue
        top_done = max(lv) if lv else jack
        lo_jjo = min(a["jjo"], b["jjo"])
        if lo_jjo > top_done + 1e-6:
            insert_block(ms, "_H{0}".format(int(sp)), ox + float(x_ord[k]), oy + lo_jjo)
            try:
                dlog("UPSLOPE_LINK_ODD", label=label, x=x_ord[k], span=sp,
                     jjo_l=a["jjo"], jjo_r=b["jjo"], y=lo_jjo,
                     free_after=(max(a["head"], b["head"]) - lo_jjo))
            except Exception:
                pass

    # ── 가새 ──
    brace_offset = 130.25
    first_side = "r" if brace_from_right else "l"

    def _side(idx):
        if first_side == "l":
            return "l" if idx % 4 == 0 else ("r" if idx % 4 == 2 else None)
        return "r" if idx % 4 == 0 else ("l" if idx % 4 == 2 else None)

    for k in range(n_spans):
        sp = h_spacings[k] if k < len(h_spacings) else h_spacings[-1]
        if sp not in BRACE_H:
            continue
        if brace_sides is not None:
            side = brace_sides[k] if k < len(brace_sides) else None
        else:
            side = _side((n_spans - 1 - k) if brace_from_right else k)
        if not side:
            continue
        a = cols[x_ord[k]]; b = cols[x_ord[k + 1]]
        nc = min(a["n_p17"], b["n_p17"])
        bn = get_brace_name(1725, sp, side)
        if bn:
            for i in range(nc):
                insert_block(ms, bn, ox + float(x_ord[k]) + brace_offset,
                             oy + jack + i * 1725)
        # 상부재 레벨 가새 — 양쪽 P17 개수와 상부재가 모두 같을 때만
        if (a["n_p17"] == b["n_p17"] and a["upper"] == b["upper"]
                and a["upper"] in BRACE_V and a["upper"] > 0):
            bu = get_brace_name(a["upper"], sp, side)
            if bu:
                insert_block(ms, bu, ox + float(x_ord[k]) + brace_offset,
                             oy + a["p17top"])


def generate_mgt_upslope(filepath, jack, cols, x_ord, aa_spacings,
                         bb_coords, bb_spacings, brace_from_right=False,
                         load_data=None, brace_sides=None, beam_xs=None):
    """
    상부 경사 MGT. draw_section_upslope 와 같은 구조로 모델링한다.
    cols 는 build_upper_slope_columns() 결과, x_ord 는 정렬된 X 좌표.
    """
    def mm2m(v):
        return round(v / 1000.0, 6)

    jack = float(jack)
    xs = [float(x) for x in x_ord]
    ys = [float(y) for y in bb_coords]
    nx = len(xs); ny = len(ys)

    # ── 기둥별 고유 절점 레벨 (잭 상단 ~ 유헤드 상단) ──
    zbase = {}
    for x in xs:
        c = cols[x]
        z = [jack]
        for k in range(1, c["n_p17"] + 1):
            z.append(jack + k * 1725.0)
        if c["upper"] > 0:
            z.append(c["jjo"])
        z.append(c["head"])
        zbase[x] = set(round(v, 3) for v in z)

    # ── 스팬별 수평재 레벨 + 클램프 절점 ──
    extra = dict((x, set()) for x in xs)
    span_lv = {}
    for k in range(nx - 1):
        a = cols[xs[k]]; b = cols[xs[k + 1]]
        nc = min(a["n_p17"], b["n_p17"])
        lv = [round(jack + i * 1725.0, 3) for i in range(nc + 1)]
        if a["upper"] > 0 and abs(a["jjo"] - b["jjo"]) < 1e-6:
            lv.append(round(a["jjo"], 3))
        lv = sorted(set(lv))
        if UPSLOPE_LINK_ODD and abs(a["jjo"] - b["jjo"]) > 1e-6:
            lo = round(min(a["jjo"], b["jjo"]), 3)
            if lo > max(lv) + 1e-6:
                lv = sorted(lv + [lo])
                for _x in (xs[k], xs[k + 1]):
                    if lo not in zbase[_x]:
                        extra[_x].add(lo)   # 기둥 몸통에 클램프
        span_lv[k] = lv

    zfin = {}
    for x in xs:
        zfin[x] = sorted(zbase[x] | extra[x])

    def lv_y(x):
        """
        Y 방향 연결 레벨 — 그 기둥의 고유 절점만(클램프 절점 제외).

        유헤드 상단(zfin 의 최댓값)은 제외한다. cols[x]["head"] 와 직접
        비교하면 zfin 이 round(v,3) 으로 저장돼 있어 미세하게 작아진 값이
        통과할 수 있다(받침철물 상단에 수평재가 붙던 원인). 마지막 원소를
        잘라내면 부동소수 비교 자체가 사라진다.
        """
        return [z for z in zfin[x][:-1] if z in zbase[x]]

    # ── 절점 ──
    lines = ["*NODE    ; Nodes", "; iNO, X, Y, Z"]
    node_id = 1
    node_map = {}
    floor_nodes = []
    for yi in range(ny):
        for xi in range(nx):
            x = xs[xi]
            lines.append("{0}, {1}, {2}, 0.0".format(
                node_id, mm2m(x), mm2m(ys[yi])))
            node_map[("fl", xi, yi)] = node_id
            floor_nodes.append(node_id)
            node_id += 1
            for z in zfin[x]:
                lines.append("{0}, {1}, {2}, {3}".format(
                    node_id, mm2m(x), mm2m(ys[yi]), mm2m(z)))
                node_map[(xi, yi, round(z, 3))] = node_id
                node_id += 1

    def nd(xi, yi, z):
        return node_map.get((xi, yi, round(z, 3)))

    # ── 부재 ──
    lines += ["", "*ELEMENT    ; Elements",
              "; iEL, TYPE, iMAT, iPRO, iN1, iN2, ANGLE, iSUB, EXVAL, iOPT(EXVAL2)"]
    el_id = 1
    release_els = []

    # 수직재 (잭 → 표준부재 → 유헤드)
    for yi in range(ny):
        for xi in range(nx):
            zl = zfin[xs[xi]]
            lines.append("{0}, BEAM  ,    2,     6,    {1},    {2},    0".format(
                el_id, node_map[("fl", xi, yi)], nd(xi, yi, zl[0])))
            el_id += 1
            for k in range(len(zl) - 1):
                ipro = 6 if k == len(zl) - 2 else 1
                lines.append("{0}, BEAM  ,    1,     {1},    {2},    {3},    0".format(
                    el_id, ipro, nd(xi, yi, zl[k]), nd(xi, yi, zl[k + 1])))
                el_id += 1

    # 수평재 X
    for k in range(nx - 1):
        for yi in range(ny):
            for z in span_lv[k]:
                lines.append("{0}, BEAM  ,    2,     2,    {1},    {2},    0".format(
                    el_id, nd(k, yi, z), nd(k + 1, yi, z)))
                release_els.append(el_id); el_id += 1

    # 수평재 Y
    for xi in range(nx):
        _ly = lv_y(xs[xi])
        for yi in range(ny - 1):
            for z in _ly:
                lines.append("{0}, BEAM  ,    2,     2,    {1},    {2},    0".format(
                    el_id, nd(xi, yi, z), nd(xi, yi + 1, z)))
                release_els.append(el_id); el_id += 1

    # ── 가새 ──
    n_spans = nx - 1
    first_side = "r" if brace_from_right else "l"

    def _side(idx):
        if first_side == "l":
            return "l" if idx % 4 == 0 else ("r" if idx % 4 == 2 else None)
        return "r" if idx % 4 == 0 else ("l" if idx % 4 == 2 else None)

    for k in range(n_spans):
        sp = int(round(aa_spacings[k])) if k < len(aa_spacings) else 0
        if sp not in BRACE_H:
            continue
        if brace_sides is not None:
            side = brace_sides[k] if k < len(brace_sides) else None
        else:
            side = _side((n_spans - 1 - k) if brace_from_right else k)
        if not side:
            continue
        a = cols[xs[k]]; b = cols[xs[k + 1]]
        lv = span_lv[k]
        for i in range(len(lv) - 1):
            vh = int(round(lv[i + 1] - lv[i]))
            if vh not in BRACE_V:
                continue
            # 1725 구간은 양쪽 다 P17. 그 외(상부재)는 구성이 같을 때만.
            if vh != 1725 and not (a["n_p17"] == b["n_p17"]
                                   and a["upper"] == b["upper"]):
                continue
            for yi in range(ny):
                if side == "l":
                    n1 = nd(k, yi, lv[i]); n2 = nd(k + 1, yi, lv[i + 1])
                else:
                    n1 = nd(k + 1, yi, lv[i]); n2 = nd(k, yi, lv[i + 1])
                lines.append("{0}, BEAM  ,    2,     3,    {1},    {2},    0".format(
                    el_id, n1, n2))
                release_els.append(el_id); el_id += 1

    for yi in range(ny - 1):
        sp = int(round(bb_spacings[yi])) if yi < len(bb_spacings) else 0
        if sp not in BRACE_H:
            continue
        r = mgt_y_brace_class(bb_spacings, ny - 1)[yi]   # 도면과 동일
        if r is None:
            continue
        for xi in range(nx):
            _ly = lv_y(xs[xi])
            for i in range(len(_ly) - 1):
                vh = int(round(_ly[i + 1] - _ly[i]))
                if vh not in BRACE_V:
                    continue
                if r == 0:
                    n1 = nd(xi, yi, _ly[i]); n2 = nd(xi, yi + 1, _ly[i + 1])
                else:
                    n1 = nd(xi, yi + 1, _ly[i]); n2 = nd(xi, yi, _ly[i + 1])
                lines.append("{0}, BEAM  ,    2,     3,    {1},    {2},    0".format(
                    el_id, n1, n2))
                release_els.append(el_id); el_id += 1

    # ── 구속 / 단부해제 ──
    lines += ["", "*CONSTRAINT", "; NODE_LIST, CONST, GROUP"]
    for nid in floor_nodes:
        lines.append("{0}, 111000".format(nid))

    lines += ["", "*FRAME-RLS",
              "; ELEM_LIST, bVALUE, FLAG-i, Fxi, Fyi, Fzi, Mxi, Myi, Mzi",
              ";                    FLAG-j, Fxj, Fyj, Fzj, Mxj, Myj, Mzj, GROUP"]
    for el in release_els:
        lines.append("   {0},  NO, 000011, 0, 0, 0, 0, 0.1, 0.1".format(el))
        lines.append("             000011, 0, 0, 0, 0, 0.1, 0.1, ")

    # ── 하중 (유헤드 상단) ──
    if load_data is not None:
        top_nodes = []
        beam_nodes = []        # 상부경사+보: 보 하부 기둥은 보 하중
        _bxs = set(round(float(v), 3) for v in (beam_xs or []))
        for yi in range(ny):
            for xi in range(nx):
                _n = nd(xi, yi, cols[xs[xi]]["head"])
                if _n:
                    if round(xs[xi], 3) in _bxs:
                        beam_nodes.append(_n)
                    else:
                        top_nodes.append(_n)
        try:
            lines += make_load_block(load_data, top_nodes, (beam_nodes or None),
                                     elem_ids=range(1, el_id))
        except TypeError:
            # 풍하중 패치 미적용 버전 호환
            lines += make_load_block(load_data, top_nodes, (beam_nodes or None))

    with open(filepath, "w", encoding="utf-8") as f:
        f.write("\n".join(lines))
    try:
        dlog("MGT_UPSLOPE", path=filepath, nodes=node_id - 1,
             elements=el_id - 1, nx=nx, ny=ny, jack=jack,
             clamp=sum(len(extra[x]) for x in xs))
    except Exception:
        pass
    print("MGT(상부경사) 생성: {0}, 노드:{1}, 부재:{2}".format(
        filepath, node_id - 1, el_id - 1))


# ============================================================
# 상부 경사 + 보 (보는 경사와 직교, 보 하단 수평, 잭 전 구간 공통)
# ============================================================
UPSLOPE_BEAM_FORM_H = 271.0    # 보 하단 ~ 유헤드 상단 (84 + 187, 일반 보와 같음)


def upslope_beam_brace_sides(n_l, n_b, n_r, spacings):
    """
    스팬별 가새 방향 (일반 보 단면과 같은 패턴). 반환 길이 = 전체 스팬 수.
      좌슬래브: 보 쪽 끝부터 %4, 첫 'l' / 보 하부: 왼쪽부터, 첫 'l' /
      우슬래브: 보 쪽(왼쪽) 끝부터, 첫 'r' / 그룹 사이 gap: None
    BRACE_H 가 아닌 칸은 None.
    """
    def _s(idx, first):
        if idx % 4 == 0:
            return first
        if idx % 4 == 2:
            return "r" if first == "l" else "l"
        return None
    out = []
    if n_l > 1:
        out += [_s(n_l - 2 - k, "l") for k in range(n_l - 1)]
    if n_l > 0 and n_b > 0:
        out.append(None)
    if n_b > 1:
        out += [_s(k, "l") for k in range(n_b - 1)]
    if n_b > 0 and n_r > 0:
        out.append(None)
    if n_r > 1:
        out += [_s(k, "r") for k in range(n_r - 1)]
    for k in range(len(out)):
        sp = int(round(spacings[k])) if k < len(spacings) else 0
        if sp not in BRACE_H:
            out[k] = None
    return out


def upslope_beam_layout(db):
    """
    상부경사+보 배치 / 기둥 계산 (ZWCAD 불필요). 도면 / 탭3 상태색 / 엑셀이 같이 쓴다.
    반환: {"ok": True, ...} 또는 {"ok": False, "msg": 사유}
    좌표: 'c' 는 보 중심 기준(calc_spacing_with_beam), 'x' 는 구간 왼쪽 끝 기준.
    """
    try:
        ls = float(db["ls"]); hl = float(db["hl"] or 1219)
        ys = float(db["ys"]); hy = float(db["hy"] or 1219)
        h = float(db["h"]); st = float(db["st"])
        rs = float(db.get("rs") or 0)
        bw = float(db.get("beam_w") or 0); bh = float(db.get("beam_h") or 0)
        bg = float(db.get("beam_gap") or 305)
        bgr = float(db.get("beam_gap_r") or bg)
        drop = float(db.get("upslope_drop") or 0)
    except Exception:
        return {"ok": False, "msg": u"LS / RS / 보폭 / 보높이 / 층고 / 낙차 입력값을 확인하세요."}
    high = (db.get("upslope_high") or "R").upper()
    _jr = db.get("jack_user")
    ju = int(_jr) if _jr else None
    if db.get("is_deck"):
        return {"ok": False, "msg": u"데크 + 상부경사는 아직 지원하지 않습니다."}
    if drop <= 0:
        return {"ok": False, "msg": u"낙차가 0 입니다."}
    if bw <= 0 or bh <= 0:
        return {"ok": False, "msg": u"보폭 / 보높이를 입력하세요 ({0} 로 읽으면 자동).".format(
            case_read_name("up"))}
    if bh <= st + 1.0:
        return {"ok": False, "msg": u"보높이 {0:.0f} 가 슬래브 두께 {1:.0f} 보다 작습니다 "
                                    u"(보높이는 슬래브 상단부터의 전체 춤).".format(bh, st)}
    total = ls + bw + rs

    br = calc_spacing_with_beam(ls, rs, bw, bg, hl, beam_gap_r=bgr)
    if br[0] is None:
        return {"ok": False, "msg": u"X 배치 실패 (LS {0:.0f} / RS {1:.0f} / 보폭 {2:.0f} / "
                                    u"gap {3:.0f}/{4:.0f})".format(ls, rs, bw, bg, bgr)}
    left_gap, aa_coords, aa_spacings, left_sp, right_sp, right_gap, beam_half = br
    bb_gap, bb_coords = get_coords(ys, hy)
    _, bb_spacings = calc_spacing(ys, hy)
    if bb_coords is None:
        return {"ok": False, "msg": u"Y 배치 실패 (YS / HY 확인)"}

    x_off = ls + bw / 2.0
    left_c = [float(c) for c in aa_coords if c < -beam_half - 1e-6]
    right_c = [float(c) for c in aa_coords if c > beam_half + 1e-6]
    beam_c = [-beam_half + k * 609.0 for k in range(get_beam_vert_count(bw))]

    _cos = upslope_cos(drop, total)
    _form_v = (st + UPSLOPE_FORM_H) / _cos
    beam_top = upslope_h_at(h, drop, high, total, ls + bw / 2.0)
    beam_bot = beam_top - bh
    targets = {}; group = {}
    for c in left_c + right_c:
        x = round(c + x_off, 3)
        targets[x] = upslope_h_at(h, drop, high, total, x) - _form_v
        group[x] = "slab"
    for c in beam_c:
        x = round(c + x_off, 3)
        targets[x] = beam_bot - UPSLOPE_BEAM_FORM_H
        group[x] = "beam"

    jack, cols = build_upper_slope_columns(targets, jack_user=ju)
    if not cols:
        return {"ok": False, "msg": u"기둥 구성 계산 실패"}
    x_ord = sorted(cols.keys())
    sp_all = [round(b - a, 1) for a, b in zip(x_ord, x_ord[1:])]
    spans = upslope_span_links(x_ord, cols, jack)
    # 미지지는 도면 / MGT 에 실제로 들어가는 '상부재 어긋남 한 단'(UPSLOPE_LINK_ODD)까지
    # 넣고 센다. 보 옆 슬래브 기둥은 상부재가 길어 이 한 단이 없으면 과다 경고가 난다.
    _sp_draw = []
    for _k in range(len(x_ord) - 1):
        _a = cols[x_ord[_k]]; _b = cols[x_ord[_k + 1]]
        _lv = list(spans[_k])
        if UPSLOPE_LINK_ODD and abs(_a["jjo"] - _b["jjo"]) > 1e-6:
            _lo = min(_a["jjo"], _b["jjo"])
            if _lo > (max(_lv) if _lv else float(jack)) + 1e-6:
                _lv.append(_lo)
        _sp_draw.append(_lv)
    free = upslope_free_lengths(x_ord, cols, _sp_draw)
    sides = upslope_beam_brace_sides(len(left_c), len(beam_c), len(right_c), sp_all)

    slab_x = [x for x in x_ord if group[x] == "slab"] or list(x_ord)
    beam_x = [x for x in x_ord if group[x] == "beam"]
    x_tall = max(slab_x, key=lambda k: cols[k]["head"])

    def _sec(x):
        c = cols[x]
        return {"jack": jack, "n_p17": c["n_p17"], "upper": c["upper"], "top": c["top"]}
    sec_tall = _sec(x_tall)
    h_bb = cols[x_tall]["head"] + UPSLOPE_FORM_H + st
    return {"ok": True, "ls": ls, "rs": rs, "bw": bw, "bh": bh, "bg": bg, "bgr": bgr,
            "hl": hl, "ys": ys, "hy": hy, "h": h, "st": st, "drop": drop, "high": high,
            "total": total, "x_off": x_off, "cos": _cos,
            "beam_top": beam_top, "beam_bot": beam_bot,
            "left_gap": left_gap, "right_gap": right_gap, "beam_half": beam_half,
            "aa_coords": aa_coords, "aa_spacings": aa_spacings,
            "left_sp": left_sp, "right_sp": right_sp,
            "left_c": left_c, "beam_c": beam_c, "right_c": right_c,
            "bb_gap": bb_gap, "bb_coords": bb_coords, "bb_spacings": bb_spacings,
            "jack": jack, "cols": cols, "x_ord": x_ord, "sp_all": sp_all,
            "spans": spans, "free": free, "sides": sides, "group": group,
            "slab_x": slab_x, "beam_x": beam_x, "x_tall": x_tall,
            "sec_tall": sec_tall, "sec_of": _sec, "h_bb": h_bb,
            "uhead_map": dict((x, ("_uhb" if group[x] == "beam" else "_uha"))
                              for x in x_ord)}


def draw_upslope_beam_outline(ms, ox, oy, length, h_high, drop, high, slab_t,
                              beam_x, beam_w, beam_h):
    """
    상부경사+보 A-A 외곽선. 슬래브 상단은 경사 한 줄, 슬래브 하단 / 형틀선(12/62/187)은
    보에서 끊긴다(형틀선은 보 측면에서 63.5 띄움 - 일반 보와 같음).
    보: 측면 수직, 하단 수평 (보 하단 = 보 중심 슬래브 상단 - 보춤).
    장선(js50)은 슬래브 구간에만, 경사를 따라 회전.
    """
    import math
    ox = float(ox); oy = float(oy); length = float(length); slab_t = float(slab_t)
    bx0 = float(beam_x); bx1 = bx0 + float(beam_w)

    def yt(x):
        return upslope_h_at(h_high, drop, high, length, x)
    y0 = yt(0.0); y1 = yt(length)
    draw_line(ms, ox, oy, ox + length, oy)                 # 바닥
    draw_line(ms, ox, oy, ox, oy + y0)                     # 좌측
    draw_line(ms, ox + length, oy, ox + length, oy + y1)   # 우측
    draw_line(ms, ox, oy + y0, ox + length, oy + y1)       # 슬래브 상단
    _cos = upslope_cos(abs(y1 - y0), length)
    sv = slab_t / _cos
    yb = yt((bx0 + bx1) / 2.0) - float(beam_h)
    # 슬래브 하단 (보에서 끊김)
    if bx0 > 1e-6:
        draw_line(ms, ox, oy + y0 - sv, ox + bx0, oy + yt(bx0) - sv)
    if bx1 < length - 1e-6:
        draw_line(ms, ox + bx1, oy + yt(bx1) - sv, ox + length, oy + y1 - sv)
    # 보
    draw_line(ms, ox + bx0, oy + yt(bx0) - sv, ox + bx0, oy + yb)
    draw_line(ms, ox + bx0, oy + yb, ox + bx1, oy + yb)
    draw_line(ms, ox + bx1, oy + yb, ox + bx1, oy + yt(bx1) - sv)
    if BEAM_FORM_DETAIL:
        draw_beam_form_detail(ms, ox + bx0, ox + bx1, oy + yb,
                              oy + yt(bx0) - sv, oy + yt(bx1) - sv)
    # 형틀선 (보 측면에서 63.5 띄움)
    segs = []
    if bx0 - 63.5 > 1e-6:
        segs.append((0.0, bx0 - 63.5))
    if bx1 + 63.5 < length - 1e-6:
        segs.append((bx1 + 63.5, length))
    for off in (slab_t + 12, slab_t + 62, slab_t + 187):
        _v = off / _cos
        for a, b in segs:
            draw_line(ms, ox + a, oy + yt(a) - _v, ox + b, oy + yt(b) - _v)
    # 장선 - 구간마다 가운데부터 경사면 180 간격
    ang = math.atan2(y1 - y0, length)
    _step = 180.0 * _cos
    for a, b in segs:
        cx = (a + b) / 2.0
        pos = [cx]
        p = cx + _step
        while p <= b:
            pos.append(p); p += _step
        p = cx - _step
        while p >= a:
            pos.append(p); p -= _step
        for px in pos:
            insert_block(ms, "js50", ox + px, oy + yt(px) - (slab_t + 62) / _cos,
                         rotation=ang)


def upslope_beam_status(db):
    """탭3 상태색 (상부경사+보). 도면과 같은 upslope_beam_layout 으로 판정.
    반환: ('ok'|'warn'|'bad', 사유)"""
    L = upslope_beam_layout(db)
    if not L.get("ok"):
        return "bad", u"상부경사+보: " + (L.get("msg") or u"배치 실패").split(u"\n")[0]
    cols = L["cols"]; xo = L["x_ord"]
    _err = max(abs(cols[x]["err"]) for x in xo)
    _top = max(cols[x]["top"] for x in xo)
    _frm = max(L["free"].values()) if L["free"] else 0.0
    if _err > UPSLOPE_GAP_MAX + 1e-6:
        return "bad", u"틈 {0:.0f} 과다".format(_err)
    if _top > UPSLOPE_TOP_MAX + 1e-6:
        return "bad", u"유헤드 {0:.0f} 범위밖".format(_top)
    if _frm > UPSLOPE_FREE_LIMIT + 1e-6:
        return "bad", u"미지지 {0:.0f} 과다".format(_frm)
    w = []
    if _err > UPSLOPE_ERR_TOL:
        w.append(u"틈 {0:.0f}".format(_err))
    if _top > UPSLOPE_TOP_WARN:
        w.append(u"유헤드 {0:.0f}".format(_top))
    for _sp, _tg in ((L["left_sp"], u"X좌"), (L["right_sp"], u"X우"),
                     (L["bb_spacings"], u"Y")):
        _sp = [int(round(v)) for v in (_sp or [])]
        if 305 in _sp:
            w.append(u"{0} 305".format(_tg))
        if len(set(_sp)) >= 3:
            w.append(u"{0} 3종".format(_tg))
    return ("warn" if w else "ok"), (u", ".join(w) if w else u"상부경사+보 정상")


def draw_dongbari_upper_slope_beam(ms, ox, oy, db, mgt_path, dan_idx=None):
    """상부경사 + 보 도면 / MGT. 규칙은 upslope_beam_layout 참고."""
    L = upslope_beam_layout(db)
    if not L.get("ok"):
        print(u"[상부경사+보] {0}".format(L.get("msg")))
        try:
            messagebox.showwarning(u"도면 생성 건너뜀",
                                   u"상부경사+보 단면: {0}".format(L.get("msg")))
        except Exception:
            pass
        return 0
    cols = L["cols"]; x_ord = L["x_ord"]; jack = L["jack"]
    x_off = L["x_off"]; total = L["total"]
    try:
        dlog_section("UPSLOPE_BEAM dan_idx={0}".format(dan_idx))
        dlog("UPSLOPE_BEAM_INPUT", ls=L["ls"], rs=L["rs"], bw=L["bw"], bh=L["bh"],
             total=total, h=L["h"], st=L["st"], drop=L["drop"], high=L["high"],
             beam_top=L["beam_top"], beam_bot=L["beam_bot"], jack=jack,
             x_tall=L["x_tall"], h_bb=L["h_bb"])
        dlog_table("UPSLOPE_BEAM_COLUMNS",
                   ["x", "group", "n_p17", "upper", "top", "err", "head", "free", "brace"],
                   [[x, L["group"][x], cols[x]["n_p17"], cols[x]["upper"], cols[x]["top"],
                     cols[x]["err"], cols[x]["head"], L["free"][x],
                     (L["sides"][k] if k < len(L["sides"]) else "-")]
                    for k, x in enumerate(x_ord)])
    except Exception:
        pass

    if not check_upper_slope(cols, free_len=L["free"], label=u"A-A"):
        print(u"[상부경사+보] 사용자가 중단")
        return 0

    gap_between = 5000.0
    _sec_b = L["sec_of"](L["beam_x"][0]) if L["beam_x"] else L["sec_tall"]

    # ═════ 평면도 ═════
    plan_left_end = ox
    plan_ox = ox + x_off
    draw_plan_beam(ms, plan_ox, oy, L["aa_coords"], L["aa_spacings"],
                   L["bb_gap"], L["bb_coords"], L["bb_spacings"],
                   L["ls"], L["rs"], L["bw"], L["ys"],
                   L["left_sp"], L["right_sp"], L["left_gap"], L["right_gap"], L["bg"],
                   _sec_b, L["beam_half"], beam_gap_r=L["bgr"])
    draw_dims_plan(ms, plan_left_end, oy, L["left_gap"],
                   [c + x_off for c in L["aa_coords"]], L["aa_spacings"],
                   "x", total, L["ys"])
    draw_dims_plan(ms, plan_left_end, oy, L["bb_gap"], L["bb_coords"], L["bb_spacings"],
                   "y", L["ys"], L["ys"])
    draw_plan_markers_beam(ms, plan_left_end, oy, total, L["ys"])

    # ═════ A-A (경사 + 보) ═════
    outline_ox = plan_left_end + total + gap_between
    draw_upslope_beam_outline(ms, outline_ox, oy, total, L["h"], L["drop"], L["high"],
                              L["st"], L["ls"], L["bw"], L["bh"])
    draw_section_upslope(ms, outline_ox, oy, jack, cols, x_ord, L["sp_all"],
                         label="A-A", brace_sides=L["sides"], uhead_map=L["uhead_map"])
    # 치수는 B-B 기준 (지금 상부경사와 같음: 잭+P17+상부재+유헤드+형틀+슬래브 = 층고)
    draw_dims_section(ms, outline_ox, oy, L["left_gap"],
                      [c + x_off for c in L["aa_coords"]], L["aa_spacings"],
                      total, L["h_bb"], L["st"], L["sec_tall"],
                      gap_off=300, beam_gap=L["bg"])
    _x_first = x_ord[0]
    _c_first = [c for c in (L["left_c"] or L["beam_c"])]
    try:
        draw_section_ss_blocks(ms, outline_ox + x_off, oy, L["sec_of"](_x_first),
                               _c_first, (L["left_sp"] or [609]),
                               has_beam=bool(L["beam_x"]), sec_beam=_sec_b,
                               beam_left_x=(L["beam_c"][0] if L["beam_c"] else None),
                               beam_h=L["bh"], beam_gap=L["bg"],
                               beam_half=L["beam_half"], outline_ox=outline_ox,
                               height=L["beam_top"], ls=L["ls"], beam_w=L["bw"])
    except Exception as _e:
        print(u"[상부경사+보] 상세 블록 생략: {0}".format(_e))

    # ═════ B-B (슬래브 쪽 가장 높은 기둥, 균일) ═════
    sec_ox_bb = outline_ox + total + gap_between
    draw_section(ms, sec_ox_bb, oy, L["sec_tall"], L["bb_coords"], L["bb_spacings"], "B-B")
    draw_section_outline(ms, sec_ox_bb, oy, L["ys"], L["h_bb"], L["st"], "B-B")
    draw_dims_section(ms, sec_ox_bb, oy, L["bb_gap"], L["bb_coords"], L["bb_spacings"],
                      L["ys"], L["h_bb"], L["st"], L["sec_tall"])
    draw_section_ss_blocks(ms, sec_ox_bb, oy, L["sec_tall"], L["bb_coords"], L["bb_spacings"])

    generate_mgt_upslope(mgt_path, jack, cols, x_ord, L["sp_all"],
                         L["bb_coords"], L["bb_spacings"],
                         brace_sides=L["sides"], beam_xs=L["beam_x"],
                         load_data=(read_load_data(dan_idx) if dan_idx else None))
    print(u"[상부경사+보] 잭 {0} / 슬래브 P17 {1}~{2}개 / 보 하부 P17 {3}개".format(
        jack, min(cols[x]["n_p17"] for x in L["slab_x"]),
        max(cols[x]["n_p17"] for x in L["slab_x"]),
        (u"~".join(sorted(set(str(cols[x]["n_p17"]) for x in L["beam_x"])))
         if L["beam_x"] else u"-")))
    return total + gap_between + total + gap_between + L["ys"]


def draw_dongbari_upper_slope(ms, ox, oy, db, mgt_path, dan_idx=None):
    """
    상부 경사 모드 도면 생성 (하부 평탄 / 상부만 경사, 직선 1구간).
    A-A 는 경사 방향, B-B 는 가장 높은 위치 기준 균일 단면.
    """
    ls = float(db["ls"]); hl = float(db["hl"])
    ys = float(db["ys"]); hy = float(db["hy"])
    h  = float(db["h"]);  st = float(db["st"])
    drop = float(db.get("upslope_drop") or 0)
    high = (db.get("upslope_high") or "R").upper()
    _jack_raw  = db.get("jack_user")
    _jack_user = int(_jack_raw) if _jack_raw else None

    if drop <= 0:
        print(u"[상부경사] 낙차가 0 입니다. 평탄 단면으로 처리하세요.")
        return 0

    if db.get("has_beam"):
        # 상부경사 + 보 (보는 경사와 직교, 보 하단 수평, 잭 전 구간 공통)
        return draw_dongbari_upper_slope_beam(ms, ox, oy, db, mgt_path, dan_idx=dan_idx)

    aa_gap, aa_coords = get_coords(ls, hl)
    bb_gap, bb_coords = get_coords(ys, hy)
    _, aa_spacings = calc_spacing(ls, hl)
    _, bb_spacings = calc_spacing(ys, hy)
    if None in [aa_coords, bb_coords]:
        print(u"[상부경사] 수직재 배치 계산 실패 (LS/HL/YS/HY 확인)")
        return 0

    # ── 위치별 유헤드 상단 목표 레벨 ──
    # 형틀 두께는 경사면 직교 기준이므로 수직으로는 /cos 만큼 내려간다.
    _cos = upslope_cos(drop, ls)
    _form_v = (st + UPSLOPE_FORM_H) / _cos
    targets = {}
    for c in aa_coords:
        targets[float(c)] = upslope_h_at(h, drop, high, ls, float(c)) - _form_v

    jack, cols = build_upper_slope_columns(targets, jack_user=_jack_user)
    x_ord = sorted(cols.keys())
    spans = upslope_span_links(x_ord, cols, jack)
    free  = upslope_free_lengths(x_ord, cols, spans)

    try:
        dlog_section("UPSLOPE dan_idx={0}".format(dan_idx))
        dlog("UPSLOPE_INPUT", ls=ls, hl=hl, ys=ys, hy=hy, h=h, st=st,
             drop=drop, high=high, jack_user=_jack_user, jack=jack)
    except Exception:
        pass

    if not check_upper_slope(cols, free_len=free, label=u"A-A"):
        print(u"[상부경사] 사용자가 중단")
        return 0

    # 가장 높은 기둥(= 동바리가 가장 긴 곳). B-B 단면 · 치수 · 가새의 기준이다.
    # 수직재는 양 끝 gap 만큼 안쪽에 서므로 구간 끝단 층고(h)와 다르다.
    x_tall = max(x_ord, key=lambda k: cols[k]["head"])
    c_tall = cols[x_tall]
    sec_tall = {"jack": jack, "n_p17": c_tall["n_p17"],
                "upper": c_tall["upper"], "top": c_tall["top"]}
    h_tall = upslope_h_at(h, drop, high, ls, x_tall)
    st_v = st / _cos          # 슬래브 두께의 수직 투영 (A-A 의 그린 선과 일치)
    # B-B 는 경사 방향이 아니므로 cos 가 끼면 안 된다. 가장 높은 기둥의 동바리를
    # 그대로 세우고 그 위에 형틀(멍에125+장선50+합판12)과 슬래브를 수평으로 얹는다.
    #   B-B 층고 = 동바리 상단 + 187 + 슬래브두께
    # 이렇게 두면 잭+P17+상부재+유헤드+형틀+슬래브 가 층고와 정확히 떨어진다.
    h_bb = c_tall["head"] + UPSLOPE_FORM_H + st
    # ss 블록은 좌측 첫 기둥에 붙으므로 그 기둥 구성을 따로 둔다.
    c_left = cols[x_ord[0]]
    sec_left = {"jack": jack, "n_p17": c_left["n_p17"],
                "upper": c_left["upper"], "top": c_left["top"]}
    _bfr = (high == "R")     # 높은 쪽(= 동바리 최고) 끝에서부터 %4 를 센다
    try:
        dlog("UPSLOPE_REF", cos=_cos, form_vertical=_form_v, x_tall=x_tall,
             h_input=h, h_tall=h_tall, st=st, st_vertical=st_v,
             n_p17_tall=c_tall["n_p17"], head_tall=c_tall["head"])
    except Exception:
        pass

    gap_between = 5000.0

    # ═════ 평면도 ═════
    draw_plan(ms, ox, oy, aa_gap, aa_coords, aa_spacings,
              bb_gap, bb_coords, bb_spacings, ls, ys,
              brace_from_right=_bfr)
    draw_dims_plan(ms, ox, oy, aa_gap, aa_coords, aa_spacings, "x", ls, ys)
    draw_dims_plan(ms, ox, oy, bb_gap, bb_coords, bb_spacings, "y", ys, ys)
    draw_plan_markers(ms, ox, oy, ls, ys)

    # ═════ A-A (경사) ═════
    sec_ox_aa = ox + ls + gap_between
    draw_upslope_outline(ms, sec_ox_aa, oy, ls, h, drop, high, st,
                         with_joist=True)
    draw_section_upslope(ms, sec_ox_aa, oy, jack, cols, x_ord, aa_spacings,
                         label="A-A", brace_from_right=_bfr)
    # 치수는 B-B 기준으로 통일한다. 외곽선·동바리·장선은 위에서 경사 그대로
    # 그렸고, 여기서 바뀌는 건 치수값뿐이다. 이렇게 두면 A-A 의 치수 체인도
    # 잭+P17+상부재+유헤드+형틀+슬래브 = 층고 로 정확히 떨어진다.
    # (치수선이 놓이는 왼쪽 끝의 실제 외곽선 높이와는 경사만큼 다르다 — 의도됨)
    draw_dims_section(ms, sec_ox_aa, oy, aa_gap, aa_coords, aa_spacings,
                      ls, h_bb, st, sec_tall)
    draw_section_ss_blocks(ms, sec_ox_aa, oy, sec_left, aa_coords, aa_spacings)

    # ═════ B-B (A-A 배치 중 가장 높은 구간, 균일) ═════
    # 동바리 높이는 A-A 에서 정해진 것을 그대로 쓰고, 형틀·슬래브만 그 위에
    # 수평으로 얹는다. 경사 투영(st_v)은 A-A 전용이라 여기서는 쓰지 않는다.
    sec_ox_bb = sec_ox_aa + ls + gap_between
    draw_section(ms, sec_ox_bb, oy, sec_tall, bb_coords, bb_spacings, "B-B")
    draw_section_outline(ms, sec_ox_bb, oy, ys, h_bb, st, "B-B")
    draw_dims_section(ms, sec_ox_bb, oy, bb_gap, bb_coords, bb_spacings,
                      ys, h_bb, st, sec_tall)
    try:
        dlog("UPSLOPE_BB", h_tall_slope=h_tall, h_bb_flat=h_bb,
             head=c_tall["head"], form=UPSLOPE_FORM_H, slab=st,
             diff=(h_bb - h_tall),
             chain=(sec_tall["jack"] + sec_tall["n_p17"] * 1725
                    + sec_tall["upper"] + sec_tall["top"]
                    + UPSLOPE_FORM_H + st))
    except Exception:
        pass
    draw_section_ss_blocks(ms, sec_ox_bb, oy, sec_tall, bb_coords, bb_spacings)

    generate_mgt_upslope(mgt_path, jack, cols, x_ord, aa_spacings,
                         bb_coords, bb_spacings, brace_from_right=_bfr,
                         load_data=(read_load_data(dan_idx) if dan_idx else None))
    print(u"[상부경사] 잭 {0} / P17 {1}~{2}개".format(
        jack, min(cols[x]["n_p17"] for x in x_ord),
        max(cols[x]["n_p17"] for x in x_ord)))
    try:
        dlog("UPSLOPE_DONE", jack=jack, x_tall=x_tall,
             head_max=c_tall["head"], mgt="skipped")
    except Exception:
        pass

    return ls + gap_between + ls + gap_between + ys


def draw_dongbari_slope_deck(ms, ox, oy, db, prof, mgt_path, dan_idx=None):
    """
    데크 + 하부 경사 도면 생성.

    데크는 슬래브를 받치지 않는다. 보 하부 609 간격 수직재와 그 양옆
    beam_gap 확장 수직재 1개씩, 모두 한 그룹이다. 그래서 '슬래브와 보가 같은
    잭을 공유해야 한다' 는 제약이 없고, 잭은 보 단면만으로 정해진다.

    상부(상부재 + 유헤드)는 전 구간 고정이고, 하단(잭 + 하부재 + P17)만
    위치별로 재분해해 바닥 경사를 흡수한다 — 계단실 / 하부경사와 같은 방식.

    경사는 A-A(보를 가로지르는 방향)만. Y(B-B)는 평탄으로 본다.
    """
    ls = float(db["ls"]); hl = float(db["hl"])
    ys = float(db["ys"]); hy = float(db["hy"])
    h  = float(db["h"]);  st = float(db["st"])
    rs         = float(db.get("rs") or 0)
    beam_w     = float(db.get("beam_w") or 0)
    beam_h     = float(db.get("beam_h") or 0)
    _bg_raw    = str(db.get("beam_gap") or "1219")
    beam_gap   = float(_bg_raw if _bg_raw in ("914", "1219") else "1219")
    _jack_raw  = db.get("jack_user")
    _jack_user = int(_jack_raw) if _jack_raw else None

    total_ls = ls + beam_w + rs
    x_off = ls + beam_w / 2.0          # 보 중심 기준 -> 구간 좌측 끝 기준

    # ── 좌표: 평탄 데크와 같은 규칙 ──
    # [중요] beam_half 는 보폭의 절반이 아니라 '보 하부 수직재 무리의 반폭'
    # 이다. calc_spacing_with_beam 이 쓰는 식과 같아야 한다.
    #     n_span = n_vert - 1 ;  half = n_span * 609 / 2
    # beam_w/2 로 잡으면 수직재가 보 중심에 대칭이 안 되고 한쪽으로 쏠린다.
    nvert = get_beam_vert_count(beam_w)
    beam_half = (nvert - 1) * 609.0 / 2.0
    beam_coords = [-beam_half + k * 609.0 for k in range(nvert)]
    ext_left  = beam_coords[0]  - beam_gap
    ext_right = beam_coords[-1] + beam_gap
    deck_coords   = [ext_left] + beam_coords + [ext_right]
    deck_spacings = [int(beam_gap)] + [609] * (nvert - 1) + [int(beam_gap)]

    def _m4(idx):
        r = idx % 4
        if r == 0: return "l"
        if r == 2: return "r"
        return None
    brace_map = ["l"] + [_m4(k) for k in range(nvert - 1)] + ["r"]

    bb_gap, bb_coords = get_coords(ys, hy)
    _, bb_spacings = calc_spacing(ys, hy)
    if bb_coords is None:
        print(u"[경사/데크] Y방향 배치 계산 실패 - YS/HY 확인")
        return 0

    if abs(total_ls - float(prof["width"])) > 50.0:
        print(u"[경사/데크] LS+보폭+RS={0:.0f} 와 하부읽기 구간폭={1:.0f} 이 "
              u"다릅니다. 입력값 기준으로 배치합니다.".format(total_ls, prof["width"]))

    # ── 바닥 레벨: 하부경사와 같은 규칙 (수직재 위치 중 최저를 0 으로) ──
    _raw = {}
    for c in deck_coords:
        _raw[float(c)] = slope_level_at(prof, prof["x_min"] + float(c) + x_off)
    _lv_min = min(_raw.values())
    _delta  = _lv_min - prof["y_min"]
    h_eff   = float(h) - _delta
    floor_levels = {x: (_raw[x] - _lv_min) for x in _raw}

    # ── 단면: 보 단면만으로 잭을 정한다 (슬래브는 안 받친다) ──
    sec_beam, _dk_jack, _dk_fb = calc_deck_section(h_eff, beam_h,
                                                   jack_user=_jack_user)
    if sec_beam is None:
        print(u"[경사/데크] 단면 계산 실패 (유효층고 {0:.1f} / 보높이 {1:.0f} / "
              u"잭 확인)".format(h_eff, beam_h))
        try:
            messagebox.showwarning(
                u"도면 생성 건너뜀",
                u"데크+경사 단면: 잭/P17/유헤드 조합을 찾지 못했습니다.\n\n"
                u"유효층고={0:.0f}, 보높이={1:.0f}".format(h_eff, beam_h))
        except Exception:
            pass
        return 0
    if _dk_fb:
        print(u"[경사/데크] 잭 {0} → {1} 로 대체했습니다.".format(_jack_user, _dk_jack))

    try:
        dlog_section("SLOPE_DECK dan_idx={0}".format(dan_idx))
        dlog("SLOPE_DECK_INPUT", ls=ls, rs=rs, beam_w=beam_w, beam_h=beam_h,
             beam_gap=beam_gap, ys=ys, hy=hy, h=h, h_eff=h_eff, delta=_delta,
             nvert=nvert, jack=sec_beam["jack"], n_p17=sec_beam["n_p17"],
             upper=sec_beam["upper"], top=sec_beam["top"])
        dlog_table("SLOPE_DECK_FLOOR", ["x", "abs_y", "level"],
                   [[x, _raw[x], floor_levels[x]] for x in sorted(_raw)])
    except Exception:
        pass

    base_total = sec_beam["jack"] + sec_beam["n_p17"] * 1725
    if not check_jack_range(floor_levels, base_total):
        print(u"[경사/데크] 사용자가 중단")
        return 0

    gap_between = 5000.0
    plan_ox = ox + ls + beam_w / 2.0
    plan_left_end = ox
    _deck_gap = deck_coords[0] + x_off

    # ═════ 평면도 ═════
    draw_plan_deck(ms, plan_ox, oy, deck_coords, deck_spacings, brace_map,
                   bb_gap, bb_coords, bb_spacings, ls, rs, beam_w, ys)
    draw_dims_plan(ms, plan_left_end, oy, _deck_gap,
                   [c + x_off for c in deck_coords], deck_spacings,
                   "x", total_ls, ys, gap_off=600)
    draw_dims_plan(ms, plan_left_end, oy, bb_gap, bb_coords, bb_spacings,
                   "y", ys, ys)
    draw_plan_markers_beam(ms, plan_left_end, oy, total_ls, ys)

    # ═════ A-A (경사) ═════
    outline_ox = plan_left_end + total_ls + gap_between
    sec_ox     = outline_ox + x_off
    draw_slope_outline(ms, outline_ox, oy - _delta, prof, prof["y_min"], h)
    draw_section_outline(ms, outline_ox, oy, total_ls, h_eff, st, "A-A",
                         has_beam=True, beam_x=ls, beam_w=beam_w,
                         beam_h=beam_h, is_deck=True, no_rect=True)
    draw_section_stair(ms, sec_ox, oy, sec_beam, deck_coords, deck_spacings,
                       floor_levels, label="A-A", brace_start="l",
                       uhead="_uha",
                       no_cap_coords=[deck_coords[0], deck_coords[-1]],
                       brace_map=brace_map)
    draw_dims_section(ms, outline_ox, oy, _deck_gap,
                      [c + x_off for c in deck_coords], deck_spacings,
                      total_ls, h_eff, beam_h, sec_beam,
                      gap_off=600, beam_gap=0)

    # ═════ B-B (평탄, 보 하부를 받치는 Y방향) ═════
    sec_ox2 = outline_ox + total_ls + gap_between
    draw_section(ms, sec_ox2, oy, sec_beam, bb_coords, bb_spacings, "B-B",
                 force_uha=True)
    draw_section_outline(ms, sec_ox2, oy, ys, h_eff, st, "B-B",
                         is_deck=True, beam_h=beam_h)
    draw_dims_section(ms, sec_ox2, oy, bb_gap, bb_coords, bb_spacings,
                      ys, h_eff, beam_h, sec_beam)
    draw_section_ss_blocks(ms, sec_ox2, oy, sec_beam, bb_coords, bb_spacings)

    # ═════ MGT ═════
    # 기둥 그룹이 하나라 계단실/하부경사와 같은 구조다. Y 는 평탄이므로
    # 두 플라이트 분할을 끄고, 확장 수직재 2개는 머리(유헤드·받침철물)를 뺀다.
    generate_mgt_stair(mgt_path, deck_coords, bb_coords, bb_spacings, sec_beam,
                       floor_levels, floor_levels, cc_left="AA",
                       load_data=(read_load_data(dan_idx) if dan_idx else None),
                       no_cap_coords=[deck_coords[0], deck_coords[-1]],
                       y_split=False, brace_map=brace_map, label=u"경사/데크")

    print(u"[경사/데크] 잭 {0} / P17 {1}개 / 수직재 {2}개 (보 {3} + 확장 2)".format(
        sec_beam["jack"], sec_beam["n_p17"], len(deck_coords), nvert))
    try:
        dlog("SLOPE_DECK_DONE", h_eff=h_eff, base_total=base_total,
             n_cols=len(deck_coords), nvert=nvert)
    except Exception:
        pass

    return total_ls + gap_between + total_ls + gap_between + ys


def draw_dongbari_slope(ms, ox, oy, db, mgt_path, dan_idx=None):
    """
    하부 경사 모드 도면 생성.
    X·Y 수직재 배치는 일반 단면 규칙을 쓰고, 하부만 위치별로 재분해한다.
    상부(U헤드·유헤드)와 수평재 레벨은 전 구간 고정 — 계단실과 동일.
    """
    ls = float(db["ls"]); hl = float(db["hl"])
    ys = float(db["ys"]); hy = float(db["hy"])
    h  = float(db["h"]);  st = float(db["st"])
    jack_user_raw = db.get("jack_user")
    _jack_user = int(jack_user_raw) if jack_user_raw else None

    prof = db.get("slope_profile")
    if prof is None:
        print(u"[경사] 프로파일이 없습니다. {0} 로 바닥선을 읽어주세요.".format(
            case_read_name("slope")))
        return 0

    # 보가 있으면 전용 루틴으로 넘긴다 (상부 고정 + 하단 위치별 재분해)
    if db.get("has_beam"):
        # 데크는 슬래브를 안 받치므로 기둥 그룹이 보 하부 하나뿐이다.
        # 일반 보 경로(좌슬래브/보/우슬래브 3그룹 + 공통 잭)와 전혀 다르다.
        if db.get("is_deck"):
            return draw_dongbari_slope_deck(ms, ox, oy, db, prof, mgt_path,
                                            dan_idx=dan_idx)
        return draw_dongbari_slope_beam(ms, ox, oy, db, prof, mgt_path,
                                        dan_idx=dan_idx)

    # 프로파일에서 구간 폭을 가져온다(LS 오입력 방지)
    ls = float(prof["width"])

    aa_gap, aa_coords = get_coords(ls, hl)
    bb_gap, bb_coords = get_coords(ys, hy)
    _, aa_spacings = calc_spacing(ls, hl)
    _, bb_spacings = calc_spacing(ys, hy)
    if None in [aa_coords, bb_coords]:
        print(u"[경사] 수직재 배치 계산 실패 (LS/HL/YS/HY 확인)")
        return 0

    # ── 층고 기준 ──
    # 단면읽기로 얻은 h 는 구간 좌측 끝(x=0) 기준이라 그 자리에 수직재가 없다.
    # 실제 수직재 위치들의 바닥 레벨을 먼저 구하고, 그중 가장 낮은 바닥을
    # 0 기준으로 삼아 유효 층고를 다시 계산한다.
    _raw = {}
    for _c in aa_coords:
        _raw[float(_c)] = slope_level_at(prof, prof["x_min"] + float(_c))
    _lv_min = min(_raw.values())
    _delta = _lv_min - prof["y_min"]     # 좌측 끝과 첫 수직재의 바닥 차이
    h_eff = float(h) - _delta
    base_y = _lv_min

    floor_levels = {x: (_raw[x] - _lv_min) for x in _raw}
    try:
        dlog("SLOPE_HEIGHT", h_input=h, h_eff=h_eff, delta=_delta,
             x_lowest=min(_raw, key=lambda k: _raw[k]))
        dlog_table("SLOPE_LEVELS", ["x", "abs_y", "level"],
                   [[x, _raw[x], floor_levels[x]] for x in sorted(_raw)])
    except Exception:
        pass

    sec_high = calc_section(h_eff, st, jack_user=_jack_user)
    if sec_high is None:
        sec_high = calc_section(h_eff, st)
    if sec_high is None:
        print(u"[경사] 단면 계산 실패 (층고 {0:.1f} / 슬래브 {1:.0f} / 잭 확인)".format(h_eff, st))
        return 0

    base_total = sec_high["jack"] + sec_high["n_p17"] * 1725

    try:
        dlog_section("SLOPE dan_idx={0}".format(dan_idx))
        dlog("SLOPE_INPUT", ls=ls, hl=hl, ys=ys, hy=hy, h=h, h_eff=h_eff, st=st,
             drop=(prof["y_max"] - prof["y_min"]), jack_user=_jack_user)
        dlog("SLOPE_SEC", jack=sec_high["jack"], n_p17=sec_high["n_p17"],
             upper=sec_high["upper"], top=sec_high["top"], base_total=base_total)
    except Exception:
        pass

    if not check_jack_range(floor_levels, base_total):
        print(u"[경사] 사용자가 중단")
        return 0

    if not check_lower_link(aa_coords, floor_levels, base_total,
                            upper=sec_high["upper"], label=u"A-A"):
        print(u"[경사] 사용자가 중단(하부 미지지 구간)")
        return 0

    load_data = read_load_data(dan_idx) if dan_idx else None
    gap_between = 5000.0

    # 평면도 — 일반 단면과 동일
    draw_plan(ms, ox, oy, aa_gap, aa_coords, aa_spacings,
              bb_gap, bb_coords, bb_spacings, ls, ys)
    draw_dims_plan(ms, ox, oy, aa_gap, aa_coords, aa_spacings, "x", ls, ys)
    draw_dims_plan(ms, ox, oy, bb_gap, bb_coords, bb_spacings, "y", ys, ys)
    draw_plan_markers(ms, ox, oy, ls, ys)

    # A-A — 경사 바닥
    sec_ox_aa = ox + ls + gap_between
    # 외곽선은 프로파일 원점(좌측 끝 바닥)을 기준으로 그린다. 원점을 _delta 만큼
    # 내려 그리면 슬래브 상단이 수직재 최상단과 정확히 맞는다.
    draw_slope_outline(ms, sec_ox_aa, oy - _delta, prof, prof["y_min"], h)
    draw_stair_top_lines(ms, sec_ox_aa, oy, ls, h_eff, st, with_joist=True)
    _bfr = (floor_levels.get(float(aa_coords[-1]), 0.0)
            < floor_levels.get(float(aa_coords[0]), 0.0))
    draw_section_stair(ms, sec_ox_aa, oy, sec_high, aa_coords, aa_spacings,
                       floor_levels, label="A-A", brace_from_right=_bfr)
    draw_dims_section(ms, sec_ox_aa, oy, aa_gap, aa_coords, aa_spacings,
                      ls, h_eff, st, sec_high)
    if aa_coords:
        draw_section_ss_blocks(ms, sec_ox_aa, oy, sec_high, aa_coords, aa_spacings,
                               floor_rise=floor_levels.get(float(aa_coords[0]), 0.0))

    # B-B — Y방향, 가장 낮은 바닥(동바리 최고) 위치 기준으로 균일
    sec_ox_bb = sec_ox_aa + ls + gap_between
    _lvl_min = min(floor_levels.values()) if floor_levels else 0.0
    _bb_levels = {float(c): _lvl_min for c in bb_coords}
    draw_section_stair(ms, sec_ox_bb, oy, sec_high, bb_coords, bb_spacings,
                       _bb_levels, label="B-B", uhead="_uhb")
    draw_section_outline(ms, sec_ox_bb, oy, ys, h_eff, st, "B-B")
    draw_dims_section(ms, sec_ox_bb, oy, bb_gap, bb_coords, bb_spacings,
                      ys, h_eff, st, sec_high)
    draw_section_ss_blocks(ms, sec_ox_bb, oy, sec_high, bb_coords, bb_spacings)

    generate_mgt_stair(mgt_path, aa_coords, bb_coords, bb_spacings, sec_high,
                       floor_levels, floor_levels, cc_left="AA",
                       load_data=load_data)

    return ls + gap_between + ls + gap_between + ys


def draw_dongbari(ms, ox, oy, db, mgt_path, dan_idx=None):
    """단면 하나의 동바리 도면 생성. 사용된 전체 폭 반환"""
    del _SECSTAIR_BRACES[:]     # 상세 표시 ssb 용 가새 기록
    wall_tie_geom_reset()
    wall_tie_unsupported_notice(db, dan_idx)
    # 케이스 분기 (우선순위는 section_case 한 곳에서). 경사 함수 안에서
    # 보 / 데크로 한 번 더 나뉜다.
    _case = section_case(db)
    if _case == "sb":
        return draw_dongbari_stair_beam(ms, ox, oy, db, mgt_path, dan_idx=dan_idx)
    if _case == "stair":
        return draw_dongbari_stair(ms, ox, oy, db, mgt_path, dan_idx=dan_idx)
    if _case in ("slope", "slope_beam", "slope_deck"):
        return draw_dongbari_slope(ms, ox, oy, db, mgt_path, dan_idx=dan_idx)
    if _case in ("upslope", "upslope_beam"):
        return draw_dongbari_upper_slope(ms, ox, oy, db, mgt_path, dan_idx=dan_idx)

    ls   = float(db["ls"]); hl  = float(db["hl"])
    ys   = float(db["ys"]); hy  = float(db["hy"])
    h    = float(db["h"]);  st  = float(db["st"])
    has_beam = db["has_beam"]
    is_deck  = db.get("is_deck", False)
    load_data = read_load_data(dan_idx) if dan_idx else None

    if has_beam:
        rs       = float(db["rs"]); beam_w  = float(db["beam_w"])
        beam_h   = float(db["beam_h"]); beam_gap = float(db["beam_gap"])
        # 데크는 좌우 동일, 일반 보는 우측 gap 을 따로 받을 수 있다
        beam_gap_r = float(db.get("beam_gap_r") or beam_gap)
        if is_deck: beam_gap_r = beam_gap
        total_ls = ls + beam_w + rs
        beam_result = calc_spacing_with_beam(ls,rs,beam_w,beam_gap,hl,beam_gap_r=beam_gap_r)
        if beam_result[0] is None:
            _n_txt = u"{0}\ubc88".format(dan_idx) if dan_idx else u"?"
            _reason = (u"\ub370\ud06c(beam_gap=1219 \uac15\uc81c)"
                       if is_deck else u"\uc77c\ubc18 \ubcf4")
            _half = get_beam_vert_count(beam_w)
            _half_len = (_half - 1) * 609.0 / 2.0
            print(u"[\ub3c4\uba74 \uc0dd\uc131 \uc2e4\ud328] {0} \ub2e8\uba74: X\ubc29\ud5a5 \ubc30\uce58 \uacc4\uc0b0 \uc2e4\ud328 ({1})\n"
                  u"  LS={2}, RS={3}, \ubcf4\ud3ed={4}, beam_gap={5}, \ubcf4 \ud558\ubd80 \ubc18\ud3ed={6:.1f}\n"
                  u"  → LS/RS \uac00 (beam_gap + \ubcf4\ud558\ubd80\ubc18\ud3ed - \ubcf4\ud3ed/2) \ubcf4\ub2e4 \uc791\uc2b5\ub2c8\ub2e4. "
                  u"LS \ub610\ub294 RS\ub97c \ub298\ub9ac\uc138\uc694.".format(
                      _n_txt, _reason, ls, rs, beam_w, beam_gap, _half_len))
            try:
                messagebox.showwarning(
                    u"\ub3c4\uba74 \uc0dd\uc131 \uac74\ub108\ub700",
                    u"{0} \ub2e8\uba74: X\ubc29\ud5a5 \ubc30\uce58 \uacc4\uc0b0\uc774 \uc2e4\ud328\ud574 "
                    u"\ub3c4\uba74/MGT\uac00 \uc0dd\uc131\ub418\uc9c0 \uc54a\uc558\uc2b5\ub2c8\ub2e4.\n\n"
                    u"LS={1:.0f}, RS={2:.0f}, \ubcf4\ud3ed={3:.0f}, beam_gap={4:.0f}\n"
                    u"({5})\n\n"
                    u"LS \ub610\ub294 RS \uac12\uc744 \ub298\ub9ac\uba74 \ud574\uacb0\ub420 \uc218 \uc788\uc2b5\ub2c8\ub2e4.".format(
                        _n_txt, ls, rs, beam_w, beam_gap, _reason))
            except Exception:
                pass
            return 0
        left_gap,aa_coords,aa_spacings,left_sp,right_sp,right_gap,beam_half = beam_result
        bb_gap,bb_coords = get_coords(ys,hy)
        _,bb_spacings    = calc_spacing(ys,hy)
        _jack_user = int(db["jack_user"]) if db.get("jack_user") else None
        if is_deck:
            # 데크는 슬래브를 받치지 않는다. 보 단면 하나로 잭을 정하고,
            # 슬래브 계산 실패로 중단되지 않게 sec_slab 자리에도 보 단면을 둔다.
            # (이후 데크 경로는 도면/치수/MGT 모두 sec_beam 만 쓴다)
            sec_beam, _dk_jack, _dk_fb = calc_deck_section(h, beam_h, jack_user=_jack_user)
            sec_slab = sec_beam
        else:
            sec_slab,sec_beam = calc_section_pair(h,st,beam_h,jack_user=_jack_user)
        if sec_slab is None:
            _n_txt = u"{0}\ubc88".format(dan_idx) if dan_idx else u"?"
            print(u"[\ub3c4\uba74 \uc0dd\uc131 \uc2e4\ud328] {0} \ub2e8\uba74: \ub2e8\uba74(\uc7ad/P17/\uc720\ud5e4\ub4dc) \uacc4\uc0b0 \uc2e4\ud328\n"
                  u"  \uce35\uace0(h)={1}, \uc2ac\ub798\ube0c\ub450\uaed8(st)={2}, \ubcf4\ub192\uc774={3}, jack_user={4}\n"
                  u"  → \uc774 \uc870\ud569\uc73c\ub85c\ub294 \uc7ad(190~400)+P17(1725\ub2e8\uc704)+\uc720\ud5e4\ub4dc(280~400) "
                  u"\uc870\ud569\uc744 \ucc3e\uc744 \uc218 \uc5c6\uc2b5\ub2c8\ub2e4. \uce35\uace0/\uc2ac\ub798\ube0c\ub450\uaed8/\uc7ad\uac12\uc744 \ud655\uc778\ud558\uc138\uc694.".format(
                      _n_txt, h, st, beam_h, _jack_user))
            try:
                messagebox.showwarning(
                    u"\ub3c4\uba74 \uc0dd\uc131 \uac74\ub108\ub700",
                    u"{0} \ub2e8\uba74: \ub2e8\uba74(\uc7ad/P17/\uc720\ud5e4\ub4dc) \uacc4\uc0b0\uc774 \uc2e4\ud328\ud574 "
                    u"\ub3c4\uba74/MGT\uac00 \uc0dd\uc131\ub418\uc9c0 \uc54a\uc558\uc2b5\ub2c8\ub2e4.\n\n"
                    u"\uce35\uace0={1:.0f}, \uc2ac\ub798\ube0c\ub450\uaed8={2:.0f}, \ubcf4\ub192\uc774={3:.0f}, "
                    u"jack_user={4}\n\n"
                    u"\uce35\uace0/\uc2ac\ub798\ube0c\ub450\uaed8/\uc7ad\uac12 \uc870\ud569\uc744 \ud655\uc778\ud574\uc8fc\uc138\uc694.".format(
                        _n_txt, h, st, beam_h, _jack_user))
            except Exception:
                pass
            return 0

        plan_ox    = ox + ls + beam_w/2.0
        plan_total = total_ls
        plan_left_end = ox

        left_coords  = [c for c in aa_coords if c < -beam_half]
        _nvert = get_beam_vert_count(beam_w)
        beam_coords  = [-beam_half + k*609.0 for k in range(_nvert)]
        right_coords = [c for c in aa_coords if c > +beam_half]

        deck_coords = None; deck_spacings = None; brace_map = None
        if is_deck and sec_beam:
            # 데크: 보를 받치는 수직재와 동일한 배치(sec_beam, 가새 포함)로
            # 보 양옆에 beam_gap(1219 또는 914, 사용자 선택) 간격 수직재를 1개씩 추가한다.
            _deck_ext = beam_gap
            ext_left  = beam_coords[0]  - _deck_ext
            ext_right = beam_coords[-1] + _deck_ext
            deck_coords   = [ext_left] + beam_coords + [ext_right]
            deck_spacings = [int(_deck_ext)] + [609]*(_nvert-1) + [int(_deck_ext)]
            # 가새 규칙: 왼쪽=L 고정, 오른쪽=R 고정,
            # 가운데 609구간(개수는 보폭에 따라 다름)은 %4 패턴: 0=L,1=없음,2=R,3=없음 반복
            def _m4(idx):
                r = idx % 4
                if r == 0: return 'l'
                if r == 2: return 'r'
                return None
            n_609 = _nvert - 1
            middle_map = [_m4(k) for k in range(n_609)]
            brace_map = ['l'] + middle_map + ['r']

        if is_deck and deck_coords is not None:
            draw_plan_deck(ms,plan_ox,oy,deck_coords,deck_spacings,brace_map,
                           bb_gap,bb_coords,bb_spacings,ls,rs,beam_w,ys)
            _deck_gap = deck_coords[0] + (ls + beam_w/2.0)  # plan_ox 기준 좌측 끝까지 거리
            draw_dims_plan(ms,plan_left_end,oy,_deck_gap,[c+ls+beam_w/2.0 for c in deck_coords],deck_spacings,"x",plan_total,ys,gap_off=600)
        else:
            draw_plan_beam(ms,plan_ox,oy,aa_coords,aa_spacings,bb_gap,bb_coords,bb_spacings,
                           ls,rs,beam_w,ys,left_sp,right_sp,left_gap,right_gap,beam_gap,sec_beam,beam_half,
                           beam_gap_r=beam_gap_r)
            draw_dims_plan(ms,plan_left_end,oy,left_gap,[c+ls+beam_w/2.0 for c in aa_coords],aa_spacings,"x",plan_total,ys)
        draw_dims_plan(ms,plan_left_end,oy,bb_gap,bb_coords,bb_spacings,"y",ys,ys)
        draw_plan_markers_beam(ms,plan_left_end,oy,plan_total,ys)

        plan_right_end = ox + plan_total
        outline_ox = plan_right_end + 5000
        sec_ox     = outline_ox + ls + beam_w/2.0

        if is_deck:
            # 데크: 슬래브는 안 받치되, 보를 받치는 수직재와 동일한 배치(sec_beam, 가새 포함)로
            # 보 양옆에 1219 간격 수직재를 1개씩 추가한다.
            if sec_beam and deck_coords is not None:
                draw_section(ms,sec_ox,oy,sec_beam,deck_coords,deck_spacings,"A-A",brace_start="l",is_beam=True,brace_map=brace_map,no_cap_coords=[deck_coords[0],deck_coords[-1]])
        else:
            draw_section(ms,sec_ox,oy,sec_slab,left_coords,left_sp,"A-A",brace_start="left")
            if sec_beam:
                beam_spacings=[609]*(_nvert-1)
                draw_section(ms,sec_ox,oy,sec_beam,beam_coords,beam_spacings,"A-A",brace_start="l",is_beam=True)
            draw_section(ms,sec_ox,oy,sec_slab,right_coords,right_sp,"A-A",brace_start="right")
        _upper_beam = sec_beam["upper"] if sec_beam else 0
        if not is_deck:
            draw_beam_connect(ms,sec_ox,oy,sec_beam if sec_beam else sec_slab,
                              left_coords[-1],right_coords[0],beam_gap,_upper_beam,beam_half,is_deck=is_deck,
                              beam_gap_r=beam_gap_r)
        draw_section_outline(ms,outline_ox,oy,plan_total,h,st,"A-A",has_beam=True,beam_x=ls,beam_w=beam_w,beam_h=beam_h,is_deck=is_deck)
        _dim_st_aa = beam_h if is_deck else st
        _dim_sec_aa = sec_beam if (is_deck and sec_beam) else sec_slab
        if is_deck and deck_coords is not None:
            _deck_gap = deck_coords[0] + (ls + beam_w/2.0)
            draw_dims_section(ms,outline_ox,oy,_deck_gap,[c+ls+beam_w/2.0 for c in deck_coords],deck_spacings,plan_total,h,_dim_st_aa,_dim_sec_aa,gap_off=600,beam_gap=0)
        else:
            draw_dims_section(ms,outline_ox,oy,left_gap,[c+ls+beam_w/2.0 for c in aa_coords],aa_spacings,plan_total,h,_dim_st_aa,_dim_sec_aa,gap_off=300,beam_gap=beam_gap)
        # A-A 단면도 ss블록 (보 있는 경우, 데크는 슬래브측 ss블록 생략)
        if not is_deck:
            draw_section_ss_blocks(ms,sec_ox,oy,sec_slab,left_coords,left_sp,
                                   has_beam=True, sec_beam=sec_beam,
                                   beam_left_x=beam_coords[0],
                                   beam_h=beam_h, beam_gap=beam_gap, beam_half=beam_half,
                                   outline_ox=outline_ox, height=h, ls=ls, beam_w=beam_w)

        sec_ox2 = outline_ox + plan_total + 5000
        if is_deck:
            # 데크: B-B가 슬래브 구간이 아니라 "보 하부를 받치는 Y방향"이 됨
            # -> 보 단면(sec_beam) 사용, 유헤드는 _uha로 강제
            _sec_bb = sec_beam if sec_beam else sec_slab
            draw_section(ms,sec_ox2,oy,_sec_bb,bb_coords,bb_spacings,"B-B",force_uha=True)
            draw_section_outline(ms,sec_ox2,oy,ys,h,st,"B-B",is_deck=True,beam_h=beam_h)
            draw_dims_section(ms,sec_ox2,oy,bb_gap,bb_coords,bb_spacings,ys,h,beam_h,_sec_bb)
            draw_section_ss_blocks(ms,sec_ox2,oy,_sec_bb,bb_coords,bb_spacings)
        else:
            draw_section(ms,sec_ox2,oy,sec_slab,bb_coords,bb_spacings,"B-B")
            draw_section_outline(ms,sec_ox2,oy,ys,h,st,"B-B")
            draw_dims_section(ms,sec_ox2,oy,bb_gap,bb_coords,bb_spacings,ys,h,st,sec_slab)
            # B-B 단면도 ss블록 (B-B는 Y방향 단면 → 보 없음으로 처리)
            draw_section_ss_blocks(ms,sec_ox2,oy,sec_slab,bb_coords,bb_spacings)

        # 데크: MGT도 도면(draw_plan_deck/draw_section)과 동일한 구조로 모델링.
        # 도면은 실제로 존재하지 않는 중간 슬래브 지지 수직재(left_coords/right_coords)를
        # 안 그리고, 양옆 확장 수직재(ext_left/ext_right) 1개씩 + 보 하부(beam_coords)만
        # 그리며, 확장 수직재도 sec_slab이 아니라 sec_beam(잭/P17/유헤드) 구성을 쓴다.
        # 기존에는 MGT가 이걸 안 맞추고 left_coords/right_coords(다수 개) + sec_slab
        # 구성으로 모델링해서 도면과 구조모델이 어긋나 있었음 — 여기서 통일.
        if is_deck and deck_coords is not None:
            _mgt_left_coords  = [ext_left]
            _mgt_right_coords = [ext_right]
            _mgt_sec_slab = sec_beam if sec_beam else sec_slab
        else:
            _mgt_left_coords  = left_coords
            _mgt_right_coords = right_coords
            _mgt_sec_slab = sec_slab

        generate_mgt_beam(mgt_path,
                          _mgt_left_coords, beam_coords, _mgt_right_coords,
                          bb_coords, _mgt_sec_slab,
                          sec_beam if sec_beam else sec_slab,
                          load_data=read_load_data(dan_idx) if dan_idx else None,
                          is_deck=is_deck,
                          brace_map=brace_map if is_deck else None,
                          wall_tie=wall_tie_conf(db))
        # 벽연결재: 평면 원점 = 보 중심(plan_ox), A-A = sec_ox, B-B = sec_ox2
        draw_wall_ties(ms, plan_ox, oy, sec_ox, sec_ox2, oy)
        total_width = plan_total + 5000 + plan_total + 5000 + ys
        return total_width

    else:
        aa_gap,aa_coords = get_coords(ls,hl)
        bb_gap,bb_coords = get_coords(ys,hy)
        _,aa_spacings    = calc_spacing(ls,hl)
        _,bb_spacings    = calc_spacing(ys,hy)
        _jack_user2 = int(db["jack_user"]) if db.get("jack_user") else None
        sec = calc_section(h,st,jack_user=_jack_user2)
        if None in [aa_coords,bb_coords,sec]:
            _n_txt = u"{0}\ubc88".format(dan_idx) if dan_idx else u"?"
            _reasons = []
            if aa_coords is None: _reasons.append(u"X\ubc29\ud5a5(LS/HL)")
            if bb_coords is None: _reasons.append(u"Y\ubc29\ud5a5(YS/HY)")
            if sec is None: _reasons.append(u"\ub2e8\uba74(\uce35\uace0/\uc2ac\ub798\ube0c\ub450\uaed8/\uc7ad)")
            _reason_txt = u", ".join(_reasons)
            print(u"[\ub3c4\uba74 \uc0dd\uc131 \uc2e4\ud328] {0} \ub2e8\uba74: {1} \uacc4\uc0b0 \uc2e4\ud328\n"
                  u"  LS={2}, HL={3}, YS={4}, HY={5}, h={6}, st={7}, jack_user={8}".format(
                      _n_txt, _reason_txt, ls, hl, ys, hy, h, st, _jack_user2))
            try:
                messagebox.showwarning(
                    u"\ub3c4\uba74 \uc0dd\uc131 \uac74\ub108\ub700",
                    u"{0} \ub2e8\uba74: {1} \uacc4\uc0b0\uc774 \uc2e4\ud328\ud574 "
                    u"\ub3c4\uba74/MGT\uac00 \uc0dd\uc131\ub418\uc9c0 \uc54a\uc558\uc2b5\ub2c8\ub2e4.\n\n"
                    u"LS={2}, HL={3}, YS={4}, HY={5}, \uce35\uace0={6}, \uc2ac\ub798\ube0c\ub450\uaed8={7}".format(
                        _n_txt, _reason_txt, ls, hl, ys, hy, h, st))
            except Exception:
                pass
            return 0

        draw_plan(ms,ox,oy,aa_gap,aa_coords,aa_spacings,bb_gap,bb_coords,bb_spacings,ls,ys)
        draw_dims_plan(ms,ox,oy,aa_gap,aa_coords,aa_spacings,"x",ls,ys)
        draw_dims_plan(ms,ox,oy,bb_gap,bb_coords,bb_spacings,"y",ys,ys)
        draw_plan_markers(ms,ox,oy,ls,ys)

        sec_ox = ox+ls+5000
        draw_section(ms,sec_ox,oy,sec,aa_coords,aa_spacings,"A-A")
        draw_section_outline(ms,sec_ox,oy,ls,h,st,"A-A")
        draw_dims_section(ms,sec_ox,oy,aa_gap,aa_coords,aa_spacings,ls,h,st,sec)
        draw_section_ss_blocks(ms,sec_ox,oy,sec,aa_coords,aa_spacings)

        sec_ox2 = sec_ox+ls+5000
        draw_section(ms,sec_ox2,oy,sec,bb_coords,bb_spacings,"B-B")
        draw_section_outline(ms,sec_ox2,oy,ys,h,st,"B-B")
        draw_dims_section(ms,sec_ox2,oy,bb_gap,bb_coords,bb_spacings,ys,h,st,sec)
        draw_section_ss_blocks(ms,sec_ox2,oy,sec,bb_coords,bb_spacings)

        generate_mgt(mgt_path, aa_coords, bb_coords, sec,
                     load_data=read_load_data(dan_idx) if dan_idx else None,
                     wall_tie=wall_tie_conf(db))
        # 벽연결재: 평면 원점 = ox, A-A = sec_ox, B-B = sec_ox2
        draw_wall_ties(ms, ox, oy, sec_ox, sec_ox2, oy)
        total_width = ls + 5000 + ls + 5000 + ys
        return total_width

# ============================================================
# VBA 실행
# ============================================================
def excel_layout_values(db):
    """
    계단실 / 계단실+보 단면의 엑셀 기입값을 도면과 같은 배치 계산에서 뽑는다.
    해당 모드가 아니거나 배치 실패면 None (호출 쪽은 예전 계산 그대로).
    반환: {"mode", "x_max", "y_max"(슬래브), "beam", "bx_max", "by_max"(보 하부),
           "slx", "sly", "box", "boy"(개수), "bw", "bh"}
    """
    def _mx(v):
        v = [float(s) for s in (v or [])]
        return int(round(max(v))) if v else None
    try:
        if db.get("sb_mode"):
            L = stair_beam_layout(db.get("sb_data") or {})
            if not L.get("ok"):
                return None
            lc = list(L["left_coords"]); bc = list(L["beam_coords"])
            rc = list(L["right_coords"])
            ssp = list(L["left_sp"] or []) + list(L["right_sp"] or [])
            bsp = [float(b) - float(a) for a, b in zip(bc, bc[1:])]
            ysp = list(L["bb_spacings"] or [])
            ns = [n for n in (len(lc), len(rc)) if n > 0]
            nb = len(L["bb_coords"])
            return {"mode": "sb",
                    "x_max": _mx(ssp), "y_max": _mx(ysp),
                    "beam": bool(bc),
                    "bx_max": (_mx(bsp) if bsp else 609), "by_max": _mx(ysp),
                    "slx": (min(ns) if ns else 0), "sly": nb,
                    "box": len(bc), "boy": nb,
                    "bw": float(L["bw"]), "bh": float(L["bh"])}
        if db.get("stair_mode"):
            # draw_dongbari_stair 와 같은 입력 해석 (프로파일 우선)
            ls = float(db["ls"]); hl = float(db["hl"])
            ys = float(db["ys"]); hy = float(db["hy"])
            T = float(db.get("stair_T", 260) or 260)
            sdir = db.get("stair_dir", "LR") or "LR"
            ctr = stair_center_value(db.get("stair_center", 305))
            _pa = stair_profile_normalize(db.get("stair_profile_aa"))
            _pb = stair_profile_normalize(db.get("stair_profile_bb"))
            _ref = _pa if _pa else _pb
            if _ref:
                ls = float(_ref["width"])
                if _ref.get("T"):
                    T = float(_ref["T"])
                sdir = "LR" if _ref.get("rise_dir") == "R" else "RL"
            _lo, _hi, ac, asp = get_coords_stair(ls, hl, T, sdir)
            _yr = calc_spacing_stair_y(ys, hy, center=ctr)
            ysp = list(_yr[1]) if _yr and _yr[1] else []
            _bg, bcy = get_coords_stair_y(ys, hy, center=ctr)
            return {"mode": "stair",
                    "x_max": _mx(asp), "y_max": _mx(ysp),
                    "beam": False, "bx_max": None, "by_max": None,
                    "slx": len(ac or []), "sly": len(bcy or []),
                    "box": 0, "boy": 0, "bw": None, "bh": None}
    except Exception as e:
        print(u"[엑셀 배치값 계산 오류]: {0}".format(e))
    return None


def get_max_spacing(db):
    """단면 하나의 X최대, Y최대 수평재 간격(mm) 반환. 계산 실패 시 None."""
    # 계단실 / 계단실+보 는 도면 배치에서 직접 (일반 계산식과 다르다)
    # (배치가 안 나오는 값은 예전 계산으로 둔다 - 도면도 그 경우 실패한다)
    _ev = excel_layout_values(db)
    if _ev is not None and _ev["x_max"] is not None and _ev["y_max"] is not None:
        return _ev["x_max"], _ev["y_max"]
    try:
        ls  = float(db["ls"]); hl = float(db["hl"])
        ys  = float(db["ys"]); hy = float(db["hy"])
        has_beam = db["has_beam"]

        if has_beam:
            rs      = float(db["rs"]); beam_w  = float(db["beam_w"])
            beam_gap= float(db["beam_gap"])
            beam_gap_r= float(db.get("beam_gap_r") or beam_gap)
            br = calc_spacing_with_beam(ls, rs, beam_w, beam_gap, hl, beam_gap_r=beam_gap_r)
            # br = (left_gap, aa_coords, aa_spacings, left_sp, right_sp, right_gap, beam_half)
            if br[0] is None:
                x_max = None
            else:
                aa_spacings = br[2]
                x_max = int(max(aa_spacings)) if aa_spacings else None
        else:
            xr = calc_spacing(ls, hl)
            x_max = int(max(xr[1])) if xr and xr[1] else None

        yr = calc_spacing(ys, hy)
        y_max = int(max(yr[1])) if yr and yr[1] else None

        return x_max, y_max
    except Exception as e:
        print(u"[최대간격 계산 오류]: {0}".format(e))
        return None, None


def backup_excel_file(excel_path, keep=5):
    """
    엑셀 원본을 (엑셀폴더)/backup/ 에 타임스탬프 사본으로 저장한다.
    최근 keep 개만 남기고 오래된 백업은 지운다.
    성공하면 백업 경로, 실패하면 None 을 반환한다(실패해도 진행은 막지 않는다).
    """
    try:
        base_dir = os.path.dirname(os.path.abspath(excel_path))
        name = os.path.basename(excel_path)
        stem, ext = os.path.splitext(name)
        bdir = os.path.join(base_dir, "backup")
        if not os.path.exists(bdir):
            os.makedirs(bdir)

        ts = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
        dst = os.path.join(bdir, u"{0}_backup_{1}{2}".format(stem, ts, ext))
        shutil.copy2(excel_path, dst)

        # 오래된 백업 정리 — 같은 원본에서 나온 것만 대상으로 한다
        prefix = u"{0}_backup_".format(stem)
        olds = [f for f in os.listdir(bdir)
                if f.startswith(prefix) and f.endswith(ext)]
        olds.sort()
        while len(olds) > keep:
            victim = olds.pop(0)
            try:
                os.remove(os.path.join(bdir, victim))
            except Exception:
                pass

        print(u"[백업] {0}".format(dst))
        try:
            dlog("EXCEL_BACKUP", path=dst, kept=min(len(olds), keep))
        except Exception:
            pass
        return dst
    except Exception as e:
        print(u"[백업 실패] {0}".format(e))
        return None


def check_excel_ext(excel_path, parent=None):
    """
    매크로 포함 형식인지 확인한다. .xlsm/.xlsb 가 아니면 저장 시 매크로가
    사라질 수 있으므로 경고하고 진행 여부를 묻는다.
    """
    ext = os.path.splitext(excel_path)[1].lower()
    if ext in (".xlsm", ".xlsb"):
        return True
    return messagebox.askyesno(
        u"확장자 확인",
        u"선택한 파일이 매크로 포함 형식이 아닙니다.\n\n"
        u"  {0}\n\n"
        u"이 상태로 저장하면 매크로와 일부 시트가 사라질 수 있습니다.\n"
        u"그래도 진행하시겠습니까?".format(os.path.basename(excel_path)),
        parent=parent)


# ============================================================
# 엑셀 프로세스 / 잠금파일 정리
# ============================================================
# VBS 가 중간에 죽으면 Visible=False 로 띄운 EXCEL.EXE 가 파일을 문 채
# 남는다. 그러면 다음에 파일을 열 때 "사용 중 / 읽기 전용" 이 뜬다.
# 여기 세 함수가 그 뒤처리를 한다. 사용자가 따로 열어 둔 엑셀 창은
# 건드리지 않는 것이 핵심이라, 전체 kill 이 아니라 "실행 이후에 새로
# 생긴 PID" 만 고른다.

VBS_TIMEOUT = 300      # 초. 매크로가 MsgBox 를 띄우면 숨은 창이라 영원히 멈춘다.


def excel_pids():
    """지금 떠 있는 EXCEL.EXE 의 PID 집합. 실패하면 빈 집합."""
    try:
        r = subprocess.run(["tasklist", "/FI", "IMAGENAME eq EXCEL.EXE",
                            "/FO", "CSV", "/NH"],
                           capture_output=True, text=True,
                           creationflags=_NO_WINDOW)
    except Exception:
        return set()
    return parse_tasklist_pids(r.stdout or "")


def parse_tasklist_pids(text):
    """tasklist /FO CSV /NH 출력에서 PID 만 뽑는다. (테스트 가능하게 분리)"""
    pids = set()
    for ln in text.splitlines():
        ln = ln.strip()
        if not ln.startswith('"'):
            continue                      # "정보: 실행 중인 작업이 없습니다" 등
        parts = [p.strip('"') for p in ln.split('","')]
        if len(parts) >= 2:
            try:
                pids.add(int(parts[1]))
            except ValueError:
                pass
    return pids


def kill_new_excel(before):
    """
    before 이후에 새로 생긴 EXCEL.EXE 만 종료한다.
    사용자가 직접 열어 둔 엑셀 창은 before 에 들어 있으므로 살아남는다.
    반환: 종료한 개수
    """
    try:
        news = excel_pids() - set(before or ())
    except Exception:
        return 0
    n = 0
    for pid in news:
        try:
            subprocess.run(["taskkill", "/PID", str(pid), "/F"],
                           capture_output=True, text=True,
                           creationflags=_NO_WINDOW)
            n += 1
        except Exception:
            pass
    if n:
        print(u"[정리] 남아 있던 Excel 프로세스 {0}개를 종료했습니다.".format(n))
        try:
            dlog("EXCEL_KILL", killed=n, pids=sorted(news))
        except Exception:
            pass
    return n


def cleanup_excel_lock(excel_path, only_if_no_excel=True):
    """
    Excel 소유자 파일(~$파일명.xlsx) 제거. 이게 남아 있으면 다음에 열 때
    "다른 사용자가 사용 중 / 읽기 전용" 이 뜬다.

    only_if_no_excel=True  : EXCEL.EXE 가 하나도 없을 때만, 그 폴더의 ~$ 를
                             전부 치운다(엑셀이 없으면 전부 잔재다).
    only_if_no_excel=False : 지금 다루는 파일의 ~$ 하나만 치운다.
    반환: 지운 개수
    """
    try:
        path = os.path.abspath(excel_path)
        folder = os.path.dirname(path)
        base = os.path.basename(path)
        if not os.path.isdir(folder):
            return 0
        targets = []
        if only_if_no_excel:
            if excel_pids():
                return 0
            for nm in os.listdir(folder):
                if nm.startswith(u"~$") and os.path.splitext(nm)[1].lower().startswith(".xls"):
                    targets.append(nm)
        else:
            nm = u"~$" + base
            if os.path.exists(os.path.join(folder, nm)):
                targets.append(nm)
        n = 0
        for nm in targets:
            try:
                os.remove(os.path.join(folder, nm))
                n += 1
            except Exception:
                pass                      # 아직 잡혀 있으면 그냥 넘어간다
        if n:
            print(u"[정리] 엑셀 잠금파일 {0}개를 지웠습니다.".format(n))
            try:
                dlog("EXCEL_LOCK_CLEAN", removed=n, files=targets)
            except Exception:
                pass
        return n
    except Exception:
        return 0


def run_vba(excel_path, site1, site2, total_qty, display_qty, danmyun_data, region, dongbari_data=None):
    ao139 = site1; ao141 = site2
    # 원본을 덮어쓰기 전에 사본을 남긴다 (최근 5개 유지)
    backup_excel_file(excel_path, keep=5)
    macro_name = u"\ub2e8\uba74{0}\uac1c".format(display_qty)
    lines = []
    # [중요] On Error Resume Next 를 맨 앞에 둔다. 예전에는 스크립트 끝에
    # 있어서, 그 전에 오류가 나면 cscript 가 그 자리에서 죽고 objExcel.Quit
    # 까지 가지 못했다. 그러면 숨겨진 EXCEL.EXE 가 파일을 문 채 남아
    # 다음에 열 때 "사용 중 / 읽기 전용" 이 떴다.
    lines.append(u'Dim objExcel, wb, ws, errMsg, bOK, curStep, vCell, sVal')
    lines.append(u'curStep = "시작"')

    # 단계 기록 / 첫 오류 포착 — 어디서 터졌는지 메시지에 남기기 위한 것.
    # On Error Resume Next 가 켜져 있어 Err 는 '마지막' 오류만 들고 있으므로,
    # 구간이 끝날 때마다 잡아서 errMsg 에 처음 것만 담는다.
    def _vstep(_name):
        lines.append(u'curStep = "{0}"'.format(_name))

    def _vchk():
        lines.append(u'If Err.Number <> 0 And errMsg = "" Then '
                     u'errMsg = "[" & curStep & "] " & Err.Description')
        lines.append(u'Err.Clear')
    lines.append(u'Set objExcel = Nothing')   # Is Nothing 검사가 항상 유효하도록
    lines.append(u'Set wb = Nothing')
    lines.append(u'Set ws = Nothing')
    lines.append(u'errMsg = ""')
    lines.append(u'bOK = False')
    lines.append(u'On Error Resume Next')
    lines.append(u'Set objExcel = CreateObject("Excel.Application")')
    lines.append(u'If Err.Number <> 0 Then errMsg = "Excel 실행 실패: " & Err.Description')
    lines.append(u'Err.Clear')
    lines.append(u'objExcel.Visible = False')  # 데크 여부와 무관하게 항상 백그라운드 실행
    lines.append(u'objExcel.DisplayAlerts = False')  # 저장/덮어쓰기 등 확인 팝업 무인 처리
    # 연결(외부 참조) 업데이트를 묻는 창은 숨겨진 Excel 에서 누를 수가 없어
    # 그대로 멈춰버린다. 묻지 않도록 끈다.
    lines.append(u'objExcel.AskToUpdateLinks = False')
    lines.append(u'Err.Clear')
    lines.append(u'If errMsg = "" Then')
    lines.append(u'  Set wb = objExcel.Workbooks.Open("{0}")'.format(excel_path))
    lines.append(u'  If Err.Number <> 0 Then errMsg = "파일 열기 실패: " & Err.Description')
    lines.append(u'  Err.Clear')
    lines.append(u'End If')
    # [읽기 전용 검사]
    # 그 파일이 다른 Excel 창에 열려 있거나 ~$ 잠금파일이 남아 있으면
    # Excel 은 조용히 읽기 전용으로 연다 (DisplayAlerts=False 라 묻지도 않는다).
    # 그대로 두면 셀 기입은 되는데 매크로·계산이 어긋나 하중이 0 으로 나오고,
    # 마지막 저장에서야 실패한다. 여기서 끊는 게 낫다.
    lines.append(u'If errMsg = "" Then')
    lines.append(u'  If wb.ReadOnly Then')
    lines.append(u'    errMsg = "읽기 전용으로 열렸습니다." & vbCrLf & vbCrLf & '
                 u'"이 파일이 다른 Excel 창에 열려 있거나, 지난 실행이 남긴 "'
                 u' & "잠금파일(~$)이 있습니다." & vbCrLf & '
                 u'"열려 있는 Excel 을 모두 닫고 다시 실행하세요."')
    lines.append(u'  End If')
    lines.append(u'  Err.Clear')
    lines.append(u'End If')
    lines.append(u'If errMsg = "" Then bOK = True')
    # 본문은 전부 이 안에서 돈다. 파일을 못 열었으면 통째로 건너뛰고
    # 아래 정리 구간으로 바로 간다.
    lines.append(u'If bOK Then')
    lines.append(u'Set ws = wb.Sheets("{0}")'.format(u"\uc774"))
    lines.append(u'ws.Range("AO139").Value = "{0}"'.format(ao139))
    lines.append(u'ws.Range("AO141").Value = "{0}"'.format(ao141))
    lines.append(u'ws.Range("AU148").Value = "{0}"'.format(region))

    # ── [수정] 단면 활성화 매크로(단면N개) 실행 전, 114셀은 데크 여부와 무관하게
    #    반드시 전부 False로 초기화해야 한다.
    #    단면N_ON은 Cells(bo_row,114)=False일 때만 행을 실제로 "활성화"(보이게)하고,
    #    True면 활성화 자체를 하지 않고 "데크 여부를 확인하세요" 메시지만 띄운 채 끝난다.
    #    즉 데크 단면이라고 해서 여기서 미리 114=True로 세팅해버리면, 그 단면은
    #    단면N개 매크로 안에서 활성화(행 보이기)조차 안 되고, 이어서 데크N을 호출해도
    #    "단면을 먼저 활성화해주세요"에 걸려 데크 적용이 실패하고 114가 다시 False로
    #    리셋된다. 데크가 2개 이상이거나 첫 단면이 아닌 경우 이 문제가 확실히 드러난다.
    #    → 활성화는 항상 114=False 상태에서 진행하고, 데크 적용(114=True)은 활성화가
    #      끝난 뒤 아래 데크N 호출 직전에만 세팅한다.
    MAX_SECTIONS = 8
    for n in range(1, MAX_SECTIONS + 1):
        slab_row_reset = 171 + (n - 1) * 2
        bo_row = 172 + (n - 1) * 2
        lines.append(u'ws.Cells({0},114).Value = False'.format(bo_row))
        # 분할타설(슬래브행/보행 각각): 이전 실행 잔여값 방지를 위해 매번 리셋 후
        # 아래 본 루프에서 실제 사용하는 단면만 다시 True/값으로 덮어쓴다.
        lines.append(u'ws.Cells({0},99).Value = False'.format(slab_row_reset))
        lines.append(u'ws.Cells({0},100).Value = "XXXXXXXX"'.format(slab_row_reset))
        lines.append(u'ws.Cells({0},99).Value = False'.format(bo_row))
        lines.append(u'ws.Cells({0},100).Value = "XXXXXXXX"'.format(bo_row))

    _vchk()
    _vstep(u"단면 활성화 매크로 " + macro_name)
    lines.append(u'objExcel.Run "{0}"'.format(macro_name))
    _vchk()
    for i,d in enumerate(danmyun_data):
        n=i+1; slab_row=171+(n-1)*2; bo_row=172+(n-1)*2; sam_sheet=u"\uc0bc{0}".format(n)
        _vchk()
        _vstep(u"{0}번 단면 기입".format(n))
        # 비고: 유저 입력값(또는 AI 스캔값) → AI{slab_row}/AI{bo_row}
        bigo_text = d.get("bigo", "")
        if bigo_text:
            lines.append(u'ws.Range("AI{0}").Value = "{1}"'.format(slab_row, bigo_text))
            lines.append(u'ws.Range("AI{0}").Value = "{1}"'.format(bo_row, bigo_text))
        # 계단실+보: 엑셀은 탭1 보폭/보높이가 다 있어야 '보 있음'으로 만든다.
        # 비어 있으면 배치값으로 채운다 (탭2 보X/보Y 가 비었으면 같이).
        if (dongbari_data and i < len(dongbari_data) and not d["deck"]
                and dongbari_data[i].get("sb_mode")):
            _evb = excel_layout_values(dongbari_data[i])
            if _evb is not None and _evb.get("beam"):
                d = dict(d)
                if not (d["bo1"] and d["bo2"]):
                    d["bo1"] = u"{0:.0f}".format(_evb["bw"])
                    d["bo2"] = u"{0:.0f}".format(_evb["bh"])
                    print(u"[계단실+보] {0}번 탭1 보폭/보높이가 비어 있어 {1} x {2} 로 "
                          u"엑셀에 넣습니다 (보 있음)".format(n, d["bo1"], d["bo2"]))
                for _k in ("slx", "sly", "box", "boy"):
                    _v = str(_evb[_k])
                    if not d.get(_k):
                        d[_k] = _v
                    elif d[_k] != _v:
                        print(u"[계단실+보] {0}번 탭2 {1} = {2} (도면 배치 {3}) - "
                              u"[삼단면 자동계산] 을 다시 누르세요".format(n, _k, d[_k], _v))
        if d["deck"]:
            lines.append(u'ws.Cells({0},114).Value = True'.format(bo_row))
            lines.append(u'ws.Cells({0},115).Value = "{1}"'.format(bo_row,d["slab"]))
            lines.append(u'objExcel.Run "\ub370\ud06c{0}"'.format(n))
            if d["bo1"] and d["bo2"]:
                lines.append(u'ws.Range("BE{0}").Value = "{1}"'.format(bo_row,d["bo1"]))
                lines.append(u'ws.Range("BH{0}").Value = "{1}"'.format(bo_row,d["bo2"]))
            deck_span = d.get("deck_span", "")
            if deck_span:
                bo_sheet = u"\ubcf4{0}".format(n)
                lines.append(u'wb.Sheets("{0}").Range("R50").Value = "{1}"'.format(bo_sheet, deck_span))
        else:
            lines.append(u'ws.Cells({0},114).Value = False'.format(bo_row))   # 이전 실행 잔여 데크체크 해제
            lines.append(u'ws.Range("BE{0}").Value = "{1}"'.format(slab_row,d["slab"]))
            if d["bo1"] and d["bo2"]:
                lines.append(u'ws.Range("BE{0}").Value = "{1}"'.format(bo_row,d["bo1"]))
                lines.append(u'ws.Range("BH{0}").Value = "{1}"'.format(bo_row,d["bo2"]))
            else:
                lines.append(u'objExcel.Run "\ub2e8\uba74{0}_\ubcf4\ud558\ubd80OFF"'.format(n))
        # 상부 경사 단면은 탭1 에 적은 층고가 '높은 쪽 끝' 값이라 도면의 B-B
        # 층고와 다르다. 엑셀에도 B-B 기준(동바리 상단 + 187 + 슬래브)을 넣어
        # 도면과 계산서가 같은 숫자를 보게 한다. 그 외 단면은 그대로.
        _cheungo = d["cheungo"]
        if dongbari_data and i < len(dongbari_data):
            _hbb = upslope_bb_height(dongbari_data[i])
            if _hbb is not None:
                _cheungo = u"{0:.0f}".format(_hbb)
                print(u"[상부경사] {0}번 엑셀 층고 {1} -> {2} (B-B 기준)".format(
                    n, d["cheungo"] or u"-", _cheungo))
                try:
                    dlog("UPSLOPE_XL_H", n=n, input_h=(d["cheungo"] or "-"),
                         bb_h=_cheungo)
                except Exception:
                    pass
        # 상부경사+보: 보 하부 행 층고는 '보 중심의 슬래브 상단' (= 보 하단 + 보춤).
        # 보는 경사 중간에 있어 B-B 층고(슬래브 최고 기둥 기준)를 그대로 쓰면
        # 엑셀이 계산하는 보 하부 동바리(층고 - 보춤)가 도면보다 길어진다.
        _cheungo_b = _cheungo
        if (dongbari_data and i < len(dongbari_data)
                and dongbari_data[i].get("upslope_mode")
                and dongbari_data[i].get("has_beam")
                and not dongbari_data[i].get("is_deck")):
            try:
                _Lx = upslope_beam_layout(dongbari_data[i])
                if _Lx.get("ok"):
                    _cheungo_b = u"{0:.0f}".format(_Lx["beam_top"])
                    print(u"[상부경사+보] {0}번 엑셀 보 하부 층고 {1} (보 하단 {2:.0f} + "
                          u"보춤 {3:.0f})".format(n, _cheungo_b, _Lx["beam_bot"], _Lx["bh"]))
            except Exception as _e:
                print(u"[상부경사+보] 보 하부 층고 계산 오류: {0}".format(_e))
        if _cheungo:
            lines.append(u'ws.Range("BJ{0}").Value = "{1}"'.format(slab_row,_cheungo))
            lines.append(u'ws.Range("BJ{0}").Value = "{1}"'.format(bo_row,_cheungo_b))
        # 분할타설(슬래브/보 각각): Cells(row,99)=여부, Cells(row,100)=분할높이(mm).
        # InputBox 매크로(분할높이N)를 직접 호출하지 않고 셀을 바로 기입한다
        # (분할높이N은 InputBox 기반이라 무인 실행 중엔 호출할 수 없음).
        if d.get("split_slab") and d.get("split_slab_h"):
            lines.append(u'ws.Cells({0},99).Value = True'.format(slab_row))
            lines.append(u'ws.Cells({0},100).Value = "{1}"'.format(slab_row, d["split_slab_h"]))
        if d.get("split_beam") and d.get("split_beam_h"):
            lines.append(u'ws.Cells({0},99).Value = True'.format(bo_row))
            lines.append(u'ws.Cells({0},100).Value = "{1}"'.format(bo_row, d["split_beam_h"]))
        if not d["deck"] and not (d["bo1"] and d["bo2"]):
            if d["slx"]: lines.append(u'wb.Sheets("{0}").Range("BE22").Value = "{1}"'.format(sam_sheet,d["slx"]))
            if d["sly"]: lines.append(u'wb.Sheets("{0}").Range("BE23").Value = "{1}"'.format(sam_sheet,d["sly"]))
        elif d["deck"]:
            if d["box"]: lines.append(u'wb.Sheets("{0}").Range("BE27").Value = "{1}"'.format(sam_sheet,d["box"]))
            if d["boy"]: lines.append(u'wb.Sheets("{0}").Range("BE28").Value = "{1}"'.format(sam_sheet,d["boy"]))
        else:
            if d["slx"]: lines.append(u'wb.Sheets("{0}").Range("BE22").Value = "{1}"'.format(sam_sheet,d["slx"]))
            if d["sly"]: lines.append(u'wb.Sheets("{0}").Range("BE23").Value = "{1}"'.format(sam_sheet,d["sly"]))
            if d["box"]: lines.append(u'wb.Sheets("{0}").Range("BE27").Value = "{1}"'.format(sam_sheet,d["box"]))
            if d["boy"]: lines.append(u'wb.Sheets("{0}").Range("BE28").Value = "{1}"'.format(sam_sheet,d["boy"]))
    # ── 벽연결재: 켠 단면은 체크셀 True + 벽연결재_N, 끈 단면은 되돌리기 ──
    if dongbari_data:
        _vchk()
        _vstep(u"벽연결재 매크로")
        lines.extend(wall_tie_vbs_lines(dongbari_data, len(danmyun_data)))
        lines.append(u'ws.Activate')
        lines.append(u'Err.Clear')
    # ── 최대 수평재 길이 기입 ──
    # 단면 N번: slab_row=171+(N-1)*2, bo_row=172+(N-1)*2
    # 슬래브 X최대 → BW{slab_row}, Y최대 → BT{slab_row}  (보 유무 관계없이 동일)
    # 보 하부 X최대 → BT{bo_row},   Y최대 → BW{bo_row}   (보 있는 경우만)
    if dongbari_data:
        for i, db in enumerate(dongbari_data):
            n = i + 1
            slab_row = 171 + (n - 1) * 2
            bo_row   = 172 + (n - 1) * 2
            x_max, y_max = get_max_spacing(db)
            # 슬래브: X최대→BW, Y최대→BT
            if x_max is not None:
                lines.append(u'ws.Range("BW{0}").Value = {1}'.format(slab_row, x_max))
            if y_max is not None:
                lines.append(u'ws.Range("BT{0}").Value = {1}'.format(slab_row, y_max))
            # 보 있는 경우: 보 하부 간격도 별도 계산
            _evb = excel_layout_values(db)
            if _evb is not None and _evb.get("beam"):
                # 계단실+보: 도면 배치의 보 하부 X 간격 / Y 배치 최대
                if _evb["bx_max"] is not None:
                    lines.append(u'ws.Range("BT{0}").Value = {1}'.format(bo_row, _evb["bx_max"]))
                if _evb["by_max"] is not None:
                    lines.append(u'ws.Range("BW{0}").Value = {1}'.format(bo_row, _evb["by_max"]))
            elif db["has_beam"]:
                try:
                    ys  = float(db["ys"]); hy = float(db["hy"])
                    # 보 하부 X: beam_inner_sp 최대값은 보 폭 무관하게 항상 609
                    bx_max = 609
                    yr2 = calc_spacing(ys, hy)
                    by_max = int(max(yr2[1])) if yr2 and yr2[1] else y_max
                    # 보 하부: X최대→BT, Y최대→BW
                    lines.append(u'ws.Range("BT{0}").Value = {1}'.format(bo_row, bx_max))
                    lines.append(u'ws.Range("BW{0}").Value = {1}'.format(bo_row, by_max))
                except Exception as e:
                    print(u"[보 하부 최대간격 오류 {0}번]: {1}".format(n, e))

    # 하중 셀값 읽기 (wb.Save 전)
    temp_dir = os.environ.get('TEMP', r'C:\Temp')
    _vchk()
    # 삼N 시트의 하중 셀은 수식이다. 통합문서가 '수동 계산' 으로 저장돼 있으면
    # 매크로가 값을 써 넣어도 다시 계산되지 않아 0 이나 #N/A 로 남는다.
    _vstep(u"재계산")
    lines.append(u'objExcel.Calculation = -4105')   # xlCalculationAutomatic
    lines.append(u'Err.Clear')
    lines.append(u'objExcel.CalculateFull')
    lines.append(u'Err.Clear')
    _vstep(u"하중 파일 준비")
    lines.append(u'Dim fsoLoad, fLoad, fDbg')
    lines.append(u'Set fsoLoad = CreateObject("Scripting.FileSystemObject")')
    for _ni in range(display_qty):
        _n = _ni + 1
        _sam = u'\uc0bc{0}'.format(_n)
        _load_path = os.path.join(temp_dir, 'load_{0}.txt'.format(_n)).replace('/', '\\').replace('\\', '\\\\')
        lines.append(u'Set fLoad = fsoLoad.CreateTextFile("{0}", True)'.format(_load_path))
        # BM18 = 풍하중(전 부재 등분포). 9번째 값으로 기록된다.
        _vchk()
        _vstep(u"하중 읽기 {0}".format(_sam))
        # 셀이 오류값(#N/A, #DIV/0!, #VALUE!, #REF!)이거나 비어 있으면
        # VBScript 가 그 값을 다루지 못해 '형식이 일치하지 않습니다'(오류 13)
        # 가 난다. 읽기 자체를 감싸고 실패하면 0 으로 적어 계속 간다.
        # (줄 수가 유지되므로 read_load_data 의 파싱이 안 깨진다)
        # ── 진단 덤프 ──
        # 읽는 그 순간의 상태를 그대로 받아 적는다. 수식/값/표시문자열이
        # 서로 다르면 계산 문제, 입력이 비어 있으면 기입 문제다.
        _dbg_path = os.path.join(temp_dir,
                                 'load_debug_{0}.txt'.format(_n)).replace('/', chr(92))
        lines.append(u'Set fDbg = fsoLoad.CreateTextFile("{0}", True)'.format(
            _dbg_path.replace(chr(92), chr(92) * 2)))
        lines.append(u'fDbg.WriteLine "=== {0} ==="'.format(_sam))
        lines.append(u'fDbg.WriteLine "load path=[{0}]"'.format(
            _load_path.replace('"', "'")))
        lines.append(u'Err.Clear')
        lines.append(u'fDbg.WriteLine "fLoad 있음? " & (Not (fLoad Is Nothing))')
        lines.append(u'If Err.Number <> 0 Then')
        lines.append(u'  fDbg.WriteLine "fLoad 확인 실패: " & Err.Description')
        lines.append(u'  Err.Clear')
        lines.append(u'End If')
        lines.append(u'Err.Clear')
        lines.append(u'Err.Clear')
        lines.append(u'fDbg.WriteLine "Calculation=" & objExcel.Calculation & '
                     u'"   (-4105 자동 / -4135 수동)"')
        lines.append(u'Err.Clear')
        _slab_row = 171 + (_n - 1) * 2
        _bo_row   = 172 + (_n - 1) * 2
        for _lbl, _sh, _ref in (
                (u"슬래브두께", u"이", "BE{0}".format(_slab_row)),
                (u"층고",       u"이", "BJ{0}".format(_slab_row)),
                (u"X최대간격",  u"이", "BW{0}".format(_slab_row)),
                (u"Y최대간격",  u"이", "BT{0}".format(_slab_row)),
                (u"보1",        u"이", "BE{0}".format(_bo_row)),
                (u"보2",        u"이", "BH{0}".format(_bo_row)),
                (u"X갯수",      _sam,  "BE22"),
                (u"Y갯수",      _sam,  "BE23"),
                (u"보X갯수",    _sam,  "BE27"),
                (u"보Y갯수",    _sam,  "BE28")):
            lines.append(u'Err.Clear')
            lines.append(u'vCell = wb.Sheets("{0}").Range("{1}").Value'.format(_sh, _ref))
            lines.append(u'If Err.Number <> 0 Then')
            lines.append(u'  fDbg.WriteLine "[입력] {0}!{1} <읽기실패> " & Err.Description'
                         .format(_sh, _ref))
            lines.append(u'  Err.Clear')
            lines.append(u'Else')
            lines.append(u'  fDbg.WriteLine "[입력] {0}!{1} = [" & vCell & "]'
                         u'  type=" & TypeName(vCell) & "   {2}"'
                         .format(_sh, _ref, _lbl))
            lines.append(u'End If')
            lines.append(u'Err.Clear')
        for _cell in ['BK21','BK22','BN21','BN22','BK25','BK26','BN25','BN26','BM18']:
            lines.append(u'Err.Clear')
            lines.append(u'fDbg.WriteLine "{0} formula=[" & '
                         u'wb.Sheets("{1}").Range("{0}").Formula & "]  value=[" & '
                         u'wb.Sheets("{1}").Range("{0}").Value & "]  text=[" & '
                         u'wb.Sheets("{1}").Range("{0}").Text & "]  type=" & '
                         u'TypeName(wb.Sheets("{1}").Range("{0}").Value)'
                         .format(_cell, _sam))
            lines.append(u'If Err.Number <> 0 Then')
            lines.append(u'  fDbg.WriteLine "{0} <읽기실패> " & Err.Description'.format(_cell))
            lines.append(u'  Err.Clear')
            lines.append(u'End If')
            lines.append(u'Err.Clear')
        # BK21 이 참조하는 셀(= 수식 안의 주소)까지 한 칸 더 따라간다
        lines.append(u'Err.Clear')
        lines.append(u'fDbg.WriteLine "V207 formula=[" & '
                     u'wb.Sheets("{0}").Range("V207").Formula & "]  value=[" & '
                     u'wb.Sheets("{0}").Range("V207").Value & "]"'.format(_sam))
        lines.append(u'Err.Clear')

        for _cell in ['BK21','BK22','BN21','BN22','BK25','BK26','BN25','BN26','BM18']:
            lines.append(u'Err.Clear')
            lines.append(u'vCell = wb.Sheets("{0}").Range("{1}").Value'.format(_sam, _cell))
            # [수정] IsError 는 VBScript 에 없는 함수다(VBA 전용). 호출하면
            # '형식이 일치하지 않습니다'(오류 13) 가 나고, On Error Resume Next
            # 때문에 죽지는 않지만 Err 가 세팅된 채로 넘어간다. 그 상태에서
            # 다음 셀의 'If Err.Number <> 0' 에 걸려 멀쩡한 값이 0 으로 덮였다.
            # Variant 대신 문자열로 받고, 변환 실패 때만 "0" 으로 떨어진다.
            lines.append(u'If Err.Number <> 0 Then')
            lines.append(u'  Err.Clear')
            lines.append(u'  vCell = 0')
            lines.append(u'End If')
            lines.append(u'If IsEmpty(vCell) Or IsNull(vCell) Then vCell = 0')
            lines.append(u'sVal = "0"')
            lines.append(u'Err.Clear')
            lines.append(u'sVal = CStr(vCell)')
            lines.append(u'If Err.Number <> 0 Then')
            lines.append(u'  Err.Clear')
            lines.append(u'  sVal = "0"')
            lines.append(u'End If')
            lines.append(u'If sVal = "" Then sVal = "0"')
            lines.append(u'fLoad.WriteLine sVal')
            lines.append(u'fDbg.WriteLine "WRITE {0} -> [" & sVal & "]"'.format(_cell))
            lines.append(u'Err.Clear')
        lines.append(u'fLoad.Close')
        lines.append(u'Err.Clear')
        lines.append(u'fDbg.Close')
        lines.append(u'Err.Clear')
    # [수정] 중간에 오류가 나도 반드시 엑셀을 닫는다.
    # 예전에는 오류 시 Quit 까지 못 가서 Visible=False 인 엑셀 프로세스가
    # 백그라운드에 남아 파일을 잡고 있었다(재부팅해야 풀림).
    # ── 본문 끝: 저장까지가 If bOK Then 안이다 ──
    _vchk()
    _vstep(u"저장")
    lines.append(u'  If Err.Number <> 0 And errMsg = "" Then errMsg = "[" & curStep & "] " & Err.Description')
    lines.append(u'  Err.Clear')
    lines.append(u'  wb.Save')
    lines.append(u'  If Err.Number <> 0 Then')
    lines.append(u'    If errMsg = "" Then errMsg = "저장 실패: " & Err.Description')
    lines.append(u'    Err.Clear')
    lines.append(u'  End If')
    lines.append(u'End If')
    # ── 여기부터는 무슨 일이 있어도 실행되는 정리 구간 ──
    lines.append(u'Err.Clear')
    lines.append(u'If Not wb Is Nothing Then')
    lines.append(u'  wb.Close False')
    lines.append(u'  Err.Clear')
    lines.append(u'End If')
    lines.append(u'If Not objExcel Is Nothing Then')
    lines.append(u'  objExcel.Quit')
    lines.append(u'  Err.Clear')
    lines.append(u'End If')
    lines.append(u'Set ws = Nothing')
    lines.append(u'Set wb = Nothing')
    lines.append(u'Set objExcel = Nothing')
    lines.append(u'If errMsg <> "" Then')
    lines.append(u'  WScript.StdErr.WriteLine errMsg')
    lines.append(u'  WScript.Quit 1')
    lines.append(u'End If')
    lines.append(u'WScript.Quit 0')

    vbs_path=os.path.join(os.environ.get("TEMP",r"C:\Temp"),"run_macro.vbs")
    with open(vbs_path,"w",encoding="mbcs") as f: f.write(u"\r\n".join(lines))

    # 지난 실행이 남긴 소유자 파일(~$...) 치우기. 엑셀이 하나도 안 떠 있을
    # 때만 건드리므로 사용자가 보고 있는 파일을 건드릴 일은 없다.
    cleanup_excel_lock(excel_path, only_if_no_excel=True)

    before = excel_pids()
    try:
        result = subprocess.run(["cscript","//NoLogo",vbs_path],
                                capture_output=True, text=True, timeout=VBS_TIMEOUT,
                                creationflags=_NO_WINDOW)
        rc  = result.returncode
        out = result.stderr or result.stdout or u""
    except subprocess.TimeoutExpired:
        rc  = -1
        out = (u"{0}초 안에 끝나지 않아 중단했습니다.\n"
               u"매크로가 확인 창(MsgBox)을 띄운 채 멈췄을 수 있습니다. "
               u"숨겨진 Excel 이라 누를 수가 없습니다.").format(VBS_TIMEOUT)
    except Exception as e:
        rc  = -1
        out = u"VBS 실행 실패: {0}".format(e)

    if rc != 0:
        # 실패한 스크립트를 남겨 둔다. 다음 실행이 run_macro.vbs 를 덮어쓰기
        # 때문에, 원인을 짚으려면 이 사본이 필요하다.
        try:
            _keep = os.path.join(os.environ.get("TEMP", r"C:\Temp"),
                                 "run_macro_error.vbs")
            shutil.copy2(vbs_path, _keep)
            print(u"[보관] 실패한 스크립트: {0}".format(_keep))
        except Exception:
            _keep = None
        # 우리가 띄운 Excel 만 골라 정리한다. before 에 있던 것(사용자가
        # 따로 열어 둔 창)은 손대지 않는다.
        killed = kill_new_excel(before)
        cleanup_excel_lock(excel_path, only_if_no_excel=False)
        err_msg = out or u"(오류 메시지 없음)"
        if killed:
            err_msg += u"\n\n남아 있던 Excel {0}개와 잠금파일을 정리했습니다.".format(killed)
        print(u"[VBA 오류]: {0}".format(err_msg))
        messagebox.showerror(u"VBA 실행 오류", err_msg)
        return False

    # 벽연결재 매크로 결과 (VBS 표준출력)
    try:
        _wt = wall_tie_vbs_report(result.stdout)
        if _wt["on"]:
            print(u"[벽연결재] 엑셀 적용: {0}번".format(u", ".join(_wt["on"])))
        if _wt["off"]:
            print(u"[벽연결재] 엑셀 해제: {0}번".format(u", ".join(_wt["off"])))
        _wt_bad = []
        if _wt["skip"]:
            _wt_bad.append(u"{0}번: 삼 시트가 숨겨져 있어 실행 안 함".format(
                u", ".join(_wt["skip"])))
        for _e in _wt["err"]:
            _wt_bad.append(u"{0}".format(_e))
        if _wt_bad:
            print(u"[벽연결재] 엑셀 미적용 - " + u" / ".join(_wt_bad))
            messagebox.showwarning(
                u"벽연결재 엑셀 미적용",
                u"아래 단면은 엑셀 벽연결재 매크로가 적용되지 않았습니다.\n\n"
                + u"\n".join(_wt_bad)
                + u"\n\nMGT·도면에는 벽연결재가 들어가 있습니다. "
                  u"엑셀에서 직접 확인해 주세요.")
    except Exception as _e:
        print(u"[벽연결재] 결과 확인 오류: {0}".format(_e))

    # 정상 종료여도 혹시 남아 있으면 정리한다 (Quit 직후 잠깐 남는 경우가 있다)
    kill_new_excel(before)
    return True

# ============================================================
# 통합 입력창
# ============================================================
# ============================================================
# 동바리 배치 미리보기 창
# ============================================================
def find_upgrade_max_h(length, current_max_h, min_gap=100):
    """305 포함 배치에서 305 없이 해결되는 최소 상위 max_h 탐색. 없으면 None."""
    def _calc(l, mh):
        l = float(l); mh = int(mh)
        cands = [s for s in SPACING if s <= mh]; cands.sort(reverse=True)
        for main_h in cands:
            mc = int(l // main_h)
            for n in range(mc, 0, -1):
                rem = l - n * main_h; gap = rem / 2.0
                if gap >= min_gap and gap <= main_h / 2.0 + 0.01:
                    return gap, [main_h] * n
            for sub_h in [s for s in cands if s < main_h]:
                for n in range(mc, 0, -1):
                    for ns in range(1, 4):
                        total = n * main_h + ns * sub_h; gap = (l - total) / 2.0
                        if gap < 0: break
                        if gap >= min_gap and gap <= main_h / 2.0 + 0.01:
                            return gap, [sub_h]*ns + [main_h]*n
        return None
    for next_max in [s for s in SPACING if s > current_max_h]:
        r = _calc(length, next_max)
        if r and 305 not in r[1]:
            return next_max, r
    return None, None


def show_preview_window(entries_tab3, entries_tab1, total_qty, parent=None,
                        upslope_vars=None, slope_profiles=None,
                        stair_profiles=None):
    from collections import Counter

    def format_sp(spacings):
        if not spacings: return u"-"
        cnt = Counter(spacings)
        parts = []
        for sp in sorted(cnt.keys(), reverse=True):
            c = cnt[sp]
            parts.append(u"{0}@{1:,}".format(c,sp) if c>1 else u"{0:,}".format(sp))
        result = u" + ".join(parts)
        if len(cnt) >= 3:
            result += u"  ※3종혼용"
        if 305 in cnt:
            result += u"  ※305포함"
        return result

    # ── 데이터 수집 ──
    rows = []        # (단면, 방향, 총길이, 수평재구성, 수직재수, 여유gap, 단면정보)
    upgrade_msgs = []  # 305 포함 시 권유 메시지
    for i in range(total_qty):
        ls_v,hl_v,ys_v,hy_v,has_v,rs_v,bw_v,bh_v,bg_v,jack_v,\
        stair_v,stair_R_v,stair_T_v,stair_N_v,stair_dir_v,\
        stair_aa_offset_v,stair_bb_offset_v,bgr_v,slope_v,stair_center_v = entries_tab3[i]
        slab_v,bo1_v,bo2_v,cheungo_v,deck_v,deck_span_v,bigo_v,\
        split_slab_v,split_slab_h_v,split_beam_v,split_beam_h_v = entries_tab1[i]
        n = i+1
        try:
            ls=float(ls_v.get() or "0"); hl=float(hl_v.get() or "1219")
            ys=float(ys_v.get() or "0"); hy=float(hy_v.get() or "1219")
            h=float(cheungo_v.get() or "6000"); st=float(slab_v.get() or "150")
            # 데크 체크(탭1 deck_v) 시 실제 처리(on_confirm/draw_dongbari)와 동일하게
            # 보유무를 강제 True로 반영, beam_gap은 사용자가 1219/914 중 선택 가능
            # (이전에는 탭3 입력값만 봐서 데크 체크를 해도 미리보기에 전혀 반영 안 되던 문제 수정)
            is_deck = deck_v.get()
            has_beam = True if is_deck else has_v.get()
            jack_user = int(jack_v.get().strip()) if jack_v.get().strip() else None
        except:
            rows.append((u"{0}번".format(n), u"오류", u"-", u"입력값 오류", u"-", u"-", u"-"))
            continue

        if ls<=0 or ys<=0:
            rows.append((u"{0}번".format(n), u"-", u"-", u"LS/YS 미입력", u"-", u"-", u"-"))
            continue

        sec_info = u""
        lbl_n = u"{0}번".format(n)

        # ── [미리보기 정합] ──────────────────────────────────────────
        # 도면 생성(draw_dongbari_*)은 읽어들인 프로파일로 LS·층고·슬래브두께·
        # 단높이를 덮어쓴다. 미리보기가 탭 입력값만 보면 배치가 달라 보이므로
        # 여기서 같은 보정을 먼저 한다. LS 가 달라지면 수평재 구성과 수직재
        # 개수가 통째로 바뀌기 때문에 이게 가장 눈에 띄는 차이였다.
        _prof_aa_p = (stair_profiles[i].get("aa")
                      if (stair_profiles and i < len(stair_profiles)) else None)
        _prof_bb_p = (stair_profiles[i].get("bb")
                      if (stair_profiles and i < len(stair_profiles)) else None)
        try:
            stair_profile_normalize(_prof_aa_p)
            stair_profile_normalize(_prof_bb_p)
        except Exception:
            _log_exc(u"show_preview_window")
        _slope_p   = (slope_profiles[i].get("p")
                      if (slope_profiles and i < len(slope_profiles)) else None)
        _ups_p     = (upslope_vars[i]
                      if (upslope_vars and i < len(upslope_vars)) else None)

        _stair_ref = None
        if stair_v.get() and (_prof_aa_p or _prof_bb_p):
            # draw_dongbari_stair 와 같은 순서로 덮어쓴다
            _stair_ref = _prof_aa_p if _prof_aa_p else _prof_bb_p
            try:
                ls = float(_stair_ref["width"])
                _base_p = min(p["y_min"] for p in (_prof_aa_p, _prof_bb_p) if p)
                _top_p = None
                for _pp in (_prof_aa_p, _prof_bb_p):
                    if _pp and _pp.get("slab_top") is not None:
                        _top_p = (_pp["slab_top"] if _top_p is None
                                  else max(_top_p, _pp["slab_top"]))
                        if _pp.get("slab_t"):
                            st = float(_pp["slab_t"])
                if _top_p is not None:
                    h = float(_top_p) - float(_base_p)
            except Exception:
                _stair_ref = None

        _slope_lv = None          # 하부경사 바닥 레벨 (표시용)
        if slope_v.get() and _slope_p is not None:
            # 도면 쪽 규칙을 그대로 따른다.
            #   보 없음 : draw_dongbari_slope       → LS = prof["width"]
            #   보 있음 : draw_dongbari_slope_beam / _slope_deck
            #             → LS/RS 는 입력값 유지 (LS 는 '보 좌측 길이' 다)
            # 유효층고는 '실제 수직재 자리' 의 바닥을 읽어야 하므로, 경우마다
            # 좌표 집합과 기준점(보 중심 오프셋)이 다르다.
            try:
                _xoff = 0.0
                _slope_cols = []
                if not has_beam:
                    ls = float(_slope_p["width"])
                    _slope_cols = list(get_coords(ls, hl)[1] or [])
                else:
                    _bw2 = float(bw_v.get() or "500")
                    _rs2 = float(rs_v.get() or "0")
                    _xoff = ls + _bw2 / 2.0
                    _bgr2 = bg_v.get().strip()
                    if is_deck:
                        _bg2 = float(_bgr2 if _bgr2 in ("914", "1219") else "1219")
                        _nv2 = get_beam_vert_count(_bw2)
                        _bh2 = (_nv2 - 1) * 609.0 / 2.0
                        _bc2 = [-_bh2 + k * 609.0 for k in range(_nv2)]
                        _slope_cols = [_bc2[0] - _bg2] + _bc2 + [_bc2[-1] + _bg2]
                    else:
                        _bg2 = float(_bgr2 or "305")
                        _bgr3 = float(bgr_v.get().strip() or _bg2)
                        _br2 = calc_spacing_with_beam(ls, _rs2, _bw2, _bg2, hl,
                                                      beam_gap_r=_bgr3)
                        if _br2 and _br2[0] is not None:
                            _slope_cols = list(_br2[1] or [])
                _raw_p = {}
                for _c in _slope_cols:
                    _raw_p[float(_c)] = slope_level_at(
                        _slope_p, _slope_p["x_min"] + float(_c) + _xoff)
                if _raw_p:
                    _lvmin = min(_raw_p.values())
                    h = float(h) - (_lvmin - _slope_p["y_min"])
                    _slope_lv = (0.0, max(_raw_p.values()) - _lvmin)
            except Exception:
                _slope_lv = None
        # ─────────────────────────────────────────────────────────────

        # 계단실 모드: draw_dongbari와 동일하게 최우선으로 분기(보 유무와 무관)
        is_stair = stair_v.get()
        if is_stair:
            try:
                stair_R = float(stair_R_v.get() or "175")
                stair_T = float(stair_T_v.get() or "260")
                stair_N = int(stair_N_v.get() or "10")
                stair_dir_val = stair_dir_v.get().strip() or "LR"
            except:
                rows.append((lbl_n, u"계단실", u"-", u"계단실 입력값 오류", u"-", u"-", u"-"))
                continue
            # 계단 프로파일을 읽었으면 도면과 같은 값으로 바꾼다
            if _stair_ref is not None:
                try:
                    if _stair_ref.get("T"):
                        stair_T = float(_stair_ref["T"])
                    if _stair_ref.get("R"):
                        stair_R = float(_stair_ref["R"])
                    if _stair_ref.get("N"):
                        stair_N = int(_stair_ref["N"])
                    stair_dir_val = ("LR" if _stair_ref.get("rise_dir") == "R"
                                     else "RL")
                except Exception:
                    _log_exc(u"show_preview_window")

            low_gap, high_gap, aa_coords_st, aa_spacings_st = get_coords_stair(ls, hl, stair_T, stair_dir_val)
            if aa_coords_st is None:
                rows.append((lbl_n, u"X(계단)", u"{0:,.0f}".format(ls), u"X방향 계산실패", u"-", u"-", u"-"))
                continue
            _center_st = stair_center_value(stair_center_v.get() or 305)
            bb_gap_st, bb_coords_st = get_coords_stair_y(ys, hy, center=_center_st)
            _stair_y_result = calc_spacing_stair_y(ys, hy, center=_center_st)
            bb_spacings_st = _stair_y_result[1] if _stair_y_result else None
            if bb_coords_st is None:
                _alt_c = [c for c in (305, 400, 500, 609, 914, 1219)
                          if calc_spacing_stair_y(ys, hy, center=c)]
                rows.append((lbl_n, u"Y", u"{0:,.0f}".format(ys),
                             u"Y방향 계산실패 (중간재 {0}) — 가능한 중간재: {1}".format(
                                 _center_st,
                                 (u", ".join(str(c) for c in _alt_c) if _alt_c else u"없음")),
                             u"-", u"-", u"-"))
                continue

            if _stair_ref is not None:
                try:   # 도면과 같은 기준 바닥 보정 (중간 슬래브)
                    h = float(h) - stair_profile_shift(_prof_aa_p, _prof_bb_p,
                                                       aa_coords_st)
                except Exception:
                    _log_exc(u"show_preview_window")
            sec_high = calc_stair_section(h, st, jack_user=jack_user)
            if sec_high:
                _warn_st = u"  ⚠범위외" if (sec_high["top"] < 280 or sec_high["top"] > 400) else u""
                sec_info_st = u"최고단 기준: 잭{0}/P17×{1}/상부재{2}/유헤드{3:.1f}{4}".format(
                    sec_high["jack"], sec_high["n_p17"], sec_high["upper"], sec_high["top"], _warn_st)
            else:
                sec_info_st = u"⚠단면계산불가 (h={0:.0f}/st={1:.0f})".format(h, st)

            total_rise = stair_R * stair_N
            rows.append((lbl_n,
                u"X(계단)",
                u"{0:,.0f}".format(ls),
                u"{0}  ※계단실(낮은쪽 gap 고정)".format(format_sp(aa_spacings_st)),
                u"{0}".format(len(aa_coords_st)),
                u"{0:,.1f} / {1:,.1f}".format(low_gap, high_gap),
                sec_info_st))
            rows.append((u"",
                u"Y",
                u"{0:,.0f}".format(ys),
                u"{0}".format(format_sp(bb_spacings_st)),
                u"{0}".format(len(bb_coords_st)),
                u"{0:,.1f} / {0:,.1f}".format(bb_gap_st),
                u"총 단수 {0}단 × 단높이 {1:,.0f} = 전체 높이차 {2:,.0f}".format(
                    stair_N, stair_R, total_rise)))
            continue

        # ── 상부 경사: draw_dongbari_upper_slope 와 같은 계산을 돌린다 ──
        if _ups_p is not None and _ups_p["on"].get():
            try:
                _drop = float(_ups_p["drop"].get().strip() or "0")
            except Exception:
                _drop = 0.0
            _high = (_ups_p["dir"].get().strip().upper() or "R")
            if _drop <= 0:
                rows.append((lbl_n, u"상부경사", u"{0:,.0f}".format(ls),
                             u"낙차 미입력 — 도면이 생성되지 않습니다",
                             u"-", u"-", u"-"))
                continue
            if has_beam:
                rows.append((lbl_n, u"상부경사", u"{0:,.0f}".format(ls),
                             u"보 있는 상부경사는 아직 지원하지 않습니다 "
                             u"— 도면이 생성되지 않습니다", u"-", u"-", u"-"))
                continue
            _gap_u, _aa_u = get_coords(ls, hl)
            _, _sp_u = calc_spacing(ls, hl)
            _gy_u, _bb_u = get_coords(ys, hy)
            _byr = calc_spacing(ys, hy)
            if _aa_u is None or _bb_u is None:
                rows.append((lbl_n, u"상부경사", u"{0:,.0f}".format(ls),
                             u"배치 계산 실패 (LS/HL/YS/HY 확인)",
                             u"-", u"-", u"-"))
                continue
            try:
                _cos_u  = upslope_cos(_drop, ls)
                _formv  = (st + UPSLOPE_FORM_H) / _cos_u
                _tg_u = {}
                for _c in _aa_u:
                    _tg_u[float(_c)] = upslope_h_at(
                        h, _drop, _high, ls, float(_c)) - _formv
                _jack_u, _cols_u = build_upper_slope_columns(
                    _tg_u, jack_user=jack_user)
                _xo_u  = sorted(_cols_u)
                _spn_u = upslope_span_links(_xo_u, _cols_u, _jack_u)
                _fre_u = upslope_free_lengths(_xo_u, _cols_u, _spn_u)
            except Exception as _e:
                rows.append((lbl_n, u"상부경사", u"{0:,.0f}".format(ls),
                             u"상부 구성 계산 실패: {0}".format(_e),
                             u"-", u"-", u"-"))
                continue

            _n17 = [_cols_u[x]["n_p17"] for x in _xo_u]
            _upp = sorted(set(int(_cols_u[x]["upper"]) for x in _xo_u), reverse=True)
            _top = [_cols_u[x]["top"] for x in _xo_u]
            _err = [abs(_cols_u[x]["err"]) for x in _xo_u]
            _hmax = max(_cols_u[x]["head"] for x in _xo_u)
            _h_bb = _hmax + UPSLOPE_FORM_H + st
            _flag = u""
            if max(_err) > UPSLOPE_ERR_TOL:
                _flag += u"  ⚠틈 최대 {0:.1f}".format(max(_err))
            if max(_top) > UPSLOPE_TOP_WARN:
                _flag += u"  ⚠유헤드 {0:.1f}".format(max(_top))
            if max(_fre_u.values()) > UPSLOPE_FREE_LIMIT:
                _flag += u"  ⚠미지지 {0:,.0f}".format(max(_fre_u.values()))
            _n17_txt = (u"{0}".format(_n17[0]) if min(_n17) == max(_n17)
                        else u"{0}~{1}".format(min(_n17), max(_n17)))
            _upp_txt = u"·".join(str(v) for v in _upp)
            sec_info_u = u"잭{0} 공통 / P17×{1} / 상부재 {2} / 유헤드 {3:.0f}~{4:.0f}{5}".format(
                _jack_u, _n17_txt, _upp_txt, min(_top), max(_top), _flag)

            rows.append((lbl_n,
                u"X(상부경사)",
                u"{0:,.0f}".format(ls),
                u"{0}  ※낙차 {1:,.1f} / 높은쪽 {2}".format(
                    format_sp(_sp_u), _drop, _high),
                u"{0}".format(len(_aa_u)),
                u"{0:,.1f} / {0:,.1f}".format(_gap_u),
                sec_info_u))
            rows.append((u"",
                u"Y",
                u"{0:,.0f}".format(ys),
                u"{0}".format(format_sp(_byr[1] if _byr else [])),
                u"{0}".format(len(_bb_u)),
                u"{0:,.1f} / {0:,.1f}".format(_gy_u),
                u"B-B 층고 {0:,.0f} = 동바리 상단 {1:,.0f} + 형틀 {2:.0f} + 슬래브 {3:.0f}".format(
                    _h_bb, _hmax, UPSLOPE_FORM_H, st)))
            continue

        # ── 하부 경사인데 바닥선을 안 읽었으면 도면이 안 나온다 ──
        if slope_v.get() and _slope_p is None:
            rows.append((lbl_n, u"하부경사", u"{0:,.0f}".format(ls),
                         case_read_name("slope") + u" 로 바닥선을 읽어야 합니다 "
                         u"— 도면이 생성되지 않습니다", u"-", u"-", u"-"))
            continue

        if has_beam:
            try:
                rs=float(rs_v.get() or "0"); beam_w=float(bw_v.get() or "500")
                beam_h=float(bh_v.get() or "800")
                # 데크: beam_gap은 사용자가 1219/914 중 선택(on_confirm/draw_dongbari와 동일 규칙)
                if is_deck:
                    _bg_raw = bg_v.get().strip()
                    beam_gap = float(_bg_raw) if _bg_raw in ("914","1219") else 1219.0
                else:
                    beam_gap = float(bg_v.get() or "305")
            except:
                rs=beam_w=beam_h=beam_gap=0.0

            _bgr = beam_gap if is_deck else float(bgr_v.get().strip() or beam_gap)
            br = calc_spacing_with_beam(ls, rs, beam_w, beam_gap, hl, beam_gap_r=_bgr)
            if br[0] is None:
                rows.append((lbl_n, u"X", u"{0:,.0f}".format(ls), u"X방향 계산실패", u"-", u"-", u"-"))
                continue
            lg, aa_coords, _, left_sp, right_sp, rg, half = br
            left_c  = [c for c in aa_coords if c < -half]
            right_c = [c for c in aa_coords if c > +half]
            bx_cnt  = get_beam_vert_count(beam_w)

            bb = calc_spacing(ys, hy)
            yg = bb[0] if bb else 0
            y_sp = bb[1] if bb else []
            y_cnt = len(y_sp)+1 if bb else 0

            if is_deck:
                # ── 데크 전용: 슬래브 미지지, 보 양옆 beam_gap(1219/914) 확장 수직재만 ──
                # (draw_dongbari의 is_deck 분기와 동일한 좌표 구성)
                _nvert = bx_cnt
                beam_coords = [-half + k*609.0 for k in range(_nvert)]
                deck_coords = [beam_coords[0]-beam_gap] + beam_coords + [beam_coords[-1]+beam_gap]
                deck_spacings = [int(beam_gap)] + [609]*(_nvert-1) + [int(beam_gap)]

                # 데크는 보 단면 하나로 계산(슬래브 무관) — draw_dongbari 와 동일
                sec_beam, _dk_j, _dk_fb = calc_deck_section(h, beam_h, jack_user=jack_user)
                sec_info = u""
                if sec_beam:
                    _warnb = u"  ⚠범위외" if (sec_beam["top"] < 280 or sec_beam["top"] > 400) else u""
                    sec_info = u"보(데크): 잭{0}/P17×{1}/상부재{2}/유헤드{3:.1f}{4}".format(
                        sec_beam["jack"],sec_beam["n_p17"],sec_beam["upper"],sec_beam["top"],_warnb)
                    if _dk_fb:
                        sec_info += u"  ※잭 {0}→{1} 대체".format(jack_user, _dk_j)
                else:
                    sec_info = u"⚠단면계산불가 (h={0:.0f}/보높={1:.0f})".format(h, beam_h)

                _dk_lbl = u"X(데크/경사)" if _slope_lv else u"X(데크)"
                _dk_note = u"{0}  ※데크(보+양옆{1:,.0f}확장)".format(
                    format_sp(deck_spacings), beam_gap)
                if _slope_lv:
                    _dk_note += u"  ※하부경사 바닥 {0:,.0f}~{1:,.0f}".format(
                        _slope_lv[0], _slope_lv[1])
                rows.append((lbl_n,
                    _dk_lbl,
                    u"{0:,.0f}".format(ls+beam_w+rs),
                    _dk_note,
                    u"{0}".format(len(deck_coords)),
                    u"{0:,.0f} / {0:,.0f}".format(beam_gap),
                    sec_info))
                rows.append((u"",
                    u"Y",
                    u"{0:,.0f}".format(ys),
                    u"{0}".format(format_sp(y_sp)),
                    u"{0}".format(y_cnt),
                    u"{0:,.1f} / {0:,.1f}".format(yg),
                    u""))
                continue

            # 305 포함 시 업그레이드 권유 수집 (보 있는 경우, 데크 제외)
            for dir_lbl, sp_list, length_val, cur_max in [
                (u"X(좌)", left_sp,  ls, hl),
                (u"X(우)", right_sp, rs if 'rs' in dir() else 0, hl),  # noqa
                (u"Y",     y_sp,     ys, hy),
            ]:
                if sp_list and 305 in sp_list:
                    nxt, nr = find_upgrade_max_h(length_val, cur_max)
                    if nxt:
                        upgrade_msgs.append(
                            u"[{0}번 {1}] 최대수평재 {2:,}→{3:,} 으로 올리면 305 제거 가능 "
                            u"(gap={4:.1f}, 배치: {5})".format(
                                n, dir_lbl, int(cur_max), nxt, nr[0],
                                u" + ".join(str(s) for s in sorted(nr[1], reverse=True))))
                    else:
                        upgrade_msgs.append(
                            u"[{0}번 {1}] 305 포함 — 상위 수평재로도 305 제거 불가".format(n, dir_lbl))

            sec_slab, sec_beam = calc_section_pair(h, st, beam_h, jack_user=jack_user)
            sec_info = u""
            if sec_slab:
                _warn = u"  ⚠범위외" if (sec_slab["top"] < 280 or sec_slab["top"] > 400) else u""
                sec_info = u"슬: 잭{0}/P17×{1}/상부재{2}/유헤드{3:.1f}{4}".format(
                    sec_slab["jack"],sec_slab["n_p17"],sec_slab["upper"],sec_slab["top"],_warn)
            else:
                sec_info = u"⚠단면계산불가 (h={0:.0f}/st={1:.0f}/보높={2:.0f})".format(h, st, beam_h)
            if sec_beam:
                _warn2 = u"  ⚠범위외" if (sec_beam["top"] < 280 or sec_beam["top"] > 400) else u""
                sec_info += u"  /  보: 잭{0}/P17×{1}/상부재{2}/유헤드{3:.1f}{4}".format(
                    sec_beam["jack"],sec_beam["n_p17"],sec_beam["upper"],sec_beam["top"],_warn2)

            rows.append((lbl_n,
                u"X(좌)",
                u"{0:,.0f}".format(ls),
                u"{0}".format(format_sp(left_sp)),
                u"{0}".format(len(left_c)),
                u"{0:,.1f} / {0:,.1f}".format(lg),
                sec_info))
            rows.append((u"",
                u"X(보)",
                u"{0:,.0f}".format(beam_w),
                u"보하부 gap={0:,.0f}".format(beam_gap),
                u"{0}".format(bx_cnt),
                u"-",
                u""))
            rows.append((u"",
                u"X(우)",
                u"{0:,.0f}".format(rs),
                u"{0}".format(format_sp(right_sp)),
                u"{0}".format(len(right_c)),
                u"{0:,.1f} / {0:,.1f}".format(rg),
                u""))
            rows.append((u"",
                u"Y",
                u"{0:,.0f}".format(ys),
                u"{0}".format(format_sp(y_sp)),
                u"{0}".format(y_cnt),
                u"{0:,.1f} / {0:,.1f}".format(yg),
                u""))

        else:
            xr = calc_spacing(ls, hl)
            yr = calc_spacing(ys, hy)
            sec = calc_section(h, st, jack_user=jack_user)
            sec_info = u""
            if sec:
                _warn3 = u"  ⚠범위외" if (sec["top"] < 280 or sec["top"] > 400) else u""
                sec_info = u"잭{0}/P17×{1}/상부재{2}/유헤드{3:.1f}{4}".format(
                    sec["jack"],sec["n_p17"],sec["upper"],sec["top"],_warn3)
            else:
                sec_info = u"⚠단면계산불가 (h={0:.0f}/st={1:.0f})".format(h, st)

            # 305 포함 시 업그레이드 권유 수집
            if xr and 305 in xr[1]:
                nxt, nr = find_upgrade_max_h(ls, hl)
                if nxt:
                    upgrade_msgs.append(
                        u"[{0}번 X축] 최대수평재 {1:,}→{2:,} 으로 올리면 305 제거 가능 "
                        u"(gap={3:.1f}, 배치: {4})".format(
                            n, int(hl), nxt, nr[0],
                            u" + ".join(str(s) for s in sorted(nr[1], reverse=True))))
                else:
                    upgrade_msgs.append(
                        u"[{0}번 X축] 305 포함 — 상위 수평재로도 305 제거 불가".format(n))
            if yr and 305 in yr[1]:
                nxt, nr = find_upgrade_max_h(ys, hy)
                if nxt:
                    upgrade_msgs.append(
                        u"[{0}번 Y축] 최대수평재 {1:,}→{2:,} 으로 올리면 305 제거 가능 "
                        u"(gap={3:.1f}, 배치: {4})".format(
                            n, int(hy), nxt, nr[0],
                            u" + ".join(str(s) for s in sorted(nr[1], reverse=True))))
                else:
                    upgrade_msgs.append(
                        u"[{0}번 Y축] 305 포함 — 상위 수평재로도 305 제거 불가".format(n))

            rows.append((lbl_n,
                u"X",
                u"{0:,.0f}".format(ls),
                format_sp(xr[1]) if xr else u"계산실패",
                u"{0}".format(len(xr[1])+1 if xr else 0),
                u"{0:,.1f} / {0:,.1f}".format(xr[0] if xr else 0),
                sec_info))
            rows.append((u"",
                u"Y",
                u"{0:,.0f}".format(ys),
                format_sp(yr[1]) if yr else u"계산실패",
                u"{0}".format(len(yr[1])+1 if yr else 0),
                u"{0:,.1f} / {0:,.1f}".format(yr[0] if yr else 0),
                u""))

    # ── Treeview 창 ──
    win = tk.Toplevel(parent)
    win.title(u"\ub3d9\ubc14\ub9ac \ubc30\uce58 \ubbf8\ub9ac\ubcf4\uae30")
    win.resizable(True, True)
    win.config(bg=DK_BG)
    if parent:
        parent.grab_release()  # dialog grab 잠시 해제
    def on_close():
        win.destroy()
        if parent:
            try: parent.grab_set()  # dialog grab 복원
            except: pass
    win.protocol("WM_DELETE_WINDOW", on_close)

    cols = (u"단면", u"방향", u"총길이(mm)", u"수평재 구성", u"수직재수", u"양끝여유(mm)", u"단면정보")
    col_w = (60, 60, 90, 280, 65, 130, 560)

    frame = tk.Frame(win, bg=DK_BG)
    frame.pack(fill="both", expand=True, padx=8, pady=8)

    sb_y = tk.Scrollbar(frame, orient="vertical", bg=DK_BG3)
    sb_x = tk.Scrollbar(frame, orient="horizontal", bg=DK_BG3)
    sb_y.pack(side="right", fill="y")
    sb_x.pack(side="bottom", fill="x")

    tv = ttk.Treeview(frame, columns=cols, show="headings", style="Dark.Treeview",
                      yscrollcommand=sb_y.set, xscrollcommand=sb_x.set)
    sb_y.config(command=tv.yview)
    sb_x.config(command=tv.xview)
    tv.pack(fill="both", expand=True)

    for c, w in zip(cols, col_w):
        tv.heading(c, text=c)
        tv.column(c, width=w, minwidth=40, stretch=True)

    # 색상 태그
    tv.tag_configure("even",  background="#252526")
    tv.tag_configure("odd",   background=DK_BG2)
    tv.tag_configure("beam",  background="#3a3020")
    tv.tag_configure("stair", background="#2a2440")
    tv.tag_configure("err",   foreground="red")
    tv.tag_configure("warn3", background="#4a3800", foreground=DK_ORANGE)
    tv.tag_configure("warn305", background="#1a3a1a", foreground="#7ec87e")

    dan_idx = 0
    for r in rows:
        dan, dir_, len_, sp_str, cnt, gap, sec = r
        if dan:          # 단면 번호 있는 행
            dan_idx += 1
        tag = "even" if dan_idx % 2 == 0 else "odd"
        if dir_ in (u"X(보)",): tag = "beam"
        if dir_ in (u"X(데크)",): tag = "beam"
        if dir_ in (u"X(계단)",): tag = "stair"
        if u"3종혼용" in sp_str: tag = "warn3"
        if u"305포함" in sp_str and u"3종혼용" not in sp_str: tag = "warn305"
        if u"오류" in sp_str or u"실패" in sp_str: tag = "err"
        tv.insert("", "end", values=r, tags=(tag,))

    # 행 높이 스타일
    tv_style = ttk.Style(win)
    tv_style.theme_use("clam")
    tv_style.configure("Dark.Treeview",
        background=DK_BG2, foreground=DK_FG,
        fieldbackground=DK_BG2, rowheight=22,
        font=("\ub9d1\uc740 \uace0\ub515",9), borderwidth=0)
    tv_style.configure("Dark.Treeview.Heading",
        background=DK_HEAD, foreground=DK_ACCENT,
        font=("\ub9d1\uc740 \uace0\ub515",9,"bold"), relief="flat")
    tv_style.map("Dark.Treeview",
        background=[("selected", DK_SEL)],
        foreground=[("selected", "#ffffff")])

    dark_button(win, text=u"\ub2eb\uae30", command=on_close, width=12, color=DK_BG3).pack(pady=8)

    # ── 305 포함 권유 메시지 ──
    if upgrade_msgs:
        msg_frame = tk.Frame(win, bg="#1a2a1a", bd=1, relief="solid")
        msg_frame.pack(fill="x", padx=8, pady=(0, 6))
        tk.Label(msg_frame, text=u"  ⚠ 수평재 업그레이드 권유",
                 bg="#1a2a1a", fg="#7ec87e",
                 font=("\ub9d1\uc740 \uace0\ub515", 9, "bold"), anchor="w").pack(fill="x", padx=6, pady=(4,2))
        for msg in upgrade_msgs:
            tk.Label(msg_frame, text=u"  • " + msg,
                     bg="#1a2a1a", fg="#b0e0b0",
                     font=("\ub9d1\uc740 \uace0\ub515", 9), anchor="w", justify="left").pack(fill="x", padx=6, pady=1)
        tk.Label(msg_frame, text=u"", bg="#1a2a1a").pack(pady=2)  # 하단 여백

    # 창 크기: 컬럼 합계 + 여유
    total_w = sum(col_w) + 40
    win.geometry("{0}x{1}".format(min(total_w, 1400), 520))


# ============================================================
# 다크모드 색상 상수
# ============================================================
# ZWCAD 2018 다크 테마 (UI 1단계)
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

def dark_entry(parent, textvariable=None, width=10, state=tk.NORMAL):
    e = tk.Entry(parent, textvariable=textvariable, width=width,
                 bg=DK_BG3, fg=DK_FG, insertbackground=DK_FG,
                 relief=tk.FLAT, bd=1, highlightthickness=1,
                 highlightbackground=DK_BORDER, highlightcolor=DK_ACCENT,
                 disabledbackground="#252526", disabledforeground="#666666",
                 state=state)
    return e

def dark_label(parent, text="", width=None, font=None, fg=DK_FG, anchor="center"):
    kw = dict(bg=DK_BG2, fg=fg, text=text, anchor=anchor)
    if width: kw["width"] = width
    if font:  kw["font"]  = font
    return tk.Label(parent, **kw)

def dark_button(parent, text, command, width=12, color=DK_ACCENT, fg="#ffffff"):
    # ZWCAD 스타일: 차분한 회색 바탕 + 원래 색은 글자색으로 (흰 글자를 주면 그대로)
    _fg = color if (fg in ("#ffffff", "white") and color) else fg
    b = tk.Button(parent, text=text, command=command, width=width,
                  bg=CAD["btn"], fg=_fg, activebackground=CAD["hover"],
                  activeforeground=_fg, relief=tk.FLAT, bd=0,
                  highlightthickness=1, highlightbackground=CAD["toolbd"],
                  cursor="hand2", font=("\ub9d1\uc740 \uace0\ub515",9,"bold"),
                  padx=8, pady=3)
    b.bind("<Enter>", lambda e: b.config(bg=CAD["hover"]))
    b.bind("<Leave>", lambda e: b.config(bg=CAD["btn"]))
    return b

def dark_check(parent, variable, command=None):
    kw = dict(bg=DK_BG2, fg=DK_FG, activebackground=DK_BG2,
              selectcolor=DK_BG3, variable=variable, relief=tk.FLAT, bd=0)
    if command: kw["command"] = command
    return tk.Checkbutton(parent, **kw)

# ============================================================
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


CAD_CURSOR_ARM = 12        # 십자선 팔 길이 (px, 최대 15)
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
    """
    parent 안에 세로 스크롤 가능한 영역을 만들고 "내부 프레임"을 반환한다.
    이후 위젯을 이 내부 프레임에 배치하면 내용이 길어질 때 스크롤된다.
    캔버스 크기는 내용 크기에 맞추되 max_h / max_w 로 제한한다.
    """
    outer = tk.Frame(parent, bg=DK_BG2)
    outer.pack(fill="both", expand=True)

    cv = tk.Canvas(outer, bg=DK_BG2, highlightthickness=0)
    vsb = tk.Scrollbar(outer, orient="vertical", command=cv.yview, bg=DK_BG3)
    inner = tk.Frame(cv, bg=DK_BG2)
    cv.create_window((0, 0), window=inner, anchor="nw")
    cv._cad_inner = inner          # UI 3단계: 모형공간 캔버스 표시
    cv.configure(yscrollcommand=vsb.set)
    cv.pack(side="left", fill="both", expand=True)
    vsb.pack(side="right", fill="y")

    def _on_inner(event=None):
        try:
            cv.configure(scrollregion=cv.bbox("all"))
            cv.configure(width=min(inner.winfo_reqwidth(), max_w),
                         height=min(inner.winfo_reqheight(), max_h))
        except Exception:
            pass
    inner.bind("<Configure>", _on_inner)

    def _wheel(event):
        try:
            cv.yview_scroll(int(-1 * (event.delta / 120)), "units")
        except Exception:
            pass
    cv.bind("<Enter>", lambda e: cv.bind_all("<MouseWheel>", _wheel))
    cv.bind("<Leave>", lambda e: cv.unbind_all("<MouseWheel>"))

    return inner


# ── N번 단면만 재실행할 때 쓰는 '재실행 구역' ──────────────────────
# 본 도면은 (0, 0) 에서 오른쪽으로 쌓인다. 재실행본을 같은 자리에 그리면
# 옛 도형 위에 겹치는데, 엔티티에 레이어를 안 쓰고 있어서 옛것만 골라
# 지울 수가 없다. 그래서 아래쪽 빈 구역에 따로 그리고, 지우는 건 사용자가
# 직접 한다. 본 도면과 겹쳐 보이면 이 값만 더 키우면 된다.
RERUN_OY = -50000.0
_RERUN_CURSOR = [0.0]      # 재실행 구역에서 다음에 그릴 X


def run_all(inp, excel_path, total_qty, display_qty, parent=None, only=None):
    """
    입력값 하나로 엑셀 VBA 기입 + ZWCAD 도면 생성 + MGT 파일 생성을 수행한다.
    [적용]/[확인] 양쪽에서 공통으로 호출한다.
    성공 여부(bool) 반환. 도면은 지우지 않고 그대로 겹쳐 그린다.

    only : None 이면 지금까지와 완전히 동일(전 단면).
           1-based 단면 번호를 주면 그 단면만 도면/MGT 를 다시 만든다.
           엑셀(run_vba)은 전 단면을 한 번에 기입하는 구조라 only 여부와
           무관하게 그대로 돈다 — 선택 단면의 하중이 확실히 최신이 되고
           VBS 생성부를 건드리지 않아도 된다.
    """
    import traceback

    _only = None
    if only:
        try:
            _only = int(only)
        except Exception:
            _only = None
    if _only is not None and not (1 <= _only <= len(inp.get("dongbari") or [])):
        messagebox.showwarning(u"재실행 불가",
                               u"단면 {0} 번이 없습니다.".format(only), parent=parent)
        return False

    if not check_excel_ext(excel_path, parent=parent):
        print(u"[취소] 확장자 확인에서 중단")
        return False

    print(u"\n[Excel] VBA 실행 중...")
    ok = run_vba(excel_path, inp["site1"], inp["site2"], total_qty, display_qty,
                 inp["danmyun"], inp["region"], dongbari_data=inp["dongbari"])
    if not ok:
        messagebox.showerror(u"오류", u"VBA 실행 실패", parent=parent)
        return False

    print(u"\n[ZWCAD] 도면 생성 중...")
    try:
        zwcad = win32com.client.Dispatch("ZWCAD.Application")
        zwcad.Visible = True
        ms = zwcad.ActiveDocument.ModelSpace

        mgt_dir = os.path.join(os.getcwd(), "MGT")
        if not os.path.exists(mgt_dir):
            os.makedirs(mgt_dir)
        ox = 0.0; oy = 0.0; gap_between = 5000.0
        if _only:
            # 본 도면과 겹치지 않도록 아래쪽 재실행 구역에서 시작한다.
            ox = _RERUN_CURSOR[0]
            oy = RERUN_OY
        _x_begin = ox
        _drawn = 0

        for i, db in enumerate(inp["dongbari"]):
            if _only and (i + 1) != _only:
                continue
            print(u"  단면 {0}번 도면 생성...".format(i + 1))
            db["h"]  = inp["danmyun"][i]["cheungo"] or db["h"]
            db["st"] = inp["danmyun"][i]["slab"]    or db["st"]
            mgt_path = os.path.join(mgt_dir, u"danmyun_{0}.txt".format(i + 1))
            used_w = draw_dongbari(ms, ox, oy, db, mgt_path, dan_idx=i + 1)
            ox += used_w + gap_between
            _drawn += 1

        zwcad.ActiveDocument.Regen(1)

        if _only:
            _RERUN_CURSOR[0] = ox
            # 그린 자리로 줌 — 바로 보고 NG/OK 판단할 수 있게.
            try:
                _p1 = win32com.client.VARIANT(
                    pythoncom.VT_ARRAY | pythoncom.VT_R8,
                    [_x_begin - 3000.0, RERUN_OY - 25000.0, 0.0])
                _p2 = win32com.client.VARIANT(
                    pythoncom.VT_ARRAY | pythoncom.VT_R8,
                    [ox + 3000.0, RERUN_OY + 25000.0, 0.0])
                zwcad.ZoomWindow(_p1, _p2)
            except Exception as _ze:
                print(u"[줌 건너뜀] {0}".format(_ze))
            if _drawn:
                print(u"[재실행] 단면 {0}번 — 재실행 구역 X {1:.0f} ~ {2:.0f}, "
                      u"Y {3:.0f}".format(_only, _x_begin, ox, RERUN_OY))
                messagebox.showinfo(
                    u"재실행 완료",
                    u"{0}번 단면만 다시 실행했습니다.\n\n"
                    u"· 엑셀 기입 완료 (전 단면)\n"
                    u"· MGT : MGT\\danmyun_{0}.txt 갱신\n"
                    u"· 도면 : 재실행 구역 (X {1:.0f} / Y {2:.0f}) 에 새로 그림\n\n"
                    u"옛 도형은 직접 지워주세요.".format(
                        _only, _x_begin, RERUN_OY), parent=parent)
            else:
                messagebox.showwarning(
                    u"재실행 안 됨",
                    u"{0}번 단면을 찾지 못했습니다.".format(_only), parent=parent)
            return True

        messagebox.showinfo(u"완료",
                            u"Excel 기입 + 도면 생성 완료!\n단면 {0}개".format(display_qty),
                            parent=parent)
        return True

    except Exception as e:
        err = traceback.format_exc()
        print(u"[ZWCAD 오류]\n{0}".format(err))
        messagebox.showerror(u"오류", u"ZWCAD 오류:\n{0}".format(str(e)), parent=parent)
        return False


# ============================================================
# ============================================================
# 배치 검토 뷰어 (실행 전 검토용 HTML)
# ============================================================
# 도면 생성 함수(draw_dongbari)를 "녹화 모드"로 한 번 돌린다.
#   - ZWCAD 에 그리는 함수는 아무것도 안 하게 바꾸고
#   - 경고창은 띄우지 않고 내용만 모으고 (질문은 '예' 로 진행)
#   - MGT 는 임시 폴더에 쓰게 해서 실제 MGT 폴더를 안 건드린다
# 그렇게 나온 MGT 를 읽어 부재를 분류하고, HTML 한 장으로 보여준다.
# 실제 실행과 같은 함수를 그대로 타므로 검토 화면과 실제 결과가 어긋날 수 없다.
# 엑셀 / ZWCAD / MIDAS 는 전혀 건드리지 않는다.

REVIEW_TOL = 1.0          # 길이 비교 허용오차(mm)
REVIEW_P17 = 1725.0


class _ReviewMS(object):
    """녹화 중 ZWCAD ModelSpace 대신 넘기는 빈 객체. 무엇을 불러도 아무 일 없음."""
    def __getattr__(self, name):
        return _ReviewMS()

    def __call__(self, *a, **k):
        return _ReviewMS()


class _ReviewMB(object):
    """녹화 중 messagebox 대신. 내용만 모으고 질문에는 '예' 로 답한다."""
    def __init__(self):
        self.msgs = []

    def _rec(self, kind, a, k):
        title = a[0] if len(a) > 0 else k.get("title", u"")
        body = a[1] if len(a) > 1 else k.get("message", u"")
        self.msgs.append({"kind": kind, "title": u"{0}".format(title),
                          "text": u"{0}".format(body)})

    def showinfo(self, *a, **k):
        self._rec("info", a, k); return "ok"

    def showwarning(self, *a, **k):
        self._rec("warn", a, k); return "ok"

    def showerror(self, *a, **k):
        self._rec("error", a, k); return "ok"

    def askyesno(self, *a, **k):
        self._rec("ask", a, k); return True

    def askokcancel(self, *a, **k):
        self._rec("ask", a, k); return True

    def askyesnocancel(self, *a, **k):
        self._rec("ask", a, k); return True

    def askquestion(self, *a, **k):
        self._rec("ask", a, k); return "yes"

    def askretrycancel(self, *a, **k):
        self._rec("ask", a, k); return False


def review_mode_label(db):
    return section_case_label(db)


def review_record_section(db):
    """
    단면 하나를 녹화 모드로 돌린다.
    반환: {"mgt": MGT 텍스트 또는 None, "dims": [...], "msgs": [...],
           "log": 콘솔 출력, "width": 반환폭, "error": 예외 문자열}
    """
    import io
    import sys
    import tempfile
    import traceback as _tb

    g = globals()
    mb = _ReviewMB()
    dims = []
    saved = {}

    def _swap(name, fn):
        if name in g:
            saved[name] = g[name]
            g[name] = fn

    _orig_dims_plan = g.get("draw_dims_plan")

    def _rec_dims_plan(ms, ox, oy, gap, coords, spacings, direction, length,
                       ys, gap_off=None):
        try:
            sp = [float(s) for s in spacings]
            dims.append({"dir": direction, "gap": float(gap), "sp": sp,
                         "length": float(length),
                         "gap2": float(length) - float(gap) - sum(sp)})
        except Exception:
            _log_exc(u"_rec_dims_plan")
        return None

    _noop = lambda *a, **k: None
    _swap("insert_block", _noop)
    _swap("draw_line", _noop)
    _swap("draw_rect", _noop)
    _swap("add_dim", _noop)
    _swap("add_text", _noop)
    _swap("draw_wall_pline", _noop)
    _swap("draw_dims_plan", _rec_dims_plan if _orig_dims_plan else _noop)
    _swap("messagebox", mb)

    # 계단실+보의 'MGT 미생성 안내는 한 번만' 플래그를 녹화가 써버리지 않게 보존
    _notice = g.get("_SB_MGT_NOTICE")
    _notice_saved = list(_notice) if isinstance(_notice, list) else None

    tmpd = tempfile.mkdtemp(prefix="dongbari_review_")
    mgt_path = os.path.join(tmpd, "review.txt")
    out = {"mgt": None, "dims": dims, "msgs": mb.msgs, "log": u"",
           "width": None, "error": None}
    buf = io.StringIO()
    old_stdout = sys.stdout
    try:
        sys.stdout = buf
        # 하중(엑셀)은 읽지 않도록 dan_idx=None. 배치는 dan_idx 와 무관하다.
        # 안쪽 dict(프로파일 등)까지 복사해 실제 실행 입력을 건드리지 않는다.
        try:
            import copy as _copy
            _db = _copy.deepcopy(db)
        except Exception:
            _db = dict(db)
        out["width"] = draw_dongbari(_ReviewMS(), 0.0, 0.0, _db, mgt_path,
                                     dan_idx=None)
    except Exception as e:
        out["error"] = u"{0}: {1}\n{2}".format(type(e).__name__, e,
                                              _tb.format_exc()[-1500:])
    finally:
        sys.stdout = old_stdout
        for k, v in saved.items():
            g[k] = v
        if _notice_saved is not None and isinstance(g.get("_SB_MGT_NOTICE"), list):
            g["_SB_MGT_NOTICE"][:] = _notice_saved
    out["log"] = buf.getvalue()[-20000:]
    try:
        if os.path.exists(mgt_path):
            with open(mgt_path, "r", encoding="utf-8", errors="replace") as f:
                out["mgt"] = f.read()
    except Exception as e:
        out["error"] = (out["error"] or u"") + u"\nMGT 읽기 실패: {0}".format(e)
    try:
        shutil.rmtree(tmpd, ignore_errors=True)
    except Exception:
        pass
    return out


def review_parse_mgt(text):
    """MGT 텍스트 -> 절점(mm) / 부재 / 구속."""
    nodes = {}; elems = []; const = {}
    sec = None
    for ln in (text or u"").split("\n"):
        s = ln.strip()
        if not s:
            continue
        if s.startswith("*"):
            sec = s.split(",")[0].split(";")[0].strip().upper()
            continue
        if s.startswith(";"):
            continue
        t = [x.strip() for x in s.split(",")]
        try:
            if sec == "*NODE" and len(t) >= 4:
                nodes[int(t[0])] = (round(float(t[1]) * 1000.0, 1),
                                    round(float(t[2]) * 1000.0, 1),
                                    round(float(t[3]) * 1000.0, 1))
            elif sec == "*ELEMENT" and len(t) >= 6:
                elems.append((int(t[0]), int(t[3]), int(t[4]), int(t[5])))
            elif sec == "*CONSTRAINT" and len(t) >= 2:
                lst, code = t[0], t[1]
                if "to" in lst:
                    a, b = lst.split("to")
                    for n in range(int(a), int(b) + 1):
                        const[n] = code
                else:
                    for n in lst.split():
                        const[int(n)] = code
        except Exception:
            continue
    return nodes, elems, const


def _review_known_parts():
    try:
        parts = [float(p) for p in UPPER_PARTS]
    except Exception:
        parts = [1507.0, 1291.0, 1079.0, 863.0, 648.0, 432.0, 216.0]
    return parts


def _review_is_part(L, parts):
    for p in parts:
        if abs(L - p) <= REVIEW_TOL:
            return p
    return None


def _review_split_chain(pieces, parts):
    """
    수직재(iPRO 1) 토막 길이 목록을 [하부재?] + P17*n + [상부재?] 로 나눈다.
    MGT 에서 수평재 절점 때문에 한 부재가 둘로 쪼개질 수 있어서
    (예: 보 옆 슬래브 기둥의 P17 = 1291 + 434) 다시 묶어준다.
    반환: (lower, n_p17, upper, groups) 또는 None.
      groups = [(kind, length, i0, i1)]  pieces[i0:i1] 가 한 부재
    """
    n = len(pieces)
    best = None
    for i in range(0, n + 1):
        low = sum(pieces[0:i])
        if i > 0 and _review_is_part(low, parts) is None and \
                abs(low - REVIEW_P17) > REVIEW_TOL:
            continue
        for j in range(n, i - 1, -1):
            up = sum(pieces[j:n])
            if j < n and _review_is_part(up, parts) is None and \
                    abs(up - REVIEW_P17) > REVIEW_TOL:
                continue
            groups = []
            ok = True
            if i > 0:
                if abs(low - REVIEW_P17) <= REVIEW_TOL:
                    groups.append(("p17", REVIEW_P17, 0, i))
                else:
                    groups.append(("lower", low, 0, i))
            acc = 0.0; st = i
            for k in range(i, j):
                acc += pieces[k]
                if abs(acc - REVIEW_P17) <= REVIEW_TOL:
                    groups.append(("p17", REVIEW_P17, st, k + 1))
                    acc = 0.0; st = k + 1
                elif acc > REVIEW_P17 + REVIEW_TOL:
                    ok = False; break
            if not ok or acc > REVIEW_TOL:
                continue
            if j < n:
                if abs(up - REVIEW_P17) <= REVIEW_TOL:
                    groups.append(("p17", REVIEW_P17, j, n))
                else:
                    groups.append(("upper", up, j, n))
            n17 = sum(1 for gk in groups if gk[0] == "p17")
            score = (n17, -len(groups))
            if best is None or score > best[0]:
                best = (score, groups)
    if best is None:
        return None
    groups = best[1]
    lower = sum(gk[1] for gk in groups if gk[0] == "lower")
    upper = sum(gk[1] for gk in groups if gk[0] == "upper")
    n17 = sum(1 for gk in groups if gk[0] == "p17")
    return lower, n17, upper, groups


def review_classify(nodes, elems, const, head_max=400.0):
    """
    부재 분류 + 기둥 구성 + 미지지 길이.
    반환: (members, columns)
      members : [{"id","cls","len","a":[x,y,z],"b":[x,y,z],"col"}]
      columns : [{"x","y","z0","z1","jack","lower","n17","upper","head",
                  "height","unbraced","comp","ok","issues"}]
    """
    parts = _review_known_parts()
    spacing = [305.0, 609.0, 914.0, 1219.0]
    try:
        spacing = [float(s) for s in SPACING]
    except Exception:
        _log_exc(u"review_classify")

    attach = {}
    for eid, ipro, n1, n2 in elems:
        if ipro in (2, 3, 4, 5):
            attach.setdefault(n1, set()).add(ipro)
            attach.setdefault(n2, set()).add(ipro)

    members = []
    vert = {}
    for eid, ipro, n1, n2 in elems:
        a = nodes.get(n1); b = nodes.get(n2)
        if a is None or b is None:
            continue
        dx = b[0] - a[0]; dy = b[1] - a[1]; dz = b[2] - a[2]
        L = (dx * dx + dy * dy + dz * dz) ** 0.5
        is_vert = abs(dx) < 0.5 and abs(dy) < 0.5 and abs(dz) > 0.5
        is_hor = abs(dz) < 0.5
        m_ = {"id": eid, "len": round(L, 1), "a": list(a), "b": list(b),
              "ipro": ipro, "cls": "etc", "col": None}
        if ipro in (1, 6) and is_vert:
            key = (round(a[0], 1), round(a[1], 1))
            vert.setdefault(key, []).append((min(a[2], b[2]), max(a[2], b[2]),
                                             ipro, m_,
                                             n1 if a[2] < b[2] else n2,
                                             n2 if a[2] < b[2] else n1))
        elif ipro == 2:
            if is_hor:
                hit = None
                for s in spacing:
                    if abs(L - s) <= REVIEW_TOL:
                        hit = s; break
                m_["cls"] = "h{0}".format(int(hit)) if hit else "hx"
            else:
                m_["cls"] = "hx"
        elif ipro == 3:
            m_["cls"] = "brace"
        elif ipro == 4:
            if const.get(n2) == "110000" or const.get(n1) == "110000":
                m_["cls"] = "wall"
            else:
                m_["cls"] = "tie"
        elif ipro == 5:
            m_["cls"] = "wallsup"
        members.append(m_)

    columns = []
    for key in sorted(vert.keys(), key=lambda k: (k[1], k[0])):
        ci = len(columns)
        segs = sorted(vert[key], key=lambda s: s[0])
        z0 = segs[0][0]; z1 = segs[-1][1]
        jack = 0.0; head = None
        mids = []
        for zlo, zhi, ipro, m_, nlo, nhi in segs:
            L = zhi - zlo
            if ipro == 6:
                if const.get(nlo, "").startswith("111") or zlo <= z0 + 0.5:
                    m_["cls"] = "jack"; jack += L
                else:
                    m_["cls"] = "head"; head = (head or 0.0) + L
            else:
                mids.append((L, m_))
        issues = []
        lower = 0.0; n17 = 0; upper = 0.0
        if mids:
            sp = _review_split_chain([p[0] for p in mids], parts)
            if sp is None:
                for L, m_ in mids:
                    m_["cls"] = "vx"
                issues.append(u"수직재 구성을 해석하지 못함 ({0})".format(
                    u"+".join(u"{0:.0f}".format(p[0]) for p in mids)))
            else:
                lower, n17, upper, groups = sp
                for kind, glen, i0, i1 in groups:
                    for L, m_ in mids[i0:i1]:
                        m_["cls"] = {"p17": "p17", "lower": "lower",
                                     "upper": "upper"}[kind]
                        if i1 - i0 > 1:
                            # 쪼개진 토막: 원래 부재 길이와 묶음 번호를 붙인다
                            m_["part"] = round(glen, 1)
                            m_["grp"] = "{0}-{1}".format(ci, i0)
        # 미지지 길이: 수평/가새/연결재가 붙은 절점 사이 최대 거리
        pts = []
        for zlo, zhi, ipro, m_, nlo, nhi in segs:
            pts.append((zlo, nlo)); pts.append((zhi, nhi))
        pts = sorted(set(pts))
        braced = [z for z, n in pts
                  if n in attach or const.get(n, "").startswith("111")]
        unb = 0.0
        if braced:
            top_v = max(z for z, n in pts)
            # 유헤드 구간은 받침철물이라 미지지 대상에서 뺀다
            if head:
                top_v = top_v - head
            cand = sorted(set([z for z in braced if z <= top_v + 0.5] + [top_v]))
            for i in range(len(cand) - 1):
                unb = max(unb, cand[i + 1] - cand[i])
        if jack and not (190.0 - REVIEW_TOL <= jack <= 400.0 + REVIEW_TOL):
            issues.append(u"잭 {0:.0f} (190~400 벗어남)".format(jack))
        if head is not None and not (280.0 - REVIEW_TOL <= head <= head_max + REVIEW_TOL):
            issues.append(u"유헤드 {0:.0f} (280~{1:.0f} 벗어남)".format(head, head_max))
        elif head is not None and head > 400.0 + REVIEW_TOL:
            # 상부경사는 450 까지 허용하지만 프로그램도 확인을 묻는 구간이다
            issues.append(u"유헤드 {0:.0f} (400 초과 - 상부경사 허용 450 이내)".format(head))
        if unb > REVIEW_P17 + REVIEW_TOL:
            issues.append(u"미지지 길이 {0:.0f} (1725 초과)".format(unb))
        comp = [u"잭 {0:.0f}".format(jack)]
        if lower:
            comp.append(u"하부재 {0:.0f}".format(lower))
        if n17:
            comp.append(u"P17×{0}".format(n17))
        if upper:
            comp.append(u"상부재 {0:.0f}".format(upper))
        comp.append(u"유헤드 {0:.0f}".format(head) if head is not None
                    else u"유헤드 없음")
        col = {"x": key[0], "y": key[1], "z0": round(z0, 1), "z1": round(z1, 1),
               "jack": round(jack, 1), "lower": round(lower, 1), "n17": n17,
               "upper": round(upper, 1),
               "head": (round(head, 1) if head is not None else None),
               "height": round(z1 - z0, 1), "unbraced": round(unb, 1),
               "comp": u" + ".join(comp), "issues": issues,
               "ok": not issues}
        for zlo, zhi, ipro, m_, nlo, nhi in segs:
            m_["col"] = ci
        columns.append(col)
    return members, columns


def _review_bom(members):
    """부재 수량 집계. 쪼개진 토막(같은 grp)은 원래 부재 하나로 센다."""
    out = {}
    seen = set()
    for m_ in members:
        g_ = m_.get("grp")
        if g_:
            if g_ in seen:
                continue
            seen.add(g_)
            L = m_["part"]
        else:
            L = m_["len"]
        k2 = (m_["cls"], int(round(L)))
        out[k2] = out.get(k2, 0) + 1
    rows = []
    for (cls, L), n in sorted(out.items(), key=lambda t: (t[0][0], -t[0][1])):
        rows.append({"cls": cls, "len": L, "n": n})
    return rows


def _review_extent(columns, dims):
    """평면 경계와 끝단 거리. 녹화한 평면 치수(draw_dims_plan)로 맞춘다."""
    if not columns:
        return None
    xs = sorted(set(c["x"] for c in columns))
    ys = sorted(set(c["y"] for c in columns))
    ext = {"x0": xs[0], "x1": xs[-1], "y0": ys[0], "y1": ys[-1],
           "dx": None, "dy": None, "mismatch": []}
    dx = [d for d in dims if d["dir"] == "x"]
    dy = [d for d in dims if d["dir"] != "x"]
    if dx:
        d = dx[0]
        bx0 = xs[0] - d["gap"]
        ext["dx"] = {"gap1": round(d["gap"], 1), "gap2": round(d["gap2"], 1),
                     "length": d["length"], "sp": d["sp"],
                     "b0": round(bx0, 1), "b1": round(bx0 + d["length"], 1)}
        if abs((xs[-1] + d["gap2"]) - (bx0 + d["length"])) > 2.0:
            ext["mismatch"].append(u"X 치수와 모델 끝 기둥 위치가 다름")
    if dy:
        d = dy[0]
        by0 = ys[0] - d["gap"]
        ext["dy"] = {"gap1": round(d["gap"], 1), "gap2": round(d["gap2"], 1),
                     "length": d["length"], "sp": d["sp"],
                     "b0": round(by0, 1), "b1": round(by0 + d["length"], 1)}
        if abs((ys[-1] + d["gap2"]) - (by0 + d["length"])) > 2.0:
            ext["mismatch"].append(u"Y 치수와 모델 끝 기둥 위치가 다름")
    return ext


def _review_stair_beam_fallback(db):
    """계단실+보는 아직 MGT 가 없어서 배치 계산 결과로 수직재만 만든다."""
    try:
        L = stair_beam_layout(db.get("sb_data") or {})
    except Exception as e:
        return None, None, u"배치 계산 실패: {0}".format(e)
    if not L.get("ok"):
        return None, None, L.get("msg", u"")
    _l, _r, split = split_cc_groups(L["bb_coords"], L["bb_spacings"])
    cc_left = (str((db.get("sb_data") or {}).get("cc_left") or "AA")).upper()
    det = dict((k, (j, u, n)) for k, j, u, n in L["detail"])
    members = []; columns = []
    for c in L["aa_coords"]:
        isb = -L["beam_half"] - 1e-6 <= c <= L["beam_half"] + 1e-6
        sec = L["sec_beam"] if isb else L["sec_slab"]
        for y in L["bb_coords"]:
            left_side = (y < split) if split is not None else True
            tag = ("AA" if left_side else "BB") if cc_left == "AA" else \
                  ("BB" if left_side else "AA")
            fl = (L["fl_aa"] if tag == "AA" else L["fl_bb"])[float(c)]
            j, u, n = det.get((tag, float(c)), (sec["jack"], 0, sec["n_p17"]))
            x = c + L["x_off"]
            z = fl
            ci = len(columns)
            parts = [("jack", j)]
            if u:
                parts.append(("lower", u))
            parts += [("p17", 1725.0)] * int(n)
            if sec["upper"]:
                parts.append(("upper", sec["upper"]))
            parts.append(("head", sec["top"]))
            for kind, ln_ in parts:
                members.append({"id": 0, "cls": kind, "len": round(ln_, 1),
                                "a": [x, y, z], "b": [x, y, z + ln_],
                                "ipro": 0, "col": ci})
                z += ln_
            comp = [u"잭 {0:.0f}".format(j)]
            if u:
                comp.append(u"하부재 {0:.0f}".format(u))
            comp.append(u"P17×{0}".format(int(n)))
            if sec["upper"]:
                comp.append(u"상부재 {0:.0f}".format(sec["upper"]))
            comp.append(u"유헤드 {0:.0f}".format(sec["top"]))
            columns.append({"x": x, "y": y, "z0": fl, "z1": z, "jack": j,
                            "lower": u, "n17": int(n), "upper": sec["upper"],
                            "head": sec["top"], "height": z - fl,
                            "unbraced": 0.0, "comp": u" + ".join(comp),
                            "issues": [], "ok": True})
    return members, columns, None


def review_build_section(db, idx):
    """단면 하나의 검토 데이터."""
    rec = review_record_section(db)
    # 녹화는 dan_idx 없이 돌려 메시지에 '?번' 으로 찍힌다 -> 실제 번호로
    for _m in rec["msgs"]:
        _m["title"] = _m["title"].replace(u"?\ubc88", u"{0}\ubc88".format(idx))
        _m["text"] = _m["text"].replace(u"?\ubc88", u"{0}\ubc88".format(idx))
    sec = {"idx": idx, "mode": review_mode_label(db),
           "h": db.get("h"), "st": db.get("st"),
           "ls": db.get("ls"), "ys": db.get("ys"),
           "has_beam": bool(db.get("has_beam")),
           "msgs": rec["msgs"], "log": rec["log"], "error": rec["error"],
           "members": [], "columns": [], "bom": [], "extent": None,
           "note": None, "wall": None}
    try:
        wt = wall_tie_conf(db)
        if wt:
            sec["wall"] = {"faces": [f for f in WALL_TIE_FACES if wt["faces"].get(f)],
                           "dist": wt["dist"], "z_multi": wt["z_multi"]}
    except Exception:
        _log_exc(u"review_build_section")
    members = columns = None
    if rec["mgt"]:
        nodes, elems, const = review_parse_mgt(rec["mgt"])
        if elems:
            members, columns = review_classify(
                nodes, elems, const,
                head_max=(450.0 if db.get("upslope_mode") else 400.0))
            sec["n_nodes"] = len(nodes); sec["n_elems"] = len(elems)
    if members is None and db.get("sb_mode"):
        members, columns, why = _review_stair_beam_fallback(db)
        sec["note"] = (u"계단실+보는 MGT 가 아직 없어 수직재 구성만 표시합니다. "
                       u"수평재·가새는 실제 도면을 확인하세요.")
        if why:
            sec["error"] = (sec["error"] or u"") + u"\n" + why
    if members is None:
        members, columns = [], []
        if not sec["error"]:
            sec["error"] = u"MGT 가 만들어지지 않았습니다 (입력 확인 필요)."
    sec["members"] = members
    sec["columns"] = columns
    sec["bom"] = _review_bom(members)
    sec["extent"] = _review_extent(columns, rec["dims"])
    issues = []
    for c in columns:
        for s in c["issues"]:
            issues.append(s)
    if sec["extent"]:
        issues += sec["extent"]["mismatch"]
    sec["n_issue_cols"] = sum(1 for c in columns if c["issues"])
    sec["n_warn_msgs"] = sum(1 for m_ in rec["msgs"] if m_["kind"] in
                             ("warn", "error", "ask"))
    if sec["error"]:
        sec["status"] = "bad"
    elif sec["n_issue_cols"] or sec["n_warn_msgs"] or \
            (sec["extent"] and sec["extent"]["mismatch"]):
        sec["status"] = "warn"
    else:
        sec["status"] = "ok"
    if columns:
        hs = [c["height"] for c in columns]
        sec["hmin"] = min(hs); sec["hmax"] = max(hs)
    return sec


def review_build(inp, only=None):
    """collect() 결과 -> 검토 데이터 전체."""
    out = {"site1": inp.get("site1", u""), "site2": inp.get("site2", u""),
           "region": inp.get("region", u""),
           "made": datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
           "sections": []}
    for i, db in enumerate(inp.get("dongbari") or []):
        if only and (i + 1) != int(only):
            continue
        d = dict(db)
        try:
            d["h"] = inp["danmyun"][i]["cheungo"] or d.get("h")
            d["st"] = inp["danmyun"][i]["slab"] or d.get("st")
        except Exception:
            _log_exc(u"review_build")
        out["sections"].append(review_build_section(d, i + 1))
    return out


def review_write_html(data, path):
    """검토 데이터 -> HTML 한 장. 브라우저만 있으면 열린다(인터넷 불필요)."""
    js = json.dumps(data, ensure_ascii=False, separators=(",", ":"))
    js = js.replace("</", "<\\/")
    html = REVIEW_HTML.replace("/*__REVIEW_DATA__*/null", js, 1)
    d = os.path.dirname(path)
    if d and not os.path.isdir(d):
        os.makedirs(d)
    with open(path, "w", encoding="utf-8") as f:
        f.write(html)
    return path


def _review_launch(path):
    """크롬 -> 엣지 -> 기본 프로그램 순으로 연다 (IE 로 열리는 것을 피한다)."""
    roots = [os.environ.get(k) for k in ("PROGRAMFILES", "PROGRAMFILES(X86)",
                                         "LOCALAPPDATA")]
    roots = [r for r in roots if r]
    cands = ([os.path.join(r, "Google", "Chrome", "Application", "chrome.exe")
              for r in roots] +
             [os.path.join(r, "Microsoft", "Edge", "Application", "msedge.exe")
              for r in roots])
    for exe in cands:
        if os.path.isfile(exe):
            try:
                subprocess.Popen([exe, path])
                return exe
            except Exception:
                pass
    try:
        os.startfile(path)
        return u"기본 프로그램"
    except Exception:
        pass
    import webbrowser
    webbrowser.open("file:///" + path.replace("\\", "/"))
    return u"webbrowser"


def review_out_dir():
    try:
        base = os.path.dirname(os.path.abspath(__file__))
    except Exception:
        base = os.getcwd()
    return os.path.join(base, u"배치검토")


def review_open(inp, only=None, parent=None):
    """
    [배치 검토] 버튼. 검토 HTML 을 만들어 브라우저로 연다.
    엑셀 / ZWCAD / MIDAS 는 건드리지 않는다.
    """
    import traceback as _tb
    try:
        data = review_build(inp, only=only)
        ts = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
        name = u"배치검토_{0}{1}.html".format(
            (u"단면{0}_".format(only) if only else u""), ts)
        path = os.path.join(review_out_dir(), name)
        review_write_html(data, path)
        how = _review_launch(path)
        n_warn = sum(1 for s in data["sections"] if s["status"] != "ok")
        print(u"[배치검토] {0} ({1}) - 단면 {2}개, 확인 필요 {3}개".format(
            path, how, len(data["sections"]), n_warn))
        return path
    except Exception as e:
        messagebox.showerror(u"배치 검토 실패",
                             u"{0}: {1}\n\n{2}".format(type(e).__name__, e,
                                                       _tb.format_exc()[-1200:]),
                             parent=parent)
        return None


REVIEW_HTML = r'''<!doctype html>
<html lang="ko">
<head>
<meta charset="utf-8">
<meta http-equiv="X-UA-Compatible" content="IE=edge">
<title>동바리 배치 검토</title>
<style>
/* ZWCAD 2018 다크 테마 (UI 2단계) */
:root{--frame:#2b2d31;--menu:#33363b;--tool:#3a3d43;--toolbd:#4a4e55;--panel:#3b3e44;--line:#50545b;
  --text:#e6e6e6;--sub:#a9adb3;--dim:#7d828a;--field:#2c2f34;--hover:#4b5058;--sel:#3d6ea8;
  --canvas:#1f2125;--tab:#33363b;--tabon:#4a4e55;--cmd:#2a2c30;--status:#30333a;
  --ok:#3fb950;--warn:#d29922;--bad:#f85149;--accent:#5aa9ff}
html,body{margin:0;padding:0;height:100%;overflow:hidden;background:var(--frame);color:var(--text);
  font-family:"Malgun Gothic","맑은 고딕","Apple SD Gothic Neo","Noto Sans CJK KR",sans-serif;font-size:12px}
*{box-sizing:border-box}
#top{height:28px;display:flex;align-items:center;padding:0 10px;background:var(--menu);border-bottom:1px solid #1a1c1f}
#top .logo{width:16px;height:16px;margin-right:8px;border-radius:2px;background:linear-gradient(135deg,#3d8ee6,#36c5f0)}
#top .ttl{font-size:12px;font-weight:bold;margin-right:16px;white-space:nowrap}
#top .site{color:var(--sub);margin-right:18px;white-space:nowrap;overflow:hidden;text-overflow:ellipsis}
#top .made{color:var(--dim);margin-left:auto;white-space:nowrap;font-size:11px}
#wrap{position:absolute;top:28px;left:0;right:0;bottom:22px;display:flex}
#left{width:200px;flex:none;overflow-y:auto;background:var(--panel);border-right:1px solid #1a1c1f}
#left::before,#right::before{display:block;padding:8px 10px 6px;font-size:14px;color:var(--text);
  border-bottom:1px solid #c8ccd2;margin:0 8px 4px}
#left::before{content:"단면"}
#right::before{content:"특성";margin:0 0 8px}
#mid{flex:1;display:flex;flex-direction:column;min-width:0}
#right{width:370px;flex:none;overflow-y:auto;background:var(--panel);border-left:1px solid #1a1c1f;padding:0 10px 10px}
.card{padding:7px 10px 7px 12px;margin:0 8px;border-bottom:1px solid var(--line);cursor:pointer;
  border-left:3px solid transparent;border-radius:0}
.card:hover{background:var(--hover)}
.card.on{background:var(--sel)}
.card .n{font-weight:bold;font-size:12px}
.card .m{color:var(--sub);margin-top:2px}
.card .h{color:var(--dim);margin-top:2px;font-size:11px}
.st-ok{border-left-color:var(--ok)}.st-warn{border-left-color:var(--warn)}.st-bad{border-left-color:var(--bad)}
.badge{display:inline-block;padding:0 6px;border-radius:2px;font-size:10px;margin-left:6px;color:#111;font-weight:normal}
.b-ok{background:var(--ok)}.b-warn{background:var(--warn)}.b-bad{background:var(--bad);color:#fff}
/* 아래쪽 모형/배치 탭처럼 */
#tabs{display:flex;background:var(--frame);border-top:1px solid #1a1c1f;flex:none;padding:0 4px}
#tabs::before{content:"◂◂ ◂ ▸ ▸▸";color:var(--dim);font-size:10px;padding:5px 8px 0 2px;letter-spacing:1px}
#tabs .tab{padding:3px 12px;cursor:pointer;color:var(--text);user-select:none;margin-right:1px}
#tabs .tab:hover{background:var(--hover)}
#tabs .tab.on{background:var(--tabon);color:#fff;font-weight:bold}
/* 툴바 */
#bar{display:flex;align-items:center;flex-wrap:wrap;padding:3px 8px;background:var(--tool);border-bottom:1px solid var(--toolbd);flex:none;min-height:32px}
#bar::before{content:"";width:4px;height:18px;margin-right:8px;
  background:repeating-linear-gradient(to bottom,#6a6f77 0 1px,transparent 1px 3px)}
#bar .grp{display:flex;align-items:center;margin-right:12px;padding-right:12px;border-right:1px solid var(--toolbd)}
#bar label{margin-right:6px;color:var(--sub);white-space:nowrap}
#bar select,#bar button{background:var(--field);color:var(--text);border:1px solid var(--toolbd);padding:2px 8px;font:inherit;cursor:pointer;border-radius:0}
#bar button:hover,#bar select:hover{background:var(--hover)}
#bar input[type=checkbox]{vertical-align:middle;accent-color:#3d8ee6}
#legend{display:flex;flex-wrap:wrap;padding:3px 10px;background:var(--tool);border-bottom:1px solid #1a1c1f;flex:none}
#legend .lg{display:flex;align-items:center;margin:2px 12px 2px 0;cursor:pointer;user-select:none;white-space:nowrap;color:var(--sub)}
#legend .lg.off{opacity:.35}
#legend .sw{width:16px;height:3px;margin-right:5px;border-radius:0}
#legend .cnt{color:var(--dim);margin-left:3px;font-size:10px}
#view{flex:1;position:relative;overflow:hidden;background:var(--canvas)}
#cv{position:absolute;left:0;top:0;cursor:crosshair}
#tip{position:absolute;pointer-events:none;background:rgba(43,45,49,.97);border:1px solid var(--toolbd);padding:6px 8px;
  font-size:12px;line-height:1.5;display:none;white-space:nowrap;z-index:5;max-width:420px}
#msg{position:absolute;left:0;right:0;top:40%;text-align:center;color:var(--sub);font-size:14px;display:none;padding:0 30px}
#hint{position:absolute;right:10px;top:8px;color:var(--dim);font-size:11px;pointer-events:none;background:rgba(31,33,37,.85);padding:2px 6px}
/* 명령창 */
#cmd{flex:none;background:var(--cmd);border-top:1px solid #1a1c1f;height:92px;display:flex;flex-direction:column}
#cmdlog{flex:1;overflow-y:auto;padding:4px 8px;color:#cfd3d8;line-height:1.55;white-space:pre-wrap}
#cmd .pr{padding:2px 8px 4px;color:var(--text)}
#cmd .pr span{color:var(--dim)}
/* 상태바 */
#status{position:absolute;left:0;right:0;bottom:0;height:22px;background:var(--status);display:flex;align-items:center;
  padding:0 10px;color:var(--sub);font-size:11px;border-top:1px solid #1a1c1f}
#status .chip{display:flex;align-items:center;margin-left:14px;color:var(--text)}
#status .chip i{width:8px;height:8px;border-radius:50%;display:inline-block;margin-right:4px}
#status .sp{margin-left:auto}
/* 오른쪽 특성 */
h3{font-size:12px;margin:14px 0 2px;color:var(--text);border-bottom:1px solid #c8ccd2;padding-bottom:3px;font-weight:bold}
h3:first-child{margin-top:2px}
table{border-collapse:collapse;width:100%}
td,th{padding:5px 4px;border-bottom:1px solid var(--line);text-align:left;vertical-align:top}
th{color:var(--dim);font-weight:normal}
td.r,th.r{text-align:right}
.kv td:first-child{color:var(--text);width:110px}
.kv td{color:var(--sub)}
.row{cursor:pointer}.row:hover{background:var(--hover)}
.row.on{background:var(--sel)}
.warn{color:#e8b84a}.bad{color:#ff6b6b}.ok{color:#5fd068}.mut{color:var(--dim)}
.msg{border:1px solid #5a4a22;background:#3a3424;padding:6px 8px;margin:5px 0;border-radius:0}
.msg.k-error{border-color:#6b2b2b;background:#3a2626}
.msg.k-info{border-color:#2c4a68;background:#26303b}
.msg .t{font-weight:bold;margin-bottom:3px}
.msg pre{margin:0;white-space:pre-wrap;font:inherit;color:#d6d9dd;max-height:170px;overflow:auto}
.dot{display:inline-block;width:9px;height:9px;border-radius:1px;margin-right:5px;vertical-align:middle}
details summary{cursor:pointer;color:var(--sub);margin:8px 0}
pre.log{white-space:pre-wrap;font-family:Consolas,monospace;font-size:11px;color:#b8bcc2;max-height:260px;overflow:auto;
  background:var(--cmd);padding:6px;border:1px solid var(--line)}
.note{background:#26303b;border:1px solid #2c4a68;padding:6px 8px;border-radius:0;margin:6px 0;color:#cfe3f7}
.chain{color:var(--sub);font-size:12px}
::-webkit-scrollbar{width:12px;height:12px}::-webkit-scrollbar-track{background:var(--frame)}
::-webkit-scrollbar-thumb{background:#555a62;border:3px solid var(--frame)}
</style>
</head>
<body>
<div id="top">
  <div class="logo"></div>
  <div class="ttl">동바리 배치 검토</div>
  <div class="site" id="site"></div>
  <div class="made" id="made"></div>
</div>
<div id="wrap">
  <div id="left"></div>
  <div id="mid">
    <div id="bar"></div>
    <div id="legend"></div>
    <div id="view">
      <canvas id="cv"></canvas>
      <div id="tip"></div>
      <div id="msg"></div>
      <div id="hint"></div>
    </div>
    <div id="tabs">
      <div class="tab" data-v="plan">평면</div>
      <div class="tab" data-v="aa">A-A 단면 (X)</div>
      <div class="tab" data-v="bb">B-B 단면 (Y)</div>
      <div class="tab" data-v="3d">3D</div>
    </div>
    <div id="cmd">
      <div id="cmdlog"></div>
      <div class="pr">명령: <span>단면을 고르면 여기에 요약이 나옵니다 · 화면 끌기/휠/F 맞춤</span></div>
    </div>
  </div>
  <div id="right"></div>
</div>
<div id="status"></div>
<script type="application/json" id="data">/*__REVIEW_DATA__*/null</script>
<script>
(function(){
"use strict";
var DATA = JSON.parse(document.getElementById("data").textContent || "null") || {sections:[]};

var CLS = {
  jack:   {n:"잭",           c:"#9aa0a6", w:3,   v:1, s:"잭"},
  lower:  {n:"하부재",        c:"#f5c542", w:3,   v:1, s:"하부"},
  p17:    {n:"P17 (1725)",    c:"#ff4d4d", w:3,   v:1, s:"P17"},
  upper:  {n:"상부재",        c:"#ff9f43", w:3,   v:1, s:"상부"},
  head:   {n:"유헤드",        c:"#2ed3c6", w:3,   v:1, s:"유헤드"},
  vx:     {n:"수직재(미해석)", c:"#ffffff", w:3,   v:1, s:"?"},
  h305:   {n:"수평재 305",    c:"#a5d8ff", w:2,   v:0, s:"305"},
  h609:   {n:"수평재 609",    c:"#66b2ff", w:2,   v:0, s:"609"},
  h914:   {n:"수평재 914",    c:"#3b82f6", w:2,   v:0, s:"914"},
  h1219:  {n:"수평재 1219",   c:"#8b8cff", w:2,   v:0, s:"1219"},
  hx:     {n:"연결재(기타 길이)", c:"#63e6be", w:2, v:0, s:"연결"},
  brace:  {n:"가새",          c:"#c084fc", w:1.5, v:0, s:"가새"},
  wall:   {n:"벽연결재",      c:"#ff2d78", w:4,   v:0, s:"벽연결"},
  tie:    {n:"수평연결재",    c:"#ffd8a8", w:2,   v:0, s:"연결"},
  wallsup:{n:"벽지지재",      c:"#f783ac", w:2,   v:0, s:"벽지지"},
  etc:    {n:"기타",          c:"#868e96", w:1.5, v:0, s:"기타"}
};
var ORDER = ["jack","lower","p17","upper","head","vx","h305","h609","h914","h1219","hx","brace","wall","tie","wallsup","etc"];
var STATUS = {ok:"정상", warn:"확인 필요", bad:"오류"};
var FACE = {L:"좌측면(X-)", R:"우측면(X+)", F:"정면(Y-)", B:"배면(Y+)"};

var S = {sec:0, view:"plan", hidden:{}, selCol:-1, mark:{}, labels:true,
         rowY:null, colX:null, level:"all",
         cam:{}, rot:{yaw:-0.75, pitch:0.55, zoom:1}, drag:null, hover:null};

var cv = document.getElementById("cv"), ctx = cv.getContext("2d");
var viewEl = document.getElementById("view"), tip = document.getElementById("tip");
var W = 0, H = 0, DPR = window.devicePixelRatio || 1;

function $(id){ return document.getElementById(id); }
function esc(s){ return String(s == null ? "" : s).replace(/&/g,"&amp;").replace(/</g,"&lt;").replace(/>/g,"&gt;"); }
function f0(v){ return (v == null || isNaN(v)) ? "-" : String(Math.round(v)); }
function f1(v){ return (v == null || isNaN(v)) ? "-" : (Math.round(v*10)/10).toString(); }
function near(a,b){ return Math.abs(a-b) < 0.6; }
function sec(){ return DATA.sections[S.sec]; }
function uniqSorted(arr){ var o=[],seen={}; arr.slice().sort(function(a,b){return a-b;}).forEach(function(v){
  var k=Math.round(v*10); if(!seen[k]){seen[k]=1;o.push(v);} }); return o; }
function clsOf(m){ return CLS[m.cls] ? m.cls : "etc"; }

// ---------------------------------------------------------------- 레이아웃
function resize(){
  W = viewEl.clientWidth; H = viewEl.clientHeight;
  cv.width = Math.max(1, Math.round(W*DPR)); cv.height = Math.max(1, Math.round(H*DPR));
  cv.style.width = W+"px"; cv.style.height = H+"px";
  S.cam = {}; C3 = null;
  draw();
}

// ---------------------------------------------------------------- 단면 목록
function renderLeft(){
  var h = "";
  DATA.sections.forEach(function(s, i){
    var st = s.status || "ok";
    var iss = (s.n_issue_cols||0) + (s.n_warn_msgs||0);
    h += '<div class="card st-'+st+(i===S.sec?' on':'')+'" data-i="'+i+'">'+
         '<div class="n">'+s.idx+'번 단면<span class="badge b-'+st+'">'+STATUS[st]+'</span></div>'+
         '<div class="m">'+esc(s.mode)+(s.wall?' · 벽연결':'')+'</div>'+
         '<div class="h">'+(s.columns && s.columns.length ? ('동바리 '+f0(s.hmin)+' ~ '+f0(s.hmax)) : '배치 없음')+
         (iss ? ' · <span class="warn">'+iss+'건</span>' : '')+'</div></div>';
  });
  if(!DATA.sections.length) h = '<div class="card"><div class="m">단면이 없습니다</div></div>';
  $("left").innerHTML = h;
  var cards = $("left").getElementsByClassName("card");
  for(var k=0;k<cards.length;k++){
    cards[k].onclick = function(){ var i=parseInt(this.getAttribute("data-i"),10); if(!isNaN(i)) selectSec(i); };
  }
}

function selectSec(i){
  S.sec = i; S.selCol = -1; S.mark = {}; S.cam = {}; S.level = "all";
  var s = sec();
  var cols = (s && s.columns) || [];
  var ys = uniqSorted(cols.map(function(c){return c.y;}));
  var xs = uniqSorted(cols.map(function(c){return c.x;}));
  S.rowY = ys.length ? ys[0] : null;
  S.colX = xs.length ? xs[xs.length-1] : null;
  renderLeft(); renderBar(); renderLegend(); renderRight(); draw();
}

// ---------------------------------------------------------------- 탭/도구줄
function setView(v){
  S.view = v;
  var tabs = $("tabs").getElementsByClassName("tab");
  for(var k=0;k<tabs.length;k++) tabs[k].className = "tab"+(tabs[k].getAttribute("data-v")===v?" on":"");
  renderBar(); draw();
}

function renderBar(){
  var s = sec(), h = "";
  var cols = (s && s.columns) || [];
  if(S.view === "aa" || S.view === "bb"){
    var isA = S.view === "aa";
    var vals = uniqSorted(cols.map(function(c){ return isA ? c.y : c.x; }));
    var cur = isA ? S.rowY : S.colX;
    h += '<div class="grp"><label>'+(isA?'자를 Y 줄':'자를 X 열')+'</label>'+
         '<button id="pv">◀</button><select id="pick">';
    vals.forEach(function(v, i){
      h += '<option value="'+v+'"'+(cur!=null&&near(v,cur)?' selected':'')+'>'+(i+1)+'번째  ('+(isA?'Y':'X')+' = '+f1(v)+')</option>';
    });
    h += '</select><button id="nx">▶</button></div>';
  }
  if(S.view === "plan"){
    var zs = {};
    (s && s.members || []).forEach(function(m){ if(!CLS[clsOf(m)].v && Math.abs(m.a[2]-m.b[2])<0.6) zs[Math.round(m.a[2])] = 1; });
    var zl = Object.keys(zs).map(function(z){return parseInt(z,10);}).sort(function(a,b){return a-b;});
    h += '<div class="grp"><label>수평재 높이</label><select id="lvl"><option value="all">전체 겹쳐 보기</option>';
    zl.forEach(function(z){ h += '<option value="'+z+'"'+(String(S.level)===String(z)?' selected':'')+'>Z = '+z+'</option>'; });
    h += '</select></div>';
  }
  if(S.view !== "3d"){
    h += '<div class="grp"><label><input type="checkbox" id="lab"'+(S.labels?' checked':'')+'> 치수 글자</label></div>';
  }
  h += '<div class="grp"><button id="fit">화면 맞춤 (F)</button>'+
       (S.selCol>=0 || Object.keys(S.mark).length ? ' <button id="clr" style="margin-left:6px">선택 해제</button>' : '')+'</div>';
  $("bar").innerHTML = h;
  var pick = $("pick");
  if(pick){
    pick.onchange = function(){ var v=parseFloat(this.value); if(S.view==="aa") S.rowY=v; else S.colX=v; draw(); };
    $("pv").onclick = function(){ stepCut(-1); };
    $("nx").onclick = function(){ stepCut(1); };
  }
  var lvl = $("lvl"); if(lvl) lvl.onchange = function(){ S.level = this.value; draw(); };
  var lab = $("lab"); if(lab) lab.onchange = function(){ S.labels = this.checked; draw(); };
  $("fit").onclick = function(){ S.cam[S.view] = null; if(S.view==="3d") S.rot={yaw:-0.75,pitch:0.55,zoom:1}; draw(); };
  var clr = $("clr"); if(clr) clr.onclick = function(){ S.selCol=-1; S.mark={}; renderBar(); renderRight(); draw(); };
}

function stepCut(d){
  var s = sec(); var cols = (s && s.columns) || [];
  var isA = S.view === "aa";
  var vals = uniqSorted(cols.map(function(c){ return isA ? c.y : c.x; }));
  if(!vals.length) return;
  var cur = isA ? S.rowY : S.colX, k = 0;
  for(var i=0;i<vals.length;i++) if(near(vals[i],cur)) k=i;
  k = Math.max(0, Math.min(vals.length-1, k+d));
  if(isA) S.rowY = vals[k]; else S.colX = vals[k];
  S.cam[S.view] = null;
  renderBar(); draw();
}

// ---------------------------------------------------------------- 범례
function renderLegend(){
  var s = sec(), cnt = {};
  (s && s.bom || []).forEach(function(r){ cnt[r.cls] = (cnt[r.cls]||0) + r.n; });
  var h = "";
  ORDER.forEach(function(k){
    if(!cnt[k]) return;
    h += '<div class="lg'+(S.hidden[k]?' off':'')+'" data-k="'+k+'"><span class="sw" style="background:'+CLS[k].c+'"></span>'+
         CLS[k].n+'<span class="cnt">'+cnt[k]+'</span></div>';
  });
  $("legend").innerHTML = h || '<span class="mut">부재 없음</span>';
  var it = $("legend").getElementsByClassName("lg");
  for(var i=0;i<it.length;i++){
    it[i].onclick = function(){ var k=this.getAttribute("data-k"); S.hidden[k]=!S.hidden[k]; renderLegend(); draw(); };
  }
}

// ---------------------------------------------------------------- 오른쪽 패널
function issueGroups(s){
  var g = {};
  (s.columns||[]).forEach(function(c, i){
    (c.issues||[]).forEach(function(t){
      var key = t.replace(/[0-9.]+/g, "#");
      if(!g[key]) g[key] = {text:t, cols:[]};
      g[key].cols.push(i);
    });
  });
  return Object.keys(g).map(function(k){ return g[k]; });
}

function compGroups(s){
  var g = {};
  (s.columns||[]).forEach(function(c, i){
    if(!g[c.comp]) g[c.comp] = {comp:c.comp, cols:[], hmin:1e9, hmax:-1e9, bad:0};
    var o = g[c.comp]; o.cols.push(i); o.hmin=Math.min(o.hmin,c.height); o.hmax=Math.max(o.hmax,c.height);
    if(c.issues && c.issues.length) o.bad++;
  });
  return Object.keys(g).map(function(k){return g[k];}).sort(function(a,b){ return b.cols.length - a.cols.length; });
}

function chainText(d){
  if(!d) return "";
  var parts = [], sp = d.sp || [], i = 0;
  while(i < sp.length){ var v=sp[i], n=1; while(i+n<sp.length && Math.abs(sp[i+n]-v)<0.5) n++; parts.push(n>1 ? (f0(v)+'×'+n) : f0(v)); i+=n; }
  return f1(d.gap1)+' | '+parts.join(' + ')+' | '+f1(d.gap2)+'  = '+f0(d.length);
}

function renderRight(){
  var s = sec(), h = "";
  if(!s){ $("right").innerHTML = '<div class="mut">단면이 없습니다</div>'; return; }
  var e = s.extent || {};
  h += '<h3>'+s.idx+'번 단면 · '+esc(s.mode)+'<span class="badge b-'+s.status+'">'+STATUS[s.status]+'</span></h3>';
  if(s.note) h += '<div class="note">'+esc(s.note)+'</div>';
  if(s.error) h += '<div class="msg k-error"><div class="t">오류</div><pre>'+esc(s.error)+'</pre></div>';
  h += '<table class="kv">'+
       '<tr><td>층고 / 슬래브</td><td>'+esc(s.h)+' / '+esc(s.st)+'</td></tr>'+
       '<tr><td>구간</td><td>'+(e.dx?f0(e.dx.length):esc(s.ls))+' × '+(e.dy?f0(e.dy.length):esc(s.ys))+'</td></tr>'+
       '<tr><td>수직재</td><td>'+(s.columns||[]).length+' 본 (부재 '+(s.members||[]).length+')</td></tr>'+
       '<tr><td>동바리 높이</td><td>'+(s.columns&&s.columns.length?(f0(s.hmin)+' ~ '+f0(s.hmax)):'-')+'</td></tr>'+
       '</table>';

  h += '<h3>끝단 남은 거리</h3>';
  if(e.dx || e.dy){
    h += '<table class="kv">';
    if(e.dx) h += '<tr><td>X 좌 / 우</td><td><b>'+f1(e.dx.gap1)+'</b> / <b>'+f1(e.dx.gap2)+'</b></td></tr>'+
                  '<tr><td></td><td class="chain">'+esc(chainText(e.dx))+'</td></tr>';
    if(e.dy) h += '<tr><td>Y 정면 / 배면</td><td><b>'+f1(e.dy.gap1)+'</b> / <b>'+f1(e.dy.gap2)+'</b></td></tr>'+
                  '<tr><td></td><td class="chain">'+esc(chainText(e.dy))+'</td></tr>';
    h += '</table>';
    (e.mismatch||[]).forEach(function(t){ h += '<div class="warn">※ '+esc(t)+'</div>'; });
  } else h += '<div class="mut">평면 치수 정보 없음</div>';

  var ig = issueGroups(s), msgs = (s.msgs||[]);
  h += '<h3>확인 필요 <span class="mut">('+(ig.length+msgs.filter(function(m){return m.kind!=="info";}).length)+')</span></h3>';
  if(!ig.length && !msgs.length) h += '<div class="ok">문제 없음</div>';
  ig.forEach(function(g, i){
    h += '<div class="row iss" data-i="'+i+'"><span class="warn">※</span> '+esc(g.text)+' <span class="mut">· 수직재 '+g.cols.length+'본</span></div>';
  });
  msgs.forEach(function(m){
    var k = m.kind==="error"?"k-error":(m.kind==="info"?"k-info":"k-warn");
    var lab = {ask:"실행 중 확인 질문", warn:"경고", error:"오류", info:"안내"}[m.kind] || m.kind;
    h += '<div class="msg '+k+'"><div class="t">['+lab+'] '+esc(m.title)+'</div><pre>'+esc(m.text)+'</pre></div>';
  });

  if(S.selCol >= 0 && s.columns[S.selCol]){
    var c = s.columns[S.selCol];
    h += '<h3>선택한 수직재</h3><table class="kv">'+
         '<tr><td>위치</td><td>X '+f1(c.x)+' / Y '+f1(c.y)+'</td></tr>'+
         '<tr><td>바닥 ~ 상단</td><td>'+f1(c.z0)+' ~ '+f1(c.z1)+'  (높이 '+f1(c.height)+')</td></tr>'+
         '<tr><td>구성</td><td>'+esc(c.comp)+'</td></tr>'+
         '<tr><td>최대 미지지</td><td>'+(c.unbraced?f0(c.unbraced):'-')+'</td></tr>'+
         ((c.issues||[]).length?'<tr><td>문제</td><td class="warn">'+c.issues.map(esc).join('<br>')+'</td></tr>':'')+
         '</table>';
    var parts = (s.members||[]).filter(function(m){ return m.col===S.selCol && CLS[clsOf(m)].v; })
      .sort(function(a,b){ return Math.min(b.a[2],b.b[2]) - Math.min(a.a[2],a.b[2]); });
    h += '<table><tr><th>부재 (위→아래)</th><th class="r">길이</th><th class="r">하단 Z</th></tr>';
    parts.forEach(function(m){
      h += '<tr><td><span class="dot" style="background:'+CLS[clsOf(m)].c+'"></span>'+CLS[clsOf(m)].n+
           (m.part?' <span class="mut">(토막, 원 부재 '+f0(m.part)+')</span>':'')+'</td><td class="r">'+f1(m.len)+
           '</td><td class="r">'+f1(Math.min(m.a[2],m.b[2]))+'</td></tr>';
    });
    h += '</table>';
  }

  var cg = compGroups(s);
  h += '<h3>수직재 구성 <span class="mut">(눌러서 위치 보기)</span></h3><table>';
  cg.forEach(function(g, i){
    h += '<tr class="row cmp" data-i="'+i+'"><td class="r" style="width:34px">'+g.cols.length+'</td><td>'+esc(g.comp)+
         (g.bad?' <span class="warn">※'+g.bad+'</span>':'')+'<div class="mut">높이 '+f0(g.hmin)+(g.hmax-g.hmin>0.5?(' ~ '+f0(g.hmax)):'')+'</div></td></tr>';
  });
  h += '</table>';

  h += '<h3>부재 수량</h3><table><tr><th>부재</th><th class="r">규격</th><th class="r">수량</th></tr>';
  var bom = [], adj = {};
  (s.bom||[]).forEach(function(r){
    if(r.cls === "jack" || r.cls === "head"){
      var o = adj[r.cls]; if(!o){ o = adj[r.cls] = {cls:r.cls, lo:1e9, hi:-1e9, n:0}; bom.push(o); }
      o.lo = Math.min(o.lo, r.len); o.hi = Math.max(o.hi, r.len); o.n += r.n;
    } else bom.push({cls:r.cls, lo:r.len, hi:r.len, n:r.n});
  });
  bom.sort(function(a,b){ var ia=ORDER.indexOf(a.cls), ib=ORDER.indexOf(b.cls); return ia!==ib?ia-ib:b.hi-a.hi; });
  bom.forEach(function(r){
    var sz = r.lo === r.hi ? String(r.lo) : (r.lo + ' ~ ' + r.hi + ' <span class="mut">(조절)</span>');
    h += '<tr><td><span class="dot" style="background:'+(CLS[r.cls]||CLS.etc).c+'"></span>'+(CLS[r.cls]||CLS.etc).n+'</td><td class="r">'+sz+'</td><td class="r">'+r.n+'</td></tr>';
  });
  h += '</table>';

  if(s.wall){
    var nw = (s.members||[]).filter(function(m){return m.cls==="wall";}).length;
    h += '<h3>벽연결재</h3><table class="kv"><tr><td>설치 면</td><td>'+s.wall.faces.map(function(f){return FACE[f]||f;}).join(', ')+'</td></tr>'+
         '<tr><td>벽까지</td><td>'+f0(s.wall.dist)+'</td></tr><tr><td>Z 다단</td><td>'+(s.wall.z_multi?'켜짐':'꺼짐')+'</td></tr>'+
         '<tr><td>개수</td><td>'+nw+'</td></tr></table>';
  }
  if(s.n_elems) h += '<div class="mut" style="margin-top:10px">MGT 절점 '+s.n_nodes+' · 부재 '+s.n_elems+' (실제 생성과 같은 함수로 계산)</div>';
  if(s.log) h += '<details><summary>계산 로그</summary><pre class="log">'+esc(s.log)+'</pre></details>';
  $("right").innerHTML = h;

  var rows = $("right").getElementsByClassName("cmp");
  for(var i=0;i<rows.length;i++) rows[i].onclick = function(){ markCols(cg[parseInt(this.getAttribute("data-i"),10)].cols); };
  var irows = $("right").getElementsByClassName("iss");
  for(var j=0;j<irows.length;j++) irows[j].onclick = function(){ markCols(ig[parseInt(this.getAttribute("data-i"),10)].cols); };
}

function markCols(list){
  S.mark = {}; list.forEach(function(i){ S.mark[i] = 1; });
  if(list.length === 1) pickCol(list[0], true); else { S.selCol = -1; renderBar(); renderRight(); draw(); }
}

function pickCol(i, keepMark){
  var s = sec(); if(!s || !s.columns[i]) return;
  S.selCol = i; if(!keepMark) S.mark = {};
  S.rowY = s.columns[i].y; S.colX = s.columns[i].x;
  renderBar(); renderRight(); draw();
}

// ---------------------------------------------------------------- 2D 좌표
// 뷰별 월드 -> (u, v).  평면: (x, y)   A-A: (x, z)   B-B: (y, z)
function uv(p){
  if(S.view === "plan") return [p[0], p[1]];
  if(S.view === "aa") return [p[0], p[2]];
  return [p[1], p[2]];
}
function inCut(m){
  if(S.view === "aa") return near(m.a[1], S.rowY) && near(m.b[1], S.rowY);
  if(S.view === "bb") return near(m.a[0], S.colX) && near(m.b[0], S.colX);
  return true;
}
function stubCut(m){   // 단면에 수직으로 꽂히는 벽연결재 - 한쪽 끝만 단면 위
  if(m.cls !== "wall") return null;
  if(S.view === "aa"){ if(near(m.a[1],S.rowY) && !near(m.b[1],S.rowY)) return m.a; if(near(m.b[1],S.rowY) && !near(m.a[1],S.rowY)) return m.b; }
  if(S.view === "bb"){ if(near(m.a[0],S.colX) && !near(m.b[0],S.colX)) return m.a; if(near(m.b[0],S.colX) && !near(m.a[0],S.colX)) return m.b; }
  return null;
}
function visibleMembers(){
  var s = sec(); if(!s) return [];
  return (s.members||[]).filter(function(m){
    if(S.hidden[clsOf(m)]) return false;
    if(S.view === "plan"){
      if(CLS[clsOf(m)].v) return false;
      if(S.level !== "all" && !(Math.abs(m.a[2]-parseFloat(S.level))<0.6 && Math.abs(m.b[2]-parseFloat(S.level))<0.6)) return false;
      return true;
    }
    return inCut(m);
  });
}
function boundsFor(){
  var s = sec(), b = {u0:1e18,u1:-1e18,v0:1e18,v1:-1e18};
  function add(p){ var q=uv(p); b.u0=Math.min(b.u0,q[0]); b.u1=Math.max(b.u1,q[0]); b.v0=Math.min(b.v0,q[1]); b.v1=Math.max(b.v1,q[1]); }
  (s.members||[]).forEach(function(m){ if(S.view==="plan" || inCut(m) || stubCut(m)){ add(m.a); add(m.b); } });
  var e = s.extent || {};
  if(S.view === "plan"){
    if(e.dx){ b.u0=Math.min(b.u0,e.dx.b0); b.u1=Math.max(b.u1,e.dx.b1); }
    if(e.dy){ b.v0=Math.min(b.v0,e.dy.b0); b.v1=Math.max(b.v1,e.dy.b1); }
  } else if(S.view === "aa" && e.dx){ b.u0=Math.min(b.u0,e.dx.b0); b.u1=Math.max(b.u1,e.dx.b1); }
  else if(S.view === "bb" && e.dy){ b.u0=Math.min(b.u0,e.dy.b0); b.u1=Math.max(b.u1,e.dy.b1); }
  if(b.u0 > b.u1){ b = {u0:0,u1:1000,v0:0,v1:1000}; }
  if(S.view === "aa" || S.view === "bb") b.v0 -= 700;   // 아래 끝단 치수 자리
  return b;
}
function cam(){
  var c = S.cam[S.view];
  if(c) return c;
  var b = boundsFor(), mx = 90, my = 70;
  var du = Math.max(b.u1-b.u0, 1), dv = Math.max(b.v1-b.v0, 1);
  var sc = Math.min((W-2*mx)/du, (H-2*my)/dv);
  if(!(sc > 0)) sc = 0.05;
  c = {s:sc, cu:(b.u0+b.u1)/2, cv:(b.v0+b.v1)/2};
  if(W > 50 && H > 50) S.cam[S.view] = c;   // 화면 크기가 정해지기 전엔 저장하지 않는다
  return c;
}
function toS(q){ var c=cam(); return [W/2 + (q[0]-c.cu)*c.s, H/2 - (q[1]-c.cv)*c.s]; }
function toW(x, y){ var c=cam(); return [c.cu + (x-W/2)/c.s, c.cv - (y-H/2)/c.s]; }

// ---------------------------------------------------------------- 3D 좌표
var C3 = null;
function setup3d(){
  var s = sec(), b = {x0:1e18,x1:-1e18,y0:1e18,y1:-1e18,z0:1e18,z1:-1e18};
  (s.members||[]).forEach(function(m){ [m.a,m.b].forEach(function(p){
    b.x0=Math.min(b.x0,p[0]); b.x1=Math.max(b.x1,p[0]); b.y0=Math.min(b.y0,p[1]); b.y1=Math.max(b.y1,p[1]); b.z0=Math.min(b.z0,p[2]); b.z1=Math.max(b.z1,p[2]); }); });
  if(b.x0 > b.x1) b = {x0:0,x1:1000,y0:0,y1:1000,z0:0,z1:1000};
  var r = Math.sqrt(Math.pow(b.x1-b.x0,2)+Math.pow(b.y1-b.y0,2)+Math.pow(b.z1-b.z0,2))/2 || 1000;
  C3 = {cx:(b.x0+b.x1)/2, cy:(b.y0+b.y1)/2, cz:(b.z0+b.z1)/2, r:r};
}
function p3(p){
  var R = S.rot, x = p[0]-C3.cx, y = p[1]-C3.cy, z = p[2]-C3.cz;
  var cy = Math.cos(R.yaw), sy = Math.sin(R.yaw), cp = Math.cos(R.pitch), sp = Math.sin(R.pitch);
  var x1 = x*cy - y*sy, y1 = x*sy + y*cy;
  var sx = x1, syy = z*cp - y1*sp, depth = z*sp + y1*cp;
  var sc = Math.min(W, H) * 0.45 / C3.r * R.zoom;
  return [W/2 + sx*sc, H/2 - syy*sc, depth];
}

// ---------------------------------------------------------------- 그리기
function line(a, b, col, w, dash){
  ctx.strokeStyle = col; ctx.lineWidth = w;
  if(ctx.setLineDash) ctx.setLineDash(dash || []);
  ctx.beginPath(); ctx.moveTo(a[0], a[1]); ctx.lineTo(b[0], b[1]); ctx.stroke();
  if(ctx.setLineDash) ctx.setLineDash([]);
}
function text(t, x, y, col, size, align, base){
  ctx.fillStyle = col || "#ddd";
  ctx.font = (size||11)+'px "Malgun Gothic","맑은 고딕",sans-serif';
  ctx.textAlign = align || "center"; ctx.textBaseline = base || "middle";
  ctx.fillText(t, x, y);
}
function textBg(t, x, y, col, size){
  ctx.font = (size||11)+'px "Malgun Gothic","맑은 고딕",sans-serif';
  var w = ctx.measureText(t).width + 6, hh = (size||11) + 4;
  ctx.fillStyle = "rgba(22,22,22,.85)"; ctx.fillRect(x - w/2, y - hh/2, w, hh);
  text(t, x, y, col, size);
}

function draw(){
  ctx.setTransform(DPR, 0, 0, DPR, 0, 0);
  ctx.clearRect(0, 0, W, H);
  ctx.fillStyle = "#1f2125"; ctx.fillRect(0, 0, W, H);
  // ZWCAD 모형공간 격자 (화면 고정, 25px / 굵은 선 125px)
  if(S.view !== "3d"){
    for(var gx = 0; gx <= W; gx += 25){ ctx.fillStyle = (gx % 125 === 0) ? "#33373d" : "#272a2f"; ctx.fillRect(gx, 0, 1, H); }
    for(var gy = 0; gy <= H; gy += 25){ ctx.fillStyle = (gy % 125 === 0) ? "#33373d" : "#272a2f"; ctx.fillRect(0, gy, W, 1); }
  }
  var s = sec(), msg = $("msg");
  if(!s || !(s.members||[]).length){
    msg.style.display = "block";
    msg.innerHTML = s ? ('표시할 부재가 없습니다.'+(s.error?'<br><span class="bad">'+esc(s.error.split("\n")[0])+'</span>':'')) : '단면이 없습니다.';
    $("hint").textContent = ""; return;
  }
  msg.style.display = "none";
  if(S.view === "3d"){ draw3d(); $("hint").textContent = "끌기: 회전 · 휠: 확대 · F: 맞춤"; return; }
  $("hint").textContent = "끌기: 이동 · 휠: 확대 · 클릭: 수직재 선택 · ←→: 자를 줄 바꾸기 · F: 맞춤";
  drawGrid2d();
  if(S.view === "plan") drawPlan(); else drawCut();
}

function drawGrid2d(){
  var c = cam(), step = 1000;
  if(c.s*step < 40) step = 5000; else if(c.s*step > 400) step = 500;
  var w0 = toW(0, H), w1 = toW(W, 0);
  ctx.lineWidth = 1; ctx.strokeStyle = "#222";
  ctx.beginPath();
  for(var u = Math.floor(w0[0]/step)*step; u <= w1[0]; u += step){ var p = toS([u,0]); ctx.moveTo(p[0],0); ctx.lineTo(p[0],H); }
  for(var v = Math.floor(w0[1]/step)*step; v <= w1[1]; v += step){ var q = toS([0,v]); ctx.moveTo(0,q[1]); ctx.lineTo(W,q[1]); }
  ctx.stroke();
}

function memberStyle(m){
  var k = clsOf(m), base = CLS[k];
  var hot = (m.col != null && (m.col === S.selCol || S.mark[m.col]));
  var dim = (S.selCol >= 0 || Object.keys(S.mark).length) && m.col != null && !hot && base.v;
  return {c: base.c, w: base.w + (hot ? 2 : 0), a: dim ? 0.35 : 1, hot: hot};
}

function drawPlan(){
  var s = sec(), e = s.extent || {};
  // 경계
  if(e.dx && e.dy){
    var p0 = toS([e.dx.b0, e.dy.b0]), p1 = toS([e.dx.b1, e.dy.b1]);
    ctx.strokeStyle = "#8a8a8a"; ctx.lineWidth = 1.2;
    if(ctx.setLineDash) ctx.setLineDash([8, 5]);
    ctx.strokeRect(Math.min(p0[0],p1[0]), Math.min(p0[1],p1[1]), Math.abs(p1[0]-p0[0]), Math.abs(p1[1]-p0[1]));
    if(ctx.setLineDash) ctx.setLineDash([]);
  }
  // 수평 부재
  var ms = visibleMembers().slice().sort(function(a, b){
    return (a.cls === "brace" ? 0 : 1) - (b.cls === "brace" ? 0 : 1);
  });
  ms.forEach(function(m){
    var st = memberStyle(m); ctx.globalAlpha = m.cls === "brace" ? 0.45 * st.a : st.a;
    line(toS(uv(m.a)), toS(uv(m.b)), st.c, st.w);
    ctx.globalAlpha = 1;
  });
  // 수직재
  (s.columns||[]).forEach(function(c, i){
    var p = toS([c.x, c.y]), hot = (i === S.selCol || S.mark[i]);
    var r = hot ? 7 : 5;
    ctx.fillStyle = (c.issues && c.issues.length) ? "#e6a817" : "#d0d0d0";
    ctx.fillRect(p[0]-r, p[1]-r, 2*r, 2*r);
    if(hot){ ctx.strokeStyle = "#fff"; ctx.lineWidth = 2; ctx.strokeRect(p[0]-r-2, p[1]-r-2, 2*r+4, 2*r+4); }
  });
  // 자르는 줄 표시
  if(S.rowY != null){ var a = toS([e.dx?e.dx.b0:-1e5, S.rowY]), b = toS([e.dx?e.dx.b1:1e5, S.rowY]); line(a, b, "rgba(74,158,255,.55)", 1, [3,4]); textBg("A-A", b[0]+24, b[1], "#4a9eff", 11); }
  if(S.colX != null){ var c1 = toS([S.colX, e.dy?e.dy.b0:-1e5]), c2 = toS([S.colX, e.dy?e.dy.b1:1e5]); line(c1, c2, "rgba(74,158,255,.55)", 1, [3,4]); textBg("B-B", c1[0], c1[1]+14, "#4a9eff", 11); }
  // 치수
  if(S.labels){
    if(e.dx) dimChain(e.dx, "x", e.dy ? e.dy.b1 : 0);
    if(e.dy) dimChain(e.dy, "y", e.dx ? e.dx.b0 : 0);
  }
}

function dimChain(d, dir, at){
  var c = cam(), off = 34;
  var pts = [d.b0, d.b0 + d.gap1], acc = d.b0 + d.gap1;
  (d.sp||[]).forEach(function(v){ acc += v; pts.push(acc); });
  pts.push(d.b1);
  function P(t){
    var q = dir === "x" ? toS([t, at]) : toS([at, t]);
    return dir === "x" ? [q[0], q[1] - off] : [q[0] - off, q[1]];
  }
  function tick(q){
    if(dir === "x") line([q[0], q[1]-4], [q[0], q[1]+4], "#777", 1);
    else line([q[0]-4, q[1]], [q[0]+4, q[1]], "#777", 1);
  }
  for(var i = 0; i < pts.length - 1; i++){
    var a = P(pts[i]), b = P(pts[i+1]);
    var end = (i === 0 || i === pts.length - 2);
    line(a, b, end ? "#e6a817" : "#777", 1);
    tick(a);
    var len = pts[i+1] - pts[i], mid = [(a[0]+b[0])/2, (a[1]+b[1])/2];
    if(Math.abs(len * c.s) > 22){
      var col = end ? "#f0b43c" : "#bbb", sz = end ? 12 : 11, lt = end ? f1(len) : f0(len);
      if(dir === "x") textBg(lt, mid[0], mid[1]-11, col, sz);
      else { ctx.save(); ctx.translate(mid[0]-11, mid[1]); ctx.rotate(-Math.PI/2); textBg(lt, 0, 0, col, sz); ctx.restore(); }
    }
  }
  tick(P(pts[pts.length-1]));
}

function drawCut(){
  var s = sec(), e = s.extent || {};
  var ms = visibleMembers();
  // 경계 세로선
  var bd = S.view === "aa" ? e.dx : e.dy;
  var zmin = 1e18, zmax = -1e18;
  ms.forEach(function(m){ zmin = Math.min(zmin, m.a[2], m.b[2]); zmax = Math.max(zmax, m.a[2], m.b[2]); });
  if(bd && zmax > zmin){
    [bd.b0, bd.b1].forEach(function(u){ line(toS([u, zmin-150]), toS([u, zmax+150]), "#6a6a6a", 1, [8,5]); });
  }
  // 바닥 표시 (수직재 하단)
  var cols = (s.columns||[]).filter(function(c){ return S.view === "aa" ? near(c.y, S.rowY) : near(c.x, S.colX); });
  cols.forEach(function(c){
    var u = S.view === "aa" ? c.x : c.y, p = toS([u, c.z0]);
    line([p[0]-14, p[1]], [p[0]+14, p[1]], "#8a7a5a", 2);
    for(var k = -12; k <= 12; k += 6) line([p[0]+k, p[1]], [p[0]+k-5, p[1]+6], "#6a5d45", 1);
  });
  // 가로/가새 먼저, 수직재 나중
  ms.slice().sort(function(a, b){ return (CLS[clsOf(a)].v||0) - (CLS[clsOf(b)].v||0); }).forEach(function(m){
    var st = memberStyle(m); ctx.globalAlpha = st.a;
    line(toS(uv(m.a)), toS(uv(m.b)), st.c, st.w);
    ctx.globalAlpha = 1;
  });
  // 단면에 수직인 벽연결재
  (s.members||[]).forEach(function(m){
    if(S.hidden.wall) return;
    var p = stubCut(m); if(!p) return;
    var q = toS(uv(p));
    ctx.strokeStyle = CLS.wall.c; ctx.lineWidth = 2.5;
    ctx.beginPath(); ctx.arc(q[0], q[1], 7, 0, Math.PI*2); ctx.stroke();
    line([q[0]-5, q[1]-5], [q[0]+5, q[1]+5], CLS.wall.c, 2); line([q[0]-5, q[1]+5], [q[0]+5, q[1]-5], CLS.wall.c, 2);
  });
  // 수직재 부재 치수 글자
  if(S.labels){
    var placed = [];
    var groups = {}, singles = [];
    ms.forEach(function(m){
      var k = clsOf(m); if(!CLS[k].v) return;
      var lo = Math.min(m.a[2], m.b[2]), hi = Math.max(m.a[2], m.b[2]);
      if(m.grp){
        var g = groups[m.grp];
        if(!g) groups[m.grp] = {m:m, lo:lo, hi:hi, n:1};
        else { g.lo = Math.min(g.lo, lo); g.hi = Math.max(g.hi, hi); g.n++; }
      } else singles.push({m:m, lo:lo, hi:hi, n:1});
    });
    var items = singles.concat(Object.keys(groups).map(function(k){ return groups[k]; }));
    items.forEach(function(it){
      var m = it.m, k = clsOf(m);
      var u = S.view === "aa" ? m.a[0] : m.a[1];
      var a = toS([u, it.lo]), b = toS([u, it.hi]), pix = Math.abs(a[1]-b[1]);
      if(pix < 26) return;
      var lab = (k === "p17") ? "P17" : (CLS[k].s + " " + f0(m.part || m.len));
      ctx.font = '11px "Malgun Gothic","맑은 고딕",sans-serif';
      var tw = ctx.measureText(lab).width, x = a[0] + 7, y = (a[1]+b[1])/2;
      var r = [x - 2, y - 8, x + tw + 2, y + 8];
      for(var q = 0; q < placed.length; q++){
        var o = placed[q];
        if(r[0] < o[2] && r[2] > o[0] && r[1] < o[3] && r[3] > o[1]) return;
      }
      placed.push(r);
      text(lab, x, y, CLS[k].c, 11, "left");
    });
    // 끝단 남은 거리
    if(bd && cols.length){
      var us = cols.map(function(c){ return S.view === "aa" ? c.x : c.y; }).sort(function(x, y){ return x - y; });
      var zb = zmin - 380;
      var segs = [[bd.b0, us[0]], [us[us.length-1], bd.b1]];
      segs.forEach(function(sg){
        if(sg[1] - sg[0] <= 0.5) return;
        var a = toS([sg[0], zb]), b = toS([sg[1], zb]);
        line(a, b, "#e6a817", 1); line([a[0], a[1]-5], [a[0], a[1]+5], "#e6a817", 1); line([b[0], b[1]-5], [b[0], b[1]+5], "#e6a817", 1);
        if(Math.abs(b[0]-a[0]) > 20) textBg(f1(sg[1]-sg[0]), (a[0]+b[0])/2, a[1]+12, "#f0b43c", 12);
      });
      for(var i = 0; i < us.length - 1; i++){
        var a2 = toS([us[i], zb]), b2 = toS([us[i+1], zb]);
        line(a2, b2, "#666", 1);
        if(Math.abs(b2[0]-a2[0]) > 26) text(f0(us[i+1]-us[i]), (a2[0]+b2[0])/2, a2[1]+12, "#aaa", 11);
      }
    }
  }
  var lbl = S.view === "aa" ? ("A-A  ·  Y = " + f1(S.rowY)) : ("B-B  ·  X = " + f1(S.colX));
  textBg(lbl + "  ·  수직재 " + cols.length + "본", 110, 18, "#9ec9ff", 12);
}

function draw3d(){
  if(!C3) setup3d();
  var s = sec(), list = [];
  (s.members||[]).forEach(function(m){
    if(S.hidden[clsOf(m)]) return;
    var a = p3(m.a), b = p3(m.b);
    list.push({m:m, a:a, b:b, d:(a[2]+b[2])/2});
  });
  list.sort(function(x, y){ return x.d - y.d; });
  list.forEach(function(o){
    var st = memberStyle(o.m); ctx.globalAlpha = st.a;
    line(o.a, o.b, st.c, Math.max(1, st.w - 0.5));
    ctx.globalAlpha = 1;
  });
  // 축
  var o = p3([C3.cx - C3.r*0.9, C3.cy - C3.r*0.9, C3.cz - C3.r*0.6]);
  var ax = [[1,0,0,"X","#ff6b6b"],[0,1,0,"Y","#7bd17b"],[0,0,1,"Z","#4a9eff"]];
  ax.forEach(function(a){
    var q = p3([C3.cx - C3.r*0.9 + a[0]*C3.r*0.25, C3.cy - C3.r*0.9 + a[1]*C3.r*0.25, C3.cz - C3.r*0.6 + a[2]*C3.r*0.25]);
    line(o, q, a[4], 2); text(a[3], q[0], q[1]-8, a[4], 12);
  });
}

// ---------------------------------------------------------------- 마우스
function distSeg(px, py, a, b){
  var dx = b[0]-a[0], dy = b[1]-a[1], L = dx*dx + dy*dy, t = 0;
  if(L > 0) t = Math.max(0, Math.min(1, ((px-a[0])*dx + (py-a[1])*dy) / L));
  var x = a[0] + t*dx - px, y = a[1] + t*dy - py;
  return Math.sqrt(x*x + y*y);
}
function hitTest(px, py){
  var s = sec(); if(!s) return null;
  var best = null, bd = 8;
  if(S.view === "plan"){
    (s.columns||[]).forEach(function(c, i){
      var p = toS([c.x, c.y]), d = Math.sqrt(Math.pow(p[0]-px,2) + Math.pow(p[1]-py,2));
      if(d < bd){ bd = d; best = {col:i}; }
    });
    if(best) return best;
  }
  var ms = S.view === "3d" ? (s.members||[]).filter(function(m){ return !S.hidden[clsOf(m)]; }) : visibleMembers();
  bd = 6;
  ms.forEach(function(m){
    var a = S.view === "3d" ? p3(m.a) : toS(uv(m.a)), b = S.view === "3d" ? p3(m.b) : toS(uv(m.b));
    var d = distSeg(px, py, a, b);
    if(d < bd || (d === bd && CLS[clsOf(m)].v)){ bd = d; best = {m:m}; }
  });
  return best;
}
function showTip(h, px, py){
  if(!h){ tip.style.display = "none"; return; }
  var s = sec(), t = "";
  if(h.col != null && !h.m){
    var c = s.columns[h.col];
    t = '<b>수직재</b>  X '+f1(c.x)+' / Y '+f1(c.y)+'<br>'+esc(c.comp)+'<br>바닥 '+f1(c.z0)+' · 높이 '+f1(c.height)+
        ((c.issues||[]).length ? '<br><span class="warn">※ '+c.issues.map(esc).join('<br>※ ')+'</span>' : '');
  } else {
    var m = h.m, k = clsOf(m);
    t = '<span class="dot" style="background:'+CLS[k].c+'"></span><b>'+CLS[k].n+'</b>  길이 '+f1(m.len)+
        (m.part ? ' <span class="mut">(토막 · 원 부재 '+f0(m.part)+')</span>' : '')+
        (m.id ? '<br>부재 번호 '+m.id : '')+
        '<br>('+f0(m.a[0])+', '+f0(m.a[1])+', '+f0(m.a[2])+') → ('+f0(m.b[0])+', '+f0(m.b[1])+', '+f0(m.b[2])+')';
    if(m.col != null && s.columns[m.col]) t += '<br><span class="mut">'+esc(s.columns[m.col].comp)+'</span>';
  }
  tip.innerHTML = t; tip.style.display = "block";
  var x = px + 14, y = py + 14;
  if(x + tip.offsetWidth > W - 4) x = px - tip.offsetWidth - 10;
  if(y + tip.offsetHeight > H - 4) y = py - tip.offsetHeight - 10;
  tip.style.left = x + "px"; tip.style.top = y + "px";
}
function evPos(e){ var r = cv.getBoundingClientRect(); return [e.clientX - r.left, e.clientY - r.top]; }

cv.addEventListener("mousedown", function(e){
  var p = evPos(e), c0 = (S.view === "3d") ? null : cam();
  S.drag = {x:p[0], y:p[1], moved:false, cam: c0 ? {s:c0.s, cu:c0.cu, cv:c0.cv} : null,
            yaw:S.rot.yaw, pitch:S.rot.pitch};
  cv.style.cursor = "grabbing";
});
window.addEventListener("mouseup", function(e){
  if(!S.drag) return;
  var d = S.drag; S.drag = null; cv.style.cursor = "grab";
  if(!d.moved){
    var p = evPos(e), h = hitTest(p[0], p[1]);
    if(h && h.col != null && !h.m) pickCol(h.col);
    else if(h && h.m && h.m.col != null) pickCol(h.m.col);
  }
});
cv.addEventListener("mousemove", function(e){
  var p = evPos(e);
  if(S.drag){
    var dx = p[0] - S.drag.x, dy = p[1] - S.drag.y;
    if(Math.abs(dx) + Math.abs(dy) > 3) S.drag.moved = true;
    if(!S.drag.moved) return;
    if(S.view === "3d"){
      S.rot.yaw = S.drag.yaw + dx * 0.01;
      S.rot.pitch = Math.max(-1.5, Math.min(1.5, S.drag.pitch + dy * 0.01));
    } else {
      var c = cam();
      c.cu = S.drag.cam.cu - dx / c.s; c.cv = S.drag.cam.cv + dy / c.s;
    }
    tip.style.display = "none"; draw(); return;
  }
  showTip(hitTest(p[0], p[1]), p[0], p[1]);
});
cv.addEventListener("mouseleave", function(){ tip.style.display = "none"; });
cv.addEventListener("wheel", function(e){
  e.preventDefault();
  var k = e.deltaY < 0 ? 1.18 : 1/1.18;
  if(S.view === "3d"){ S.rot.zoom = Math.max(0.2, Math.min(20, S.rot.zoom * k)); draw(); return; }
  var p = evPos(e), c = cam(), w = toW(p[0], p[1]);
  c.s *= k;
  c.cu = w[0] - (p[0] - W/2) / c.s; c.cv = w[1] + (p[1] - H/2) / c.s;
  draw();
}, {passive:false});
cv.addEventListener("dblclick", function(){ S.cam[S.view] = null; draw(); });
window.addEventListener("keydown", function(e){
  var t = e.target && e.target.tagName; if(t === "SELECT" || t === "INPUT") return;
  var k = e.key || "";
  if(k === "f" || k === "F"){ S.cam[S.view] = null; if(S.view === "3d") S.rot = {yaw:-0.75, pitch:0.55, zoom:1}; draw(); }
  else if(k === "1") setView("plan"); else if(k === "2") setView("aa"); else if(k === "3") setView("bb"); else if(k === "4") setView("3d");
  else if((k === "ArrowLeft" || k === "Left") && (S.view === "aa" || S.view === "bb")) stepCut(-1);
  else if((k === "ArrowRight" || k === "Right") && (S.view === "aa" || S.view === "bb")) stepCut(1);
  else if(k === "ArrowUp" || k === "Up"){ if(S.sec > 0){ selectSec(S.sec - 1); e.preventDefault(); } }
  else if(k === "ArrowDown" || k === "Down"){ if(S.sec < DATA.sections.length - 1){ selectSec(S.sec + 1); e.preventDefault(); } }
});

var tabs = $("tabs").getElementsByClassName("tab");
for(var ti = 0; ti < tabs.length; ti++) tabs[ti].onclick = function(){ setView(this.getAttribute("data-v")); };
window.addEventListener("resize", resize);

// ---------------------------------------------------------------- 시작
$("site").textContent = [DATA.site1, DATA.site2, DATA.region].filter(function(v){ return v; }).join("  ·  ");
$("made").textContent = DATA.made ? ("생성 " + DATA.made + " · 실행 전 검토용 (엑셀·ZWCAD·MIDAS 는 안 건드림)") : "";
var _sel = DATA.sections; S.sec = 0;
for(var si = 0; si < _sel.length; si++){ if(_sel[si].status !== "ok"){ S.sec = si; break; } }
var _origSelect = selectSec;
selectSec = function(i){ C3 = null; _origSelect(i); };
// ---------------------------------------------------------------- UI 2단계: 명령창 / 상태바
var VIEWN = {plan:"평면", aa:"A-A 단면", bb:"B-B 단면", "3d":"3D"};
function cmdLog(t){
  var el = $("cmdlog"); if(!el) return;
  var d = document.createElement("div"); d.textContent = t; el.appendChild(d);
  while(el.childNodes.length > 200) el.removeChild(el.firstChild);
  el.scrollTop = el.scrollHeight;
}
function statusBar(){
  var n = {ok:0, warn:0, bad:0};
  (DATA.sections||[]).forEach(function(s){ n[s.status||"ok"] = (n[s.status||"ok"]||0) + 1; });
  var s = sec();
  $("status").innerHTML = '<span>'+(s ? (s.idx+' / '+DATA.sections.length+' 단면  ·  '+esc(s.mode)+
      (s.columns && s.columns.length ? ('  ·  동바리 '+f0(s.hmin)+' ~ '+f0(s.hmax)) : '')) : '')+'</span>'+
    '<span class="sp"></span>'+
    '<span class="chip"><i style="background:var(--ok)"></i>정상 '+n.ok+'</span>'+
    '<span class="chip"><i style="background:var(--warn)"></i>확인 필요 '+n.warn+'</span>'+
    '<span class="chip"><i style="background:var(--bad)"></i>오류 '+n.bad+'</span>'+
    '<span class="chip" style="color:var(--dim)">'+VIEWN[S.view]+'</span>';
}
var _selUI = selectSec;
selectSec = function(i){
  _selUI(i);
  var s = sec();
  if(s){
    var iss = (s.n_issue_cols||0) + (s.n_warn_msgs||0);
    cmdLog(s.idx+'번 단면 · '+s.mode+(s.wall?' · 벽연결':'')+' · '+STATUS[s.status||"ok"]+
           (s.columns && s.columns.length ? (' · 동바리 '+f0(s.hmin)+' ~ '+f0(s.hmax)+' · 수직재 '+s.columns.length+'본') : ' · 배치 없음')+
           (iss ? (' · 확인 '+iss+'건') : ''));
  }
  statusBar();
};
var _viewUI = setView;
setView = function(v){ _viewUI(v); try{ statusBar(); }catch(e){} };
cmdLog("동바리 배치 검토 - 단면 " + (DATA.sections||[]).length + "개 · 실행 전 검토용 (엑셀·ZWCAD·MIDAS 는 안 건드림)");
setView("plan");
selectSec(S.sec);
resize();
window.__REVIEW_READY__ = true;
})();
</script>
</body>
</html>
'''


def show_integrated_dialog(total_qty, bigo_list, title="", on_apply=None):
    result = {"ok": False, "danmyun": [], "dongbari": [], "region": "", "site1": "", "site2": ""}

    # AI가 스캔한 title을 단어 단위로 분리해 현장명1/2 기본값으로 사용.
    # AI 스캔을 안 했거나 실패하면 title=""이므로 빈 칸으로 시작, 유저가 직접 입력.
    words = title.split() if title else []
    if len(words) <= 2:
        default_site1 = ""
        default_site2 = title
    else:
        default_site1 = " ".join(words[:-2])
        default_site2 = " ".join(words[-2:])

    dialog = tk.Toplevel()
    dialog.grab_set()
    dialog.title(u"\ud1b5\ud569 \uc785\ub825 \ucc3d")
    dialog.resizable(True, True)
    dialog.config(bg=DK_BG)

    # ttk 다크 스타일
    style = ttk.Style(dialog)
    style.theme_use('clam')
    # 탭 = ZWCAD 문서 탭 모양
    style.configure('TNotebook', background=CAD["tab"], borderwidth=0, tabmargins=[0, 3, 0, 0],
                    bordercolor=CAD["toolbd"], lightcolor=CAD["tab"], darkcolor=CAD["tab"])
    style.configure('TNotebook.Tab', background=CAD["tab"], foreground=DK_FG,
                    padding=[14,4], font=('\ub9d1\uc740 \uace0\ub515',9), borderwidth=0,
                    bordercolor=CAD["tab"], lightcolor=CAD["tab"], darkcolor=CAD["tab"])
    style.map('TNotebook.Tab',
              background=[('selected', CAD["tabon"]), ('active', CAD["hover"])],
              foreground=[('selected', "#ffffff")],
              font=[('selected', ('\ub9d1\uc740 \uace0\ub515',9,'bold'))])
    style.configure('TFrame', background=DK_BG2)
    style.configure('TCombobox', fieldbackground=DK_BG3, background=DK_BG3,
                    foreground=DK_GREEN, arrowcolor=DK_FG)
    style.map('TCombobox', fieldbackground=[('readonly', DK_BG3)],
              foreground=[('readonly', DK_GREEN)])

    # ── UI 1단계: ZWCAD 화면 구성 (메뉴바 / 툴바 / 명령창 / 상태바) ──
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
    tk.Label(_sb, text=(u"투명도  Alt + 휠  ·  원래대로 Alt + 휠 클릭" if OPH_WHEEL
                        else u"투명도  Ctrl+Alt+Z / X  ·  원래대로 Ctrl+Alt+A"), bg=CAD["status"],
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
    dark_label(site_frame, text=u"\ud604\uc7a5\uba851", width=8,
               font=('\ub9d1\uc740 \uace0\ub515',9,'bold')).pack(side=tk.LEFT, padx=8)
    site1_var = tk.StringVar(value=default_site1)
    dark_entry(site_frame, textvariable=site1_var, width=22).pack(side=tk.LEFT, padx=5, pady=5)
    dark_label(site_frame, text=u"\ud604\uc7a5\uba852", width=8,
               font=('\ub9d1\uc740 \uace0\ub515',9,'bold')).pack(side=tk.LEFT, padx=8)
    site2_var = tk.StringVar(value=default_site2)
    dark_entry(site_frame, textvariable=site2_var, width=22).pack(side=tk.LEFT, padx=5, pady=5)

    # 지역 (툴바 2 줄)
    region_frame = tk.Frame(_t2, bg=CAD["tool"], bd=0)
    region_frame.pack(side=tk.LEFT)
    dark_label(region_frame, text=u"\uc9c0\uc5ed", width=8,
               font=('\ub9d1\uc740 \uace0\ub515',9,'bold')).pack(side=tk.LEFT, padx=8)
    region_var = tk.StringVar()
    dark_entry(region_frame, textvariable=region_var, width=30).pack(side=tk.LEFT, padx=5, pady=5)

    # ── 요약 통계 카드 (총 단면 / 보 있는 단면 / 데크 단면 / 계단실 단면) ──
    # 각 카드의 값은 아래 단면 루프에서 만들어지는 has_v/bv(데크)/stair_v
    # 체크박스 상태를 실시간으로 합산해 표시한다 (체크박스 변경 시 자동 갱신).
    has_v_list = []; bv_list = []; stair_v_list = []
    total_stat_var = tk.StringVar(value=str(total_qty))
    beam_stat_var  = tk.StringVar(value="0")
    deck_stat_var  = tk.StringVar(value="0")
    stair_stat_var = tk.StringVar(value="0")

    def update_stats(*args):
        beam_stat_var.set(str(sum(1 for v in has_v_list if v.get())))
        deck_stat_var.set(str(sum(1 for v in bv_list if v.get())))
        stair_stat_var.set(str(sum(1 for v in stair_v_list if v.get())))

    def _rounded_rect(canvas, x1, y1, x2, y2, radius, **kwargs):
        points = [
            x1+radius, y1,  x2-radius, y1,  x2, y1,
            x2, y1+radius,  x2, y2-radius,  x2, y2,
            x2-radius, y2,  x1+radius, y2,  x1, y2,
            x1, y2-radius,  x1, y1+radius,  x1, y1,
        ]
        return canvas.create_polygon(points, smooth=True, **kwargs)

    _STAT_FONT = "\ub9d1\uc740 \uace0\ub515"   # \ub9d1\uc740 \uace0\ub515(Malgun Gothic) - \ucc38\uace0 \uc774\ubbf8\uc9c0\uc640 \uac00\uae4c\uc6b4 \uae54\ub054\ud55c \uc0b0\uc138\ub9ac\ud504
    _STAT_W, _STAT_H = 150, 66

    def _make_stat_card(parent, label_text, value_var, bg, fg_val, fg_label):
        cv = tk.Canvas(parent, width=_STAT_W, height=_STAT_H, bg=DK_BG, highlightthickness=0)
        _rounded_rect(cv, 1, 1, _STAT_W-1, _STAT_H-1, 14, fill=bg, outline=bg)
        cv.create_text(16, 20, text=label_text, fill=fg_label,
                        font=(_STAT_FONT, 9), anchor='w')
        val_id = cv.create_text(16, 44, text=value_var.get(), fill=fg_val,
                                font=(_STAT_FONT, 19, 'bold'), anchor='w')
        def _sync_val(*a):
            cv.itemconfig(val_id, text=value_var.get())
        value_var.trace_add('write', _sync_val)
        return cv

    # 예전 색 카드 대신 상태바에 개수 표시 (카드는 만들되 화면에 안 붙임)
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
    _card1 = _make_stat_card(stat_frame, u"\ucd1d \ub2e8\uba74", total_stat_var,
                             "#0C447C", "#E6F1FB", "#B5D4F4")
    _card2 = _make_stat_card(stat_frame, u"\ubcf4 \uc788\ub294 \ub2e8\uba74", beam_stat_var,
                             "#0F6E56", "#E1F5EE", "#9FE1CB")
    _card3 = _make_stat_card(stat_frame, u"\ub370\ud06c \ub2e8\uba74", deck_stat_var,
                             "#712B13", "#FAECE7", "#F0997B")
    _card4 = _make_stat_card(stat_frame, u"\uacc4\ub2e8\uc2e4 \ub2e8\uba74", stair_stat_var,
                             "#3C3489", "#EEEDFE", "#AFA9EC")
    for _c in (_card1, _card2, _card3, _card4):
        _c.pack(side=tk.LEFT, padx=(0,8))

    notebook = ttk.Notebook(dialog)
    notebook.pack(fill='both', expand=True, padx=0, pady=0)

    # 탭1: 단면정보
    tab1_page = tk.Frame(notebook, bg=DK_BG2)
    notebook.add(tab1_page, text=u'  \ub2e8\uba74\uc815\ubcf4  ')
    # 이후 위젯은 스크롤되는 내부 프레임에 배치한다.
    # (notebook.select() 에는 tab1_page 를 써야 한다)
    tab1 = make_scrollable(tab1_page)
    # 헤더 정의만 해두고, 실제 라벨은 단면마다 반복해서 그린다.
    # (단면이 여러 개일 때 아래로 내려가도 어느 칸인지 바로 보이도록)
    _T1_A = [(u'단면',6),(u'슬래브(mm)',12),(u'보폭1(mm)',13),(u'보폭2(mm)',13),(u'층고(mm)',12)]
    _T1_B = [(u'데크',6),(u'데크지간(mm)',12),(u'분할(슬)',7),(u'분할높이(슬,mm)',13),
             (u'분할(보)',7),(u'분할높이(보,mm)',13),(u'비고',22)]

    # 탭2: 삼단면정보
    tab2 = tk.Frame(notebook, bg=DK_BG2)
    notebook.add(tab2, text=u'  \uc0bc\ub2e8\uba74\uc815\ubcf4  ')
    sam_header_frame = tk.Frame(tab2, bg=DK_BG2)
    sam_header_frame.grid(row=0, column=0, columnspan=6, sticky='ew', padx=4, pady=2)
    for col,(txt,w,fg) in enumerate([(u'\ub2e8\uba74',6,DK_FG),(u'\uc2acX(ea)',10,DK_ACCENT),(u'\uc2acY(ea)',10,DK_ACCENT),(u'\ubcf4X(ea)',10,DK_ORANGE),(u'\ubcf4Y(ea)',10,DK_ORANGE)]):
        dark_label(tab2,text=txt,width=w,font=('\ub9d1\uc740 \uace0\ub515',9,'bold'),fg=fg).grid(row=1,column=col,padx=4,pady=4)

    # 탭3: 동바리정보
    tab3_page = tk.Frame(notebook, bg=DK_BG2)
    notebook.add(tab3_page, text=u'  \ub3d9\ubc14\ub9ac\uc815\ubcf4  ')
    tab3 = make_scrollable(tab3_page)
    # 헤더 정의만 해두고, 실제 라벨은 단면마다 반복해서 그린다.
    _T3_A = [(u'단면',5),(u'LS(mm)',9),(u'HL(mm)',8),(u'YS(mm)',9),(u'HY(mm)',8),
             (u'보유무',6),(u'RS(mm)',9),(u'보폭(mm)',9),(u'보높이(mm)',10),
             (u'gap(좌)',9),(u'gap(우)',9),(u'잭(mm)',8),(u'도면읽기',9)]
    # 2행 헤더 (읽기 버튼 열 8·9 는 버튼 자체에 이름이 있어 생략)
    _T3_B = [(0,u'유헤드(슬)',12),(2,u'유헤드(보)',9),(3,u'계단실',6),
             (4,u'R(mm)',7),(5,u'T(mm)',7),(6,u'단수N',7),(7,u'LR/RL',7),
             (10,u'C-C좌측',8),(11,u'하부경사',8),(12,u'하부읽기',9),
             (13,u'C-C위치',9),(14,u'중간재',8)]
    # 3행 헤더 (상부 경사) — 하부는 평탄하고 상부만 기우는 단면
    _T3_C = [(0,u'상부경사',8),(1,u'낙차(mm)',9),(2,u'높은쪽(L/R)',10),
             (3,u'상부읽기',9)]
    def _make_toggle(_hv, _dv, _rws, _bwv, _bhv, _bgv, _t1_bo1, _t1_bo2):
        def toggle():
            _active = _hv.get() or _dv.get()
            _state = tk.NORMAL if _active else tk.DISABLED
            for w in _rws: w.config(state=_state)
            if _active:
                if _t1_bo1.get().strip(): _bwv.set(_t1_bo1.get().strip())
                if _t1_bo2.get().strip(): _bhv.set(_t1_bo2.get().strip())
            # 데크 체크 시 beam_gap 기본값 1219 (아직 비어있을 때만; 사용자가
            # 이미 914 등으로 바꿔놨으면 덮어쓰지 않음). 데크는 1219/914 중 선택 가능.
            if _dv.get() and not _bgv.get().strip():
                _bgv.set("1219")
        return toggle

    def _make_sync(_bwv, _bhv, _hv, _t1_bo1, _t1_bo2):
        def sync_bw(*args):
            if _hv.get() and _t1_bo1.get().strip(): _bwv.set(_t1_bo1.get().strip())
        def sync_bh(*args):
            if _hv.get() and _t1_bo2.get().strip(): _bhv.set(_t1_bo2.get().strip())
        return sync_bw, sync_bh

    entries_tab1=[]; entries_tab2=[]; entries_tab3=[]
    # 단면별 계단 프로파일 보관 ({"aa": prof, "bb": prof})
    stair_profiles = [dict() for _ in range(total_qty)]
    # C-C 도면에서 왼쪽에 오는 플라이트 ("AA" 또는 "BB") — 단면별 선택
    cc_side_vars = [tk.StringVar(value="AA") for _ in range(total_qty)]
    # C-C 절단 위치: 빈칸=계단참 중앙(자동), 숫자=그 X(mm), H=동바리 최고 지점
    cc_x_vars = [tk.StringVar(value="") for _ in range(total_qty)]
    # 하부 경사 프로파일 보관 (단면별)
    slope_profiles = [dict() for _ in range(total_qty)]
    # 벽연결재 설정 보관 (단면별). {"on":bool, "faces":{...}, "dist":str, "zmulti":bool}
    wt_boxes = [dict() for _ in range(total_qty)]
    # 계단실+보 입력 보관 (단면별). {"on":bool, "aa":prof, "bb":prof, 그 외 입력값}
    sb_boxes = [dict() for _ in range(total_qty)]
    # 상부 경사 입력 보관 (단면별). entries_tab3 튜플을 늘리면 미리보기/자동계산의
    # 언패킹이 전부 깨지므로, cc_side_vars 처럼 별도 리스트로 둔다.
    # {"on":BooleanVar, "drop":StringVar, "dir":StringVar}
    upslope_vars = [dict() for _ in range(total_qty)]
    # 단면별 상태 배경색을 입힐 위젯들 (번호 라벨 + 헤더 3줄)
    tab3_status_cells = [[] for _ in range(total_qty)]
    # 단면별 바탕 프레임 (칸 전체를 채우는 배경)
    tab3_status_bg = [None] * total_qty
    # 행 범위로 찾아낸 위젯 캐시 (처음 색칠할 때 한 번만 훑는다)
    tab3_status_scan = [None] * total_qty

    for i in range(total_qty):
        row=i+2; n=i+1  # tab2는 row=1이 헤더, row=2부터 데이터
        # 탭1/탭3 구조: 단면마다 [1행 헤더 / 1행 값 / 2행 헤더 / 2행 값 / 구분선]
        _r0  = i * 7         # 1행 헤더
        _r1  = _r0 + 1       # 1행 값 (기본 정보)
        _rh2 = _r0 + 2       # 2행 헤더
        _r2  = _r0 + 3       # 2행 값 (부가 정보)
        _rh3 = _r0 + 4       # 3행 헤더 (탭3 전용 — 상부 경사)
        _r3  = _r0 + 5       # 3행 값
        _rsep = _r0 + 6      # 구분선

        _HF = ('맑은 고딕', 9, 'bold')
        for _c, (_t, _w) in enumerate(_T1_A):
            dark_label(tab1, text=_t, width=_w, font=_HF,
                       fg=DK_ACCENT).grid(row=_r0, column=_c, padx=4, pady=(5, 0))
        for _c, (_t, _w) in enumerate(_T1_B):
            dark_label(tab1, text=_t, width=_w, font=_HF,
                       fg="#8ab4d8").grid(row=_rh2, column=_c, padx=4, pady=(4, 0))
        # 단면 칸 전체를 채우는 바탕. lower() 로 맨 아래에 두면 나머지 위젯이
        # 그대로 위에 그려진다. 여백까지 칠해져야 띠가 안 끊긴다.
        _bgf = tk.Frame(tab3, bg=DK_BG2)
        _bgf.grid(row=_r0, column=0, rowspan=6, columnspan=15, sticky="nsew")
        _bgf.lower()
        tab3_status_bg[i] = _bgf
        for _c, (_t, _w) in enumerate(_T3_A):
            _lb = dark_label(tab3, text=_t, width=_w, font=_HF, fg=DK_ACCENT)
            _lb.grid(row=_r0, column=_c, padx=3, pady=(5, 0))
            tab3_status_cells[i].append(_lb)
        for _c, _t, _w in _T3_B:
            _lb = dark_label(tab3, text=_t, width=_w, font=_HF, fg="#8ab4d8")
            _lb.grid(row=_rh2, column=_c, padx=3, pady=(4, 0))
            tab3_status_cells[i].append(_lb)
        for _c, _t, _w in _T3_C:
            _lb = dark_label(tab3, text=_t, width=_w, font=_HF, fg="#c8a8e8")
            _lb.grid(row=_rh3, column=_c, padx=3, pady=(4, 0))
            tab3_status_cells[i].append(_lb)

        # \ud0ed1
        n_label_tab1 = dark_label(tab1,text=u"{0}\ubc88".format(n),width=6)
        n_label_tab1.grid(row=_r1,column=0,padx=4,pady=2)
        sv=[tk.StringVar() for _ in range(4)]; bv=tk.BooleanVar()
        t1_entries=[]
        for col,var in enumerate(sv):
            e=dark_entry(tab1,textvariable=var,width=[12,13,13,12][col])
            e.grid(row=_r1,column=col+1,padx=4,pady=2)
            t1_entries.append(e)
        deck_span_v = tk.StringVar()
        deck_span_e = dark_entry(tab1,textvariable=deck_span_v,width=12,state=tk.DISABLED)
        deck_span_e.grid(row=_r2,column=1,padx=4,pady=2)
        def _make_deck_toggle(_bv,_e):
            def toggle():
                _e.config(state=tk.NORMAL if _bv.get() else tk.DISABLED)
            return toggle
        dark_check(tab1,variable=bv,command=_make_deck_toggle(bv,deck_span_e)).grid(row=_r2,column=0,padx=4,pady=2)

        # 분할타설(슬래브/보) — Excel의 Cells(row,99)=여부, Cells(row,100)=분할높이(mm)에
        # 직접 대응. 슬래브행과 보행 각각 독립적으로 분할타설 여부/높이를 가짐.
        split_slab_v = tk.BooleanVar(value=False)
        split_slab_h_v = tk.StringVar()
        split_slab_h_e = dark_entry(tab1,textvariable=split_slab_h_v,width=13,state=tk.DISABLED)
        def _make_split_toggle(_bv,_e):
            def toggle():
                _e.config(state=tk.NORMAL if _bv.get() else tk.DISABLED)
            return toggle
        dark_check(tab1,variable=split_slab_v,command=_make_split_toggle(split_slab_v,split_slab_h_e)).grid(row=_r2,column=2,padx=4,pady=2)
        split_slab_h_e.grid(row=_r2,column=3,padx=4,pady=2)

        split_beam_v = tk.BooleanVar(value=False)
        split_beam_h_v = tk.StringVar()
        split_beam_h_e = dark_entry(tab1,textvariable=split_beam_h_v,width=13,state=tk.DISABLED)
        dark_check(tab1,variable=split_beam_v,command=_make_split_toggle(split_beam_v,split_beam_h_e)).grid(row=_r2,column=4,padx=4,pady=2)
        split_beam_h_e.grid(row=_r2,column=5,padx=4,pady=2)

        bigo_v = tk.StringVar(value=bigo_list[i] if i < len(bigo_list) else u"")
        dark_entry(tab1,textvariable=bigo_v,width=22).grid(row=_r2,column=6,padx=4,pady=2)
        tk.Frame(tab1,bg=DK_BORDER,height=1).grid(row=_rsep,column=0,columnspan=8,
                                                  sticky='ew',padx=4,pady=(4,4))
        entries_tab1.append((*sv,bv,deck_span_v,bigo_v,split_slab_v,split_slab_h_v,split_beam_v,split_beam_h_v))

        # \ud0ed2
        dark_label(tab2,text=u"{0}\ubc88".format(n),width=6).grid(row=row,column=0,padx=4,pady=2)
        sv2=[tk.StringVar() for _ in range(4)]
        for col,var in enumerate(sv2):
            dark_entry(tab2,textvariable=var,width=10).grid(row=row,column=col+1,padx=4,pady=2)
        entries_tab2.append(tuple(sv2))

        # \ud0ed3
        n_label_tab3 = dark_label(tab3,text=u"{0}\ubc88".format(n),width=5)
        n_label_tab3.grid(row=_r1,column=0,padx=3,pady=2)
        tab3_status_cells[i].append(n_label_tab3)
        ls_v=tk.StringVar(); hl_v=tk.StringVar(value="1219")
        ys_v=tk.StringVar(); hy_v=tk.StringVar(value="914")
        has_v=tk.BooleanVar(value=False)
        rs_v=tk.StringVar(); bw_v=tk.StringVar(value="500")
        bh_v=tk.StringVar(value="800"); bg_v=tk.StringVar(value="305"); jack_v=tk.StringVar(value="350")

        dark_entry(tab3,textvariable=ls_v,width=9).grid(row=_r1,column=1,padx=3,pady=2)
        dark_entry(tab3,textvariable=hl_v,width=8).grid(row=_r1,column=2,padx=3,pady=2)
        dark_entry(tab3,textvariable=ys_v,width=9).grid(row=_r1,column=3,padx=3,pady=2)
        dark_entry(tab3,textvariable=hy_v,width=8).grid(row=_r1,column=4,padx=3,pady=2)

        rs_e=dark_entry(tab3,textvariable=rs_v,width=9,state=tk.DISABLED)
        bw_e=dark_entry(tab3,textvariable=bw_v,width=9,state=tk.DISABLED)
        bh_e=dark_entry(tab3,textvariable=bh_v,width=10,state=tk.DISABLED)
        bg_e=dark_entry(tab3,textvariable=bg_v,width=9,state=tk.DISABLED)
        # 우측 gap — 비우면 좌측과 동일하게 쓴다
        bgr_v=tk.StringVar(value="305")
        bgr_e=dark_entry(tab3,textvariable=bgr_v,width=9,state=tk.DISABLED)
        beam_entries=[rs_e,bw_e,bh_e,bg_e,bgr_e]

        tab1_bo1_v = sv[1]   # 탭1 보폭1
        tab1_bo2_v = sv[2]   # 탭1 보높이

        _beam_toggle = _make_toggle(has_v, bv, beam_entries, bw_v, bh_v, bg_v,
                                    tab1_bo1_v, tab1_bo2_v)
        cb=dark_check(tab3, variable=has_v, command=_beam_toggle)
        cb.grid(row=_r1,column=5,padx=3,pady=2)
        rs_e.grid(row=_r1,column=6,padx=3,pady=2)
        bw_e.grid(row=_r1,column=7,padx=3,pady=2)
        bh_e.grid(row=_r1,column=8,padx=3,pady=2)
        bg_e.grid(row=_r1,column=9,padx=3,pady=2)
        bgr_e.grid(row=_r1,column=10,padx=3,pady=2)
        jack_e=dark_entry(tab3,textvariable=jack_v,width=8)
        jack_e.grid(row=_r1,column=11,padx=3,pady=2)

        # ── 도면읽기 (일반 단면) ──
        # A-A 베이스 / 평면도를 드래그 선택하면 치수를 자동 기입한다.
        def _make_read_section(_ls, _rs, _bw, _bh, _hasv, _t1_slab, _t1_bo1,
                               _t1_bo2, _t1_h, _slopebox=None):
            def on_click():
                # 하부 경사를 이미 읽었다면 그 꺾임점 X 를 단면읽기의 X 후보에서
                # 제외한다(경사 3개 이상이면 보 있음으로 오판되기 때문).
                _ex = None
                _p = _slopebox.get("p") if _slopebox else None
                if _p:
                    _ex = []
                    for _sa, _sya, _sb, _syb in _p["seg"]:
                        _ex.append(_sa); _ex.append(_sb)
                geo = read_section_geometry_from_cad(exclude_xs=_ex)
                if geo is None:
                    return
                _ls.set("{0:.0f}".format(geo["ls"]))
                _t1_slab.set("{0:.0f}".format(geo["st"]))
                _t1_h.set("{0:.0f}".format(geo["h"]))
                if geo["has_beam"]:
                    _rs.set("{0:.0f}".format(geo["rs"]))
                    _bw.set("{0:.0f}".format(geo["beam_w"]))
                    _bh.set("{0:.0f}".format(geo["beam_h"]))
                    # 탭1 보폭1/보폭2 를 채우면 보유무 체크박스가 자동으로 켜진다
                    _t1_bo1.set("{0:.0f}".format(geo["beam_w"]))
                    _t1_bo2.set("{0:.0f}".format(geo["beam_h"]))
                else:
                    _t1_bo1.set(""); _t1_bo2.set("")
                    _rs.set("0")
                    _hasv.set(False)
                _note = u""
                if geo.get("note"):
                    _note = u"\n\n" + geo["note"]
                if _ex:
                    _note = u"\n\n(하부 경사 꺾임점 {0}개 제외하고 판정)".format(
                        len(set(int(round(v)) for v in _ex)))
                elif geo["has_beam"] and geo.get("n_x", 0) >= 4:
                    _note = (u"\n\n※ 하부 경사 단면이라면 [하부읽기] 를 먼저 하고 "
                             u"다시 읽어주세요.\n"
                             u"경사 꺾임점이 보로 오인될 수 있습니다.")
                messagebox.showinfo(
                    u"단면읽기 완료",
                    u"보 {0} / LS {1:.0f} / RS {2:.0f} / 보폭 {3:.0f} / "
                    u"보높이 {4:.0f} / 층고 {5:.0f} / 슬래브 {6:.0f}{7}".format(
                        u"있음" if geo["has_beam"] else u"없음",
                        geo["ls"], geo["rs"], geo["beam_w"], geo["beam_h"],
                        geo["h"], geo["st"], _note))
            return on_click

        _sec_click = _make_read_section(ls_v, rs_v, bw_v, bh_v, has_v,
                                        sv[0], sv[1], sv[2], sv[3],
                                        slope_profiles[i])
        sec_read_btn = dark_button(
            tab3, text=u"단면읽기",
            command=_sec_click,
            width=9, color="#2ea86e")
        sec_read_btn.grid(row=_r1, column=12, padx=3, pady=2)

        def _make_read_plan(_ys, _ls):
            def on_click():
                val = read_plan_ys_from_cad(ls_hint=_ls.get().strip() or None)
                if val is None:
                    return
                _ys.set("{0:.0f}".format(val))
                _pn = PLAN_READ_LAST_NOTE
                messagebox.showinfo(u"평면읽기 완료", u"YS {0:.0f}{1}".format(
                    val, (u"\n\n" + _pn) if _pn else u""))
            return on_click

        plan_read_btn = dark_button(
            tab3, text=u"평면읽기",
            command=_make_read_plan(ys_v, ls_v),
            width=9, color="#2e7ea8")
        plan_read_btn.grid(row=_r1, column=13, padx=3, pady=2)
        # 탭1 데크 체크박스(bv)가 바뀔 때도 beam 입력칸 활성화/beam_gap 기본값 반영
        bv.trace_add("write", lambda *a, _t=_beam_toggle: _t())

        # 계단실 모드 입력
        stair_v  = tk.BooleanVar(value=False)
        stair_R_v = tk.StringVar(value="175")
        stair_T_v = tk.StringVar(value="260")
        stair_N_v = tk.StringVar(value="10")
        stair_dir_v = tk.StringVar(value="LR")
        stair_center_v = tk.StringVar(value="305")   # Y방향 중간 수평재
        stair_aa_offset_v = tk.StringVar(value="0")  # A-A 오프셋(mm) - 도면읽기로 자동계산되거나 직접입력
        stair_bb_offset_v = tk.StringVar(value="0")  # B-B 오프셋(mm) - 동일
        stair_R_e = dark_entry(tab3, textvariable=stair_R_v, width=7, state=tk.DISABLED)
        stair_T_e = dark_entry(tab3, textvariable=stair_T_v, width=7, state=tk.DISABLED)
        stair_N_e = dark_entry(tab3, textvariable=stair_N_v, width=7, state=tk.DISABLED)
        stair_dir_e = dark_entry(tab3, textvariable=stair_dir_v, width=7, state=tk.DISABLED)
        stair_aa_off_e = dark_entry(tab3, textvariable=stair_aa_offset_v, width=8, state=tk.DISABLED)
        stair_bb_off_e = dark_entry(tab3, textvariable=stair_bb_offset_v, width=8, state=tk.DISABLED)
        stair_center_e = dark_entry(tab3, textvariable=stair_center_v, width=8, state=tk.DISABLED)
        stair_entries = [stair_R_e, stair_T_e, stair_N_e, stair_dir_e, stair_aa_off_e,
                         stair_bb_off_e, stair_center_e]
        def _make_stair_toggle(_sv, _entries):
            def toggle():
                s = tk.NORMAL if _sv.get() else tk.DISABLED
                for e in _entries: e.config(state=s)
            return toggle
        _stair_toggle = _make_stair_toggle(stair_v, stair_entries)
        stair_cb = dark_check(tab3, variable=stair_v, command=_stair_toggle)
        stair_cb.grid(row=_r2, column=3, padx=3, pady=2)
        stair_R_e.grid(row=_r2, column=4, padx=3, pady=2)
        stair_T_e.grid(row=_r2, column=5, padx=3, pady=2)
        stair_N_e.grid(row=_r2, column=6, padx=3, pady=2)
        stair_dir_e.grid(row=_r2, column=7, padx=3, pady=2)
        # stair_v가 프로그램적으로 바뀔 때(도면읽기 버튼 등)도 입력칸 활성화 반영
        stair_v.trace_add("write", lambda *a, _t=_stair_toggle: _t())

        # A-A 도면읽기: R/T/N/방향 계산 + 절대 Y최솟값을 클로저에 저장(B-B 오프셋 계산용)
        _aa_ymin_box = [None]
        _prof_box = stair_profiles[i]

        def _fill_from_profile(_prof, _stv, _rv, _tv, _nv, _dv, _lsv):
            """읽은 프로파일 값을 탭3 표시란에 반영(참고용). 실제 계산은 프로파일 사용."""
            if _prof.get("R"):
                _rv.set(str(_prof["R"]))
            if _prof.get("T"):
                _tv.set(str(_prof["T"]))
            if _prof.get("N"):
                _nv.set(str(_prof["N"]))
            _dv.set("LR" if _prof.get("rise_dir") == "R" else "RL")
            _lsv.set("{0:.0f}".format(_prof["width"]))
            _stv.set(True)

        def _make_read_prof(_key, _stv, _rv, _tv, _nv, _dv, _lsv, _box, _ymin_box,
                            _t1_h=None, _t1_slab=None):
            def on_click():
                prof = read_stair_profile_from_cad()
                if prof is None:
                    return
                _box[_key] = prof
                if _key == "aa":
                    _ymin_box[0] = prof["y_min"]
                    _fill_from_profile(prof, _stv, _rv, _tv, _nv, _dv, _lsv)
                else:
                    _stv.set(True)
                # 상부 슬래브선을 함께 선택했으면 층고/슬래브두께 자동 기입.
                # 층고는 그 프로파일의 최저 바닥 기준이라, 동바리가 가장 높은
                # A-A 에서만 채운다(B-B 는 프로파일에만 보관).
                if prof.get("slab_top") is not None:
                    _hh = prof["slab_top"] - prof["y_min"]
                    if _key == "aa" and _t1_h is not None:
                        _t1_h.set("{0:.0f}".format(_hh))
                    if prof.get("slab_t") and _t1_slab is not None:
                        _t1_slab.set("{0:.0f}".format(prof["slab_t"]))
                    _extra = u"\n층고 {0:.0f} / 슬래브 {1}".format(
                        _hh,
                        ("{0:.0f}".format(prof["slab_t"]) if prof.get("slab_t")
                         else u"미확인(상단만 선택)"))
                else:
                    _extra = u"\n(상부 슬래브선 미선택 - 층고는 직접 입력)"
                if prof["landing"] >= prof["width"] * 0.7:
                    _extra += (u"\n※ 계단참이 전폭의 70% 이상입니다. "
                               u"바닥 외곽선 등이 섞이지 않았는지 확인하세요.")
                messagebox.showinfo(
                    u"읽기 완료",
                    u"{0} 프로파일: 전체폭 {1:.0f} / 계단참 {2:.0f} / "
                    u"T {3} / R {4} / {5}단{6}".format(
                        _key.upper(), prof["width"], prof["landing"],
                        prof["T"], prof["R"], prof["N"], _extra))
            return on_click

        stair_read_btn = dark_button(
            tab3, text=u"A-A\uc77d\uae30",
            command=_make_read_prof("aa", stair_v, stair_R_v, stair_T_v, stair_N_v,
                                    stair_dir_v, ls_v, _prof_box, _aa_ymin_box,
                                    sv[3], sv[0]),
            width=8, color="#2ea86e")
        stair_read_btn.grid(row=_r2, column=8, padx=3, pady=2)

        # B-B 오프셋읽기: A-A와 B-B 외곽선의 실제 절대 Y좌표 차이로 두 단면의
        # 진짜 높이 오프셋을 계산(계단참 폭/플라이트별 단수가 달라도 정확).
        # true_min = 두 플라이트 중 더 낮은 쪽 → 그 플라이트의 오프셋은 0,
        # 나머지 플라이트는 (자기 y_min - true_min)만큼 위로 떠 있는 것으로 계산.
        stair_bb_off_btn = dark_button(
            tab3, text=u"B-B\uc77d\uae30",
            command=_make_read_prof("bb", stair_v, stair_R_v, stair_T_v, stair_N_v,
                                    stair_dir_v, ls_v, _prof_box, _aa_ymin_box,
                                    sv[3], sv[0]),
            width=11, color="#2e7ea8")
        stair_bb_off_btn.grid(row=_r2, column=9, padx=3, pady=2)

        # ── 계단실 + 상부 보 (별도 창) ──
        # 흔한 형상이 아니라 탭3 를 더 복잡하게 만들지 않고 창을 따로 띄운다.
        # 기존 단면읽기/계단실 경로는 전혀 건드리지 않는다.
        def _make_sb_open(_i, _parent, _tv):
            def on_click():
                show_stair_beam_dialog(_parent, _i, sb_boxes[_i], tabvars=_tv)
            return on_click

        # 창이 읽어갈 탭3/탭1 변수들. 값은 탭3 이 주인이고
        # 창은 그걸 가져다 쓰고, 적용 시 바뀜 값만 되돌려준다.
        _sb_tabvars = {"hl": hl_v, "ys": ys_v, "hy": hy_v,
                       "center": stair_center_v,
                       "beam_w": bw_v, "beam_h": bh_v,
                       "beam_gap": bg_v, "beam_gap_r": bgr_v,
                       "st": sv[0], "cc_left": cc_side_vars[i],
                       # 아래는 창이 계산해서 "써넣기만" 하는 것들.
                       # 창을 열 때 읽어가진 않는다(SB_TAB3_KEYS 에 없음).
                       "ls": ls_v, "rs": rs_v, "h": sv[3],
                       "jack_user": jack_v, "has_beam": has_v,
                       "bo1": tab1_bo1_v, "bo2": tab1_bo2_v,
                       "stair_mode": stair_v}
        # slope_v 는 이 아래에서 만들어지므로 여기서 읽으면
        # UnboundLocalError 가 난다. 만들어진 직후에 채워 넣는다.

        # 자리: _r2 는 column 14 까지 꽉 차 있다(10 = C-C좌측 버튼).
        #       _r3 는 column 3(상부읽기) 뒤가 비어 있으므로 거기에 둔다.
        sb_btn = dark_button(
            tab3, text=u"계단실+보",
            command=_make_sb_open(i, dialog, _sb_tabvars),
            width=10, color="#8a5fd6")
        sb_btn.grid(row=_r3, column=5, padx=3, pady=2)
        dark_label(tab3, text=u"계단실+보", fg="#b89aec").grid(
            row=_rh3, column=5, padx=3, pady=2)

        # ── 하부 경사 ──
        # 오프셋 입력칸은 프로파일 방식 전환 후 쓰지 않으므로 화면에서 뺀다
        # (변수는 남아 있어 기존 코드와 호환된다)
        slope_v = tk.BooleanVar(value=False)
        # 위의 _sb_tabvars 는 dict 객체라 참조로 넘어간다. 버튼을 누르는
        # 시점에는 이미 채워져 있으므로 동작은 리터럴에 넣은 것과 같다.
        _sb_tabvars["slope_mode"] = slope_v
        _slope_box = slope_profiles[i]

        def _make_slope_toggle(_sv, _stv):
            def toggle():
                if _sv.get():
                    _stv.set(False)      # 계단실과 배타적
            return toggle
        slope_cb = dark_check(tab3, variable=slope_v,
                              command=_make_slope_toggle(slope_v, stair_v))
        slope_cb.grid(row=_r2, column=11, padx=3, pady=2)

        def _make_read_slope(_sv, _stv, _box, _lsv, _hasv=None):
            def on_click():
                prof = read_slope_profile_from_cad()
                if prof is None:
                    return
                _box["p"] = prof
                # 보가 있으면 LS 는 "좌측 슬래브 길이"이고 구간 전체폭은
                # LS + 보폭 + RS 라서, 전체폭으로 덮어쓰면 배치가 어긋난다.
                # 보 없을 때(슬래브 전용 경사)만 LS 를 채운다.
                if _hasv is None or not _hasv.get():
                    _lsv.set("{0:.0f}".format(prof["width"]))
                _sv.set(True); _stv.set(False)
                messagebox.showinfo(
                    u"하부읽기 완료",
                    u"구간폭 {0:.0f} / 낙차 {1:.0f} / 수평 {2}구간 / 경사 {3}구간".format(
                        prof["width"], prof["y_max"] - prof["y_min"],
                        prof["n_flat"], prof["n_slope"]))
            return on_click
        slope_read_btn = dark_button(
            tab3, text=u"하부읽기",
            command=_make_read_slope(slope_v, stair_v, _slope_box, ls_v, has_v),
            width=9, color="#a86e2e")
        slope_read_btn.grid(row=_r2, column=12, padx=3, pady=2)

        # C-C 도면 왼쪽에 오는 플라이트 선택 (A-A ↔ B-B 토글).
        # C-C는 두 플라이트를 가로지르므로 어느 쪽이 왼쪽에 오는지에 따라
        # 단차 방향이 뒤집힌다. 도면마다 다르므로 사용자가 직접 고른다.
        _cc_side_v = cc_side_vars[i]
        _cc_btn_box = [None]
        def _make_cc_toggle(_v, _box):
            def on_click():
                _v.set("BB" if _v.get() == "AA" else "AA")
                if _box[0] is not None:
                    _box[0].config(
                        text=(u"\uc88c:A-A" if _v.get() == "AA" else u"\uc88c:B-B"))
            return on_click
        cc_side_btn = dark_button(tab3, text=u"\uc88c:A-A",
                                  command=_make_cc_toggle(_cc_side_v, _cc_btn_box),
                                  width=8, color="#7a4fa8")
        _cc_btn_box[0] = cc_side_btn
        cc_side_btn.grid(row=_r2, column=10, padx=3, pady=2)
        # C-C 절단 위치: 빈칸이면 계단참 중앙, 숫자면 그 X(mm), H 면 동바리 최고
        dark_entry(tab3, textvariable=cc_x_vars[i], width=9).grid(
            row=_r2, column=13, padx=3, pady=2)
        stair_center_e.grid(row=_r2, column=14, padx=3, pady=2)
        # ── 상부 경사 (하부 평탄 / 상부만 경사) ──
        # 직선 1구간 가정. 낙차와 높은 쪽만 있으면 위치별 목표 레벨이 나온다.
        #   target(x) = (층고 - 슬래브두께 - 187) - 낙차 * r(x)
        # 바닥이 평탄하므로 잭은 전 구간 공통이고, 경사는 P17 개수 + 상부재 +
        # 유헤드(280~450) 로 흡수한다. 꺾인 경사는 뒤에 [상부읽기] 로 확장한다.
        _ups = upslope_vars[i]
        _ups["on"]   = tk.BooleanVar(value=False)
        _ups["drop"] = tk.StringVar(value="")
        _ups["dir"]  = tk.StringVar(value="R")
        ups_drop_e = dark_entry(tab3, textvariable=_ups["drop"], width=9,
                                state=tk.DISABLED)
        ups_dir_e  = dark_entry(tab3, textvariable=_ups["dir"], width=10,
                                state=tk.DISABLED)

        def _make_ups_toggle(_uv, _stv, _slv, _es):
            def toggle():
                on = _uv.get()
                if on:
                    _stv.set(False)      # 계단실과 배타
                    _slv.set(False)      # 하부 경사와 배타
                for _e in _es:
                    _e.config(state=tk.NORMAL if on else tk.DISABLED)
            return toggle
        _ups_toggle = _make_ups_toggle(_ups["on"], stair_v, slope_v,
                                       [ups_drop_e, ups_dir_e])
        ups_cb = dark_check(tab3, variable=_ups["on"], command=_ups_toggle)
        ups_cb.grid(row=_r3, column=0, padx=3, pady=2)
        ups_drop_e.grid(row=_r3, column=1, padx=3, pady=2)
        ups_dir_e.grid(row=_r3, column=2, padx=3, pady=2)

        # ── 벽연결재 ──
        # 구조적으로 필요한 경우에만 쓰므로 탭3 를 더 복잡하게 만들지 않고
        # 작은 창을 따로 띄운다. 기본은 꺼짐.
        def _make_wt_open(_i, _parent, _hasbeam):
            def on_click():
                show_wall_tie_dialog(_parent, _i, wt_boxes[_i],
                                     has_beam_var=_hasbeam)
            return on_click

        dark_label(tab3, text=u"벽연결재").grid(row=_rh3, column=7,
                                               padx=3, pady=2)
        wt_btn = dark_button(tab3, text=u"벽연결",
                             command=_make_wt_open(i, dialog, has_v),
                             width=9, color="#c43a6e")
        wt_btn.grid(row=_r3, column=7, padx=3, pady=2)
        _ups["on"].trace_add("write", lambda *a, _t=_ups_toggle: _t())

        # ── 상부읽기 ──
        # 바닥선 + 경사선을 선택하면 LS / 낙차 / 높은쪽 / 층고 / 슬래브두께가
        # 한 번에 채워진다. 슬래브 두께는 상부 두 선의 직교 거리다.
        def _make_read_upslope(_uv, _dropv, _dirv, _lsv, _t1_slab, _t1_h, _hasv,
                               _tv=None):
            def on_click():
                info = read_upslope_from_cad()
                if info is None:
                    return
                _lsv.set("{0:.0f}".format(info["ls"]))
                # 보까지 읽었으면 LS/RS/보폭/보높이/보 있음 + 탭1 보폭/보높이(엑셀용)
                _tv2 = _tv or {}
                def _put(_k, _val):
                    _v = _tv2.get(_k)
                    if _v is not None:
                        _v.set(_val)
                if info.get("has_beam"):
                    _lsv.set("{0:.0f}".format(info["ls_l"]))
                    _put("rs", "{0:.0f}".format(info["rs"]))
                    _put("beam_w", "{0:.0f}".format(info["beam_w"]))
                    _put("beam_h", "{0:.0f}".format(info["beam_h"]))
                    _put("bo1", "{0:.0f}".format(info["beam_w"]))
                    _put("bo2", "{0:.0f}".format(info["beam_h"]))
                    _hasv.set(True)
                elif _hasv.get():
                    _hasv.set(False)
                    _put("rs", "0")
                    info = dict(info)
                    info["msg"] = info["msg"] + u"\n\n※ 보가 없어 '보 있음' 을 껐습니다."
                _dropv.set("{0:.1f}".format(info["drop"]))
                _dirv.set(info["high"])
                _t1_h.set("{0:.0f}".format(info["h"]))
                if info["st"] is not None:
                    _t1_slab.set("{0:.0f}".format(info["st"]))
                _uv.set(True)          # 계단실/하부경사는 토글에서 자동 해제
                messagebox.showinfo(u"상부읽기 완료", info["msg"])
            return on_click
        _ups_read_btn = dark_button(tab3, text=u"상부읽기",
                    command=_make_read_upslope(_ups["on"], _ups["drop"],
                                               _ups["dir"], ls_v, sv[0], sv[3],
                                               has_v, _sb_tabvars),
                    width=9, color="#7a4fa8")
        _ups_read_btn.grid(row=_r3, column=3, padx=3, pady=2)

        # ── 이 단면만 재실행 ──
        # 도면을 보고 틀렸거나 MIDAS 에서 NG 가 난 단면 하나만 다시 돌린다.
        # 엑셀/도면/MGT 가 다 돌아야 NG·OK 판단이 되므로 run_all 을 그대로 탄다.
        def _make_rerun(_i, _dlg):
            def on_click():
                if not messagebox.askyesno(
                        u"단면 재실행",
                        u"{0}번 단면만 다시 실행합니다.\n\n"
                        u"· 엑셀 : 전 단면 다시 기입 (값이 같으면 결과도 같음)\n"
                        u"· MGT  : danmyun_{0}.txt 만 갱신\n"
                        u"· 도면 : 본 도면 아래 재실행 구역에 새로 그림\n"
                        u"         (옛 도형은 직접 지우세요)".format(_i + 1),
                        parent=_dlg):
                    return
                on_apply_click(only=_i + 1)
            return on_click

        dark_label(tab3, text=u"재실행").grid(row=_rh3, column=6,
                                             padx=3, pady=2)
        rerun_btn = dark_button(tab3, text=u"{0}번만".format(i + 1),
                                command=_make_rerun(i, dialog),
                                width=9, color="#c47a1a")
        rerun_btn.grid(row=_r3, column=6, padx=3, pady=2)

        # ── 이 단면만 배치 검토 ──
        # 실행 전에 브라우저로 배치를 본다. 엑셀/도면/MGT 는 건드리지 않는다.
        def _make_review_one(_i, _dlg):
            def on_click():
                got = collect()
                if got is None:
                    return
                review_open(got, only=_i + 1, parent=_dlg)
            return on_click

        dark_label(tab3, text=u"배치검토").grid(row=_rh3, column=8,
                                               padx=3, pady=2)
        dark_button(tab3, text=u"검토",
                    command=_make_review_one(i, dialog),
                    width=9, color="#2a8f8f").grid(row=_r3, column=8,
                                                  padx=3, pady=2)

        # ── 케이스 표시 + 단면읽기 자동 판별 (케이스 2단계) ──
        _case_v = tk.StringVar(value=u"-")
        dark_label(tab3, text=u"케이스").grid(row=_rh3, column=9, columnspan=3,
                                             padx=3, pady=2)
        _case_cb = ttk.Combobox(tab3, textvariable=_case_v, width=14, state="readonly",
                                values=[_n for _k, _n in SECTION_CASES])
        _case_cb.grid(row=_r3, column=9, columnspan=3, padx=3, pady=2, sticky="w")

        def _make_case_sync(_i, _has, _deck, _st, _sl, _up, _cv):
            def sync(*a):
                try:
                    _d = bool(_deck.get())
                    db = {"sb_mode": bool(sb_boxes[_i].get("on")),
                          "stair_mode": bool(_st.get()), "slope_mode": bool(_sl.get()),
                          "upslope_mode": bool(_up.get()), "is_deck": _d,
                          "has_beam": True if _d else bool(_has.get())}
                    _t = SECTION_CASE_NAME[section_case(db)]
                    if _cv.get() != _t:
                        _cv.set(_t)
                except Exception:
                    pass
            return sync
        _case_sync = _make_case_sync(i, has_v, bv, stair_v, slope_v, _ups["on"], _case_v)
        for _tv in (has_v, bv, stair_v, slope_v, _ups["on"]):
            _tv.trace_add("write", _case_sync)
        _case_sync()

        def _make_case_pick(_i, _cv, _has, _deck, _st, _sl, _up, _sbb, _ls, _sync):
            def pick(*a):
                _k = dict((_n, _c) for _c, _n in SECTION_CASES).get(_cv.get())
                if _k is None:
                    return
                if _k == "sb":           # 계단실+보는 창에서 읽고 적용해야 켜진다
                    _sbb.invoke()
                    _sync()
                    return
                sb_boxes[_i]["on"] = False
                f = section_case_flags(_k)
                # 끄는 것 먼저 (켜는 쪽 trace 가 다른 체크를 끄므로)
                for _v, _on in sorted(((_st, f["stair_mode"]), (_sl, f["slope_mode"]),
                                       (_up, f["upslope_mode"]), (_deck, f["is_deck"]),
                                       (_has, f["has_beam"])), key=lambda t: t[1]):
                    if bool(_v.get()) != _on:
                        _v.set(_on)
                _ls.set(_ls.get())       # 탭3 상태색 다시 판정
                _sync()
            return pick
        _case_cb.bind("<<ComboboxSelected>>", _make_case_pick(
            i, _case_v, has_v, bv, stair_v, slope_v, _ups["on"], sb_btn, ls_v, _case_sync))

        def _make_case_poll(_w, _f):
            def poll():          # 계단실+보 창은 체크 변수가 없어 가끔 다시 본다
                try:
                    _f()
                    _w.after(800, poll)
                except Exception:
                    pass
            return poll
        tab3.after(800, _make_case_poll(tab3, _case_sync))

        def _make_auto_read(_i, _sec, _slope_btn, _aa_btn, _ups_btn, _sb_btn, _sync, _cv,
                            _stv=None, _bb_btn=None):
            def on_click():
                lp, _pts = _pick_cad_line_points()
                if lp is None:
                    return
                lp = snap_ortho_lines(lp)            # 미세 기울기 정리 (읽기 함수도 이 선을 씀)
                r = classify_section_lines(lp)
                _st_on = False
                try:
                    _st_on = bool(_stv.get()) if _stv is not None else False
                except Exception:
                    pass
                if _st_on and r.get("case") not in ("stair", "sb"):
                    _was = (SECTION_CASE_NAME.get(r.get("case"), u"판별 실패")
                            if not r.get("error") else u"판별 실패")
                    if messagebox.askyesno(
                            u"단면읽기",
                            u"이 단면은 [계단실] 이 체크되어 있는데 판별은 '{0}' 입니다.\n\n"
                            u"계단으로 읽을까요?\n(아니오 = 판별대로)".format(_was)):
                        r = {"case": "stair",
                             "why": u"계단실 체크 우선 (판별은 {0})".format(_was)}
                if r.get("error"):
                    messagebox.showwarning(u"단면읽기", r["error"])
                    return
                c = r["case"]
                name = SECTION_CASE_NAME.get(c, c)
                if c == "sb":
                    messagebox.showinfo(
                        u"단면읽기 - " + name,
                        u"판별: {0}\n근거: {1}\n\n[계단실+보] 창에서 A-A / B-B 를 "
                        u"읽어주세요.".format(name, r["why"]))
                    _sb_btn.invoke()
                    _sync()
                    return
                if c in ("slope", "slope_beam"):
                    steps = [(_slope_btn.invoke, r["floor"]), (_sec, lp)]
                elif c in ("upslope", "upslope_beam"):
                    steps = [(_ups_btn.invoke, lp)]
                elif c == "stair":
                    # 앞(A-A) / 뒤(B-B) 는 선 모양으로 알 수 없으므로 매번 묻는다
                    _ans = messagebox.askyesnocancel(
                        u"계단 단면 - A-A / B-B",
                        u"계단 단면입니다.\n{0}\n\n어느 단면으로 읽을까요?\n\n"
                        u"예 = A-A (앞)\n아니오 = B-B (뒤)\n취소 = 읽지 않음".format(r["why"]))
                    if _ans is None:
                        return
                    if _ans or _bb_btn is None:
                        steps = [(_aa_btn.invoke, r.get("stair_lines") or lp)]
                        r["why"] = r["why"] + u"\n읽은 단면: A-A (앞)"
                    else:
                        steps = [(_bb_btn.invoke, r.get("stair_lines") or lp)]
                        r["why"] = r["why"] + u"\n읽은 단면: B-B (뒤)"
                else:
                    steps = [(_sec, lp)]
                msgs = run_reads_with_lines(steps)
                # 자동 판별에선 '[하부읽기] 먼저' 안내가 필요 없다 (이미 바닥을 판별함)
                msgs = [x.replace(u"\n\n※ 하부 경사 단면이라면 [하부읽기] 를 먼저 하고 "
                                  u"다시 읽어주세요.\n경사 꺾임점이 보로 오인될 수 있습니다.", u"")
                        for x in msgs]
                _sync()
                _now = _cv.get()
                _warn = u""
                if _now and _now != name:
                    _warn = u"\n※ 입력칸 케이스는 '{0}' 입니다. 확인하세요.".format(_now)
                messagebox.showinfo(
                    u"단면읽기 - " + name,
                    u"판별: {0}\n근거: {1}{2}\n\n{3}".format(
                        name, r["why"], _warn, u"\n\n".join(msgs)))
            return on_click

        if CASE_AUTO_READ:
            sec_read_btn.config(command=_make_auto_read(
                i, _sec_click, slope_read_btn, stair_read_btn, _ups_read_btn,
                sb_btn, _case_sync, _case_v, stair_v, stair_bb_off_btn))
            for _hb in (slope_read_btn, stair_read_btn, _ups_read_btn, stair_bb_off_btn):
                try:                    # 바로 위 같은 이름 제목 글자도 숨긴다
                    _gi = _hb.grid_info()
                    for _hw in tab3.grid_slaves(row=int(_gi["row"]) - 1,
                                                column=int(_gi["column"])):
                        if _hw.cget("text") == _hb.cget("text"):
                            _hw.grid_remove()
                except Exception:
                    pass
                _hb.grid_remove()       # 기능은 단면읽기가 대신 (숨겨도 invoke 됨)
            # 케이스는 '케이스' 칸에서 고른다 (체크 변수는 그대로 쓴다)
            for _cb, _r, _c, _t in ((stair_cb, _rh2, 3, u"계단실"),
                                    (slope_cb, _rh2, 11, u"하부경사"),
                                    (ups_cb, _rh3, 0, u"상부경사")):
                for _hw in tab3.grid_slaves(row=_r, column=_c):
                    try:
                        if _hw.cget("text") == _t:
                            _hw.grid_remove()
                    except Exception:
                        pass
                _cb.grid_remove()

        # 역방향 배타: 계단실/하부경사를 켜면 상부경사를 끈다.
        # (끄는 쪽만 보므로 서로 되먹임하지 않는다)
        def _make_ups_off(_uv, _other):
            def off(*a):
                if _other.get() and _uv.get():
                    _uv.set(False)
            return off
        stair_v.trace_add("write", _make_ups_off(_ups["on"], stair_v))
        slope_v.trace_add("write", _make_ups_off(_ups["on"], slope_v))

        tk.Frame(tab3,bg=DK_BORDER,height=1).grid(row=_rsep,column=0,columnspan=15,
                                                  sticky='ew',padx=3,pady=(4,4))

        # 유헤드 표시 레이블 (슬래브/보하부)
        top_slab_v = tk.StringVar(value=u"-")
        top_beam_v = tk.StringVar(value=u"-")
        top_slab_lbl = tk.Label(tab3, textvariable=top_slab_v, width=36,
                                bg=DK_BG3, fg=DK_GREEN, font=("\ub9d1\uc740 \uace0\ub515",9,"bold"),
                                relief=tk.FLAT, bd=1, anchor="w")
        top_beam_lbl = tk.Label(tab3, textvariable=top_beam_v, width=9,
                                bg=DK_BG3, fg=DK_ORANGE, font=("\ub9d1\uc740 \uace0\ub515",9,"bold"),
                                relief=tk.FLAT, bd=1)
        # 유헤드 표시는 헤더(2행 col 0·2)와 같은 자리에 둔다.
        # 기존에는 col 18·19 에 있어서 헤더는 비고 값은 계단실 옆에 나왔다.
        top_slab_lbl.grid(row=_r2, column=0, columnspan=2, padx=3, pady=2, sticky='w')
        top_beam_lbl.grid(row=_r2, column=2, padx=3, pady=2)

        def _make_top_updater(_jack_v, _has_v, _bh_v, _slab_v_t1, _top_slab_v, _top_beam_v, _cheungo_v, _deck_v, _top_slab_lbl, _top_beam_lbl):
            def update_top(*args):
                try:
                    jack_str = _jack_v.get().strip()
                    h    = float(_cheungo_v.get() or "0")
                    st   = float(_slab_v_t1.get() or "0")
                    is_deck = _deck_v.get()
                    # 데크는 has_v(탭3 보유무) 체크와 무관하게 항상 보 계산(draw_dongbari와 동일)
                    has_beam_eff = True if is_deck else _has_v.get()
                    beam_h = float(_bh_v.get() or "0") if has_beam_eff else 0

                    if is_deck:
                        # 데크는 슬래브를 직접 받치지 않으므로 슬래브 유헤드 계산/표시 자체를 생략
                        # (혼란 방지 — "계산불가"로 잘못 보이던 문제 수정)
                        _top_slab_v.set(u"데크(해당없음)")
                        _top_slab_lbl.config(fg="#888888")

                        if beam_h <= 0:
                            _top_beam_v.set(u"보높이?")
                            _top_beam_lbl.config(fg=DK_RED)
                            return
                        if h <= 0:
                            _top_beam_v.set(u"층고?")
                            _top_beam_lbl.config(fg=DK_RED)
                            return

                        if jack_str:
                            jack_user = int(jack_str)
                            sec_b = calc_section(h - beam_h, 84, jack_user=jack_user)
                            if sec_b:
                                _top_beam_v.set(u"{0}mm".format(sec_b["top"]))
                                _top_beam_lbl.config(fg=DK_ORANGE)
                            else:
                                _top_beam_v.set(u"계산불가")
                                _top_beam_lbl.config(fg=DK_RED)
                        else:
                            valid = []
                            for j in range(200, 401, 10):
                                b = calc_section(h - beam_h, 84, jack_user=j)
                                if b: valid.append(j)
                            rec_txt = u"추천: " + u" / ".join(str(j) for j in valid) if valid else u"추천없음"
                            _top_beam_v.set(rec_txt)
                            _top_beam_lbl.config(fg=DK_ORANGE)
                        return

                    if h <= 0 or st <= 0:
                        _top_slab_v.set(u"층고/슬래브?"); _top_beam_v.set(u"-"); return

                    # 200~400 10단위 중 유효한 잭값 목록 (슬래브+보 둘다 성공)
                    def find_recommend():
                        valid = []
                        for j in range(200, 401, 10):
                            s = calc_section(h, st, jack_user=j)
                            if s is None: continue
                            if has_beam_eff and beam_h > 0:
                                b = calc_section(h - beam_h, 84, jack_user=j)
                                if b is None: continue
                            valid.append(j)
                        return valid

                    valid_jacks = find_recommend()
                    rec_txt = u"추천: " + u" / ".join(str(j) for j in valid_jacks) if valid_jacks else u"추천없음"

                    if not jack_str:
                        _top_slab_v.set(rec_txt)
                        _top_slab_lbl.config(fg=DK_GREEN)
                        _top_beam_v.set(u"-")
                        _top_beam_lbl.config(fg=DK_ORANGE)
                        return

                    jack_user = int(jack_str)
                    sec = calc_section(h, st, jack_user=jack_user)
                    if sec:
                        _top_slab_v.set(u"{0}mm  ({1})".format(sec["top"], rec_txt))
                        _top_slab_lbl.config(fg=DK_GREEN)
                    else:
                        _top_slab_v.set(u"계산불가  ({0})".format(rec_txt))
                        _top_slab_lbl.config(fg=DK_RED)

                    if has_beam_eff:
                        if beam_h > 0:
                            sec_b = calc_section(h - beam_h, 84, jack_user=jack_user)
                            if sec_b:
                                _top_beam_v.set(u"{0}mm".format(sec_b["top"]))
                                _top_beam_lbl.config(fg=DK_ORANGE)
                            else:
                                _top_beam_v.set(u"계산불가")
                                _top_beam_lbl.config(fg=DK_RED)
                        else:
                            _top_beam_v.set(u"보높이?")
                            _top_beam_lbl.config(fg=DK_RED)
                    else:
                        _top_beam_v.set(u"-")
                        _top_beam_lbl.config(fg=DK_ORANGE)
                except Exception as e:
                    _top_slab_v.set(u"오류"); _top_beam_v.set(u"오류")
            return update_top

        _cheungo_v = sv[3]   # 탭1 층고
        _slab_v_t1 = sv[0]   # 탭1 슬래브두께
        _updater = _make_top_updater(jack_v, has_v, bh_v, _slab_v_t1, top_slab_v, top_beam_v, _cheungo_v, bv, top_slab_lbl, top_beam_lbl)
        jack_v.trace_add("write", _updater)
        has_v.trace_add("write", _updater)
        bh_v.trace_add("write", _updater)
        _slab_v_t1.trace_add("write", _updater)
        _cheungo_v.trace_add("write", _updater)
        bv.trace_add("write", _updater)   # 데크 체크박스 토글 시에도 표시 갱신

        sync_bw, sync_bh = _make_sync(bw_v, bh_v, has_v, tab1_bo1_v, tab1_bo2_v)
        tab1_bo1_v.trace_add("write", sync_bw)
        tab1_bo2_v.trace_add("write", sync_bh)

        # 보유무 체크박스 자동 판정: 탭1 보폭1·보폭2가 둘 다 채워지면 보 있음으로
        # 자동 체크, 하나라도 비면 자동 해제. (Excel run_vba도 동일하게
        # bo1&bo2 유무로 보 있음을 판단하므로, 두 판단 기준을 일치시켜
        # "체크박스만 안 눌러서 Excel과 도면 결과가 어긋나는" 문제를 원천 차단)
        def _make_beam_auto(_hv, _bo1, _bo2):
            def sync_beam(*args):
                want = bool(_bo1.get().strip()) and bool(_bo2.get().strip())
                if _hv.get() != want:
                    _hv.set(want)
            return sync_beam
        _beam_auto = _make_beam_auto(has_v, tab1_bo1_v, tab1_bo2_v)
        tab1_bo1_v.trace_add("write", _beam_auto)
        tab1_bo2_v.trace_add("write", _beam_auto)
        # has_v가 (수동이든 자동이든) 바뀔 때 입력칸 활성화/비활성화 및 유헤드 표시 갱신
        has_v.trace_add("write", lambda *a, _t=_beam_toggle: _t())

        # ── 요약 통계 카드 연동 + 행 색상(데크=코랄/보=틸/계단실=퍼플) ──
        has_v_list.append(has_v); bv_list.append(bv); stair_v_list.append(stair_v)
        has_v.trace_add("write", update_stats)
        bv.trace_add("write", update_stats)
        stair_v.trace_add("write", update_stats)

        def _make_row_color(_dv, _hv, _stv, _lbl1, _lbl3):
            def upd(*a):
                if _dv.get():
                    col = "#F0997B"   # \ub370\ud06c(coral)
                elif _hv.get():
                    col = "#5DCAA5"   # \ubcf4 \uc788\uc74c(teal)
                elif _stv.get():
                    col = "#AFA9EC"   # \uacc4\ub2e8\uc2e4(purple)
                else:
                    col = DK_FG
                _lbl1.config(fg=col)
                _lbl3.config(fg=col)
            return upd
        _row_color = _make_row_color(bv, has_v, stair_v, n_label_tab1, n_label_tab3)
        bv.trace_add("write", _row_color)
        has_v.trace_add("write", _row_color)
        stair_v.trace_add("write", _row_color)

        entries_tab3.append((ls_v,hl_v,ys_v,hy_v,has_v,rs_v,bw_v,bh_v,bg_v,jack_v,
                             stair_v,stair_R_v,stair_T_v,stair_N_v,stair_dir_v,
                             stair_aa_offset_v,stair_bb_offset_v,bgr_v,slope_v,
                             stair_center_v))

    update_stats()  # 초기값 계산(전부 0 상태 반영)

    # ── 단면별 상태 색 ───────────────────────────────────────────
    # 빨강=도면이 안 나옴 / 노랑=봐둘 것 있음 / 초록=문제 없음 / 무색=미입력
    # UI 3단계: 검은 모형공간 위에서 보이는 어두운 상태색
    TAB3_ST_BG = {"bad": "#3d1212", "warn": "#33290b",
                  "ok": "#0d2a18", "none": CAD_MS["bg"]}

    def _tab3_status_of(i):
        """단면 i 의 상태. ('ok'|'warn'|'bad'|'none', 사유)"""
        try:
            (ls_v, hl_v, ys_v, hy_v, has_v, rs_v, bw_v, bh_v, bg_v, jack_v,
             stair_v, stair_R_v, stair_T_v, stair_N_v, stair_dir_v,
             stair_aa_offset_v, stair_bb_offset_v, bgr_v, slope_v,
             stair_center_v) = entries_tab3[i]
            (slab_v, bo1_v, bo2_v, cheungo_v, deck_v, deck_span_v, bigo_v,
             split_slab_v, split_slab_h_v, split_beam_v,
             split_beam_h_v) = entries_tab1[i]
        except Exception:
            return "none", u"-"

        # ── 계단실+보: 도면과 같은 계산(stair_beam_layout)으로 판정 ──
        # 탭3 값은 창이 적어 넣은 결과일 뿐이라 평범한 보 단면으로 보면 틀린다.
        _sbx = sb_boxes[i] if i < len(sb_boxes) else None
        if _sbx and _sbx.get("on"):
            try:
                return stair_beam_status(_sbx)
            except Exception as _e:
                return "bad", u"계단실+보 판정 오류: {0}".format(_e)

        try:
            ls = float(ls_v.get() or 0); ys = float(ys_v.get() or 0)
            hl = float(hl_v.get() or 1219); hy = float(hy_v.get() or 1219)
            h  = float(cheungo_v.get() or 0); st = float(slab_v.get() or 0)
        except Exception:
            return "bad", u"입력값 오류"
        if ls <= 0 or ys <= 0:
            return "none", u"LS/YS 미입력"
        if h <= 0 or st <= 0:
            return "none", u"층고/슬래브 미입력"

        is_deck  = deck_v.get()
        has_beam = True if is_deck else has_v.get()
        try:
            jack_user = int(jack_v.get().strip()) if jack_v.get().strip() else None
        except Exception:
            jack_user = None

        def _sp_warn(sps, tag):
            out = []
            if not sps:
                return out
            if 305 in sps:
                out.append(u"{0} 305".format(tag))
            if len(set(sps)) >= 3:
                out.append(u"{0} 3종".format(tag))
            return out

        # ── 계단실: 배치만 본다 (잭은 알아서 대체됨) ──
        if stair_v.get():
            try:
                _T = float(stair_T_v.get() or 260)
                _d = stair_dir_v.get().strip() or "LR"
                _ctr = stair_center_value(stair_center_v.get() or 305)
            except Exception:
                return "bad", u"계단 입력 오류"
            try:
                _lo, _hi, _aa, _asp = get_coords_stair(ls, hl, _T, _d)
            except Exception:
                return "bad", u"X 배치 실패"
            if not _aa:
                return "bad", u"X 배치 실패"
            try:
                _yb = calc_spacing_stair_y(ys, hy, center=_ctr)
            except Exception:
                _yb = None
            if not _yb:
                return "bad", u"Y 배치 실패 (중간재 {0})".format(_ctr)
            w = _sp_warn(_asp, u"X")
            return ("warn" if w else "ok"), (u", ".join(w) if w else u"정상")

        # ── 상부 경사 ──
        _up = upslope_vars[i] if (upslope_vars and i < len(upslope_vars)) else None
        if _up and _up.get("on") and _up["on"].get():
            try:
                _drop = float(_up["drop"].get().strip() or 0)
            except Exception:
                _drop = 0.0
            if _drop <= 0:
                return "bad", u"낙차 미입력"
            if has_beam:
                # 상부경사+보: 도면과 같은 계산(upslope_beam_layout)으로 판정
                try:
                    return upslope_beam_status({
                        "ls": ls, "rs": (rs_v.get() or "0"), "hl": hl, "ys": ys, "hy": hy,
                        "h": h, "st": st, "beam_w": bw_v.get(), "beam_h": bh_v.get(),
                        "beam_gap": (bg_v.get() or "305"),
                        "beam_gap_r": (bgr_v.get() or bg_v.get() or "305"),
                        "upslope_drop": _drop,
                        "upslope_high": (_up["dir"].get().strip().upper() or "R"),
                        "jack_user": jack_user, "is_deck": is_deck})
                except Exception as _e:
                    return "bad", u"상부경사+보 판정 오류: {0}".format(_e)
            _hi2 = (_up["dir"].get().strip().upper() or "R")
            try:
                _g, _aa = get_coords(ls, hl)
                _gy, _bb = get_coords(ys, hy)
                if not _aa or not _bb:
                    return "bad", u"배치 실패"
                _cos = upslope_cos(_drop, ls)
                _fv = (st + UPSLOPE_FORM_H) / _cos
                _tg = {}
                for _c in _aa:
                    _tg[float(_c)] = upslope_h_at(h, _drop, _hi2, ls,
                                                  float(_c)) - _fv
                _jk, _cols = build_upper_slope_columns(_tg, jack_user=jack_user)
                _xo = sorted(_cols)
                _spn = upslope_span_links(_xo, _cols, _jk)
                _fre = upslope_free_lengths(_xo, _cols, _spn)
            except Exception as _e:
                return "bad", u"상부 구성 실패: {0}".format(_e)
            _err = max(abs(_cols[x]["err"]) for x in _xo)
            _top = max(_cols[x]["top"] for x in _xo)
            _frm = max(_fre.values()) if _fre else 0.0
            if _err > UPSLOPE_GAP_MAX + 1e-6:
                return "bad", u"틈 {0:.0f} 과다".format(_err)
            if _top > UPSLOPE_TOP_MAX + 1e-6:
                return "bad", u"유헤드 {0:.0f} 범위밖".format(_top)
            if _frm > UPSLOPE_FREE_LIMIT + 1e-6:
                return "bad", u"미지지 {0:.0f} 과다".format(_frm)
            w = []
            if _err > UPSLOPE_ERR_TOL:
                w.append(u"틈 {0:.0f}".format(_err))
            if _top > UPSLOPE_TOP_WARN:
                w.append(u"유헤드 {0:.0f}".format(_top))
            _, _asp = calc_spacing(ls, hl)
            w += _sp_warn(_asp, u"X")
            _, _bsp = calc_spacing(ys, hy)
            w += _sp_warn(_bsp, u"Y")
            return ("warn" if w else "ok"), (u", ".join(w) if w else u"정상")

        # ── 하부 경사: 프로파일이 있어야 하고, 유효층고로 본다 ──
        _h2 = h
        if slope_v.get():
            _pr = (slope_profiles[i].get("p")
                   if (slope_profiles and i < len(slope_profiles)) else None)
            if _pr is None:
                return "bad", case_read_name("slope") + u" 필요"
            try:
                _xo2 = 0.0
                _cl = []
                if not has_beam:
                    ls = float(_pr["width"])
                    _cl = list(get_coords(ls, hl)[1] or [])
                else:
                    _bw3 = float(bw_v.get() or 500)
                    _rs3 = float(rs_v.get() or 0)
                    _xo2 = ls + _bw3 / 2.0
                    _bgt = bg_v.get().strip()
                    if is_deck:
                        _bgv = float(_bgt if _bgt in ("914", "1219") else "1219")
                        _nv3 = get_beam_vert_count(_bw3)
                        _bh3 = (_nv3 - 1) * 609.0 / 2.0
                        _bc3 = [-_bh3 + k * 609.0 for k in range(_nv3)]
                        _cl = [_bc3[0] - _bgv] + _bc3 + [_bc3[-1] + _bgv]
                    else:
                        _bgv = float(_bgt or 305)
                        _br3 = calc_spacing_with_beam(
                            ls, _rs3, _bw3, _bgv, hl,
                            beam_gap_r=float(bgr_v.get().strip() or _bgv))
                        if _br3 and _br3[0] is not None:
                            _cl = list(_br3[1] or [])
                _rw = {}
                for _c in _cl:
                    _rw[float(_c)] = slope_level_at(
                        _pr, _pr["x_min"] + float(_c) + _xo2)
                if _rw:
                    _h2 = h - (min(_rw.values()) - _pr["y_min"])
            except Exception:
                _log_exc(u"_tab3_status_of")

        # ── 배치 ──
        w = []
        try:
            if has_beam:
                _bw4 = float(bw_v.get() or 500)
                _rs4 = float(rs_v.get() or 0)
                _bh4 = float(bh_v.get() or 800)
                _bgt = bg_v.get().strip()
                if is_deck:
                    _bg4 = float(_bgt if _bgt in ("914", "1219") else "1219")
                    _bgr4 = _bg4
                else:
                    _bg4 = float(_bgt or 305)
                    _bgr4 = float(bgr_v.get().strip() or _bg4)
                _br = calc_spacing_with_beam(ls, _rs4, _bw4, _bg4, hl,
                                             beam_gap_r=_bgr4)
                if _br[0] is None:
                    return "bad", u"X 배치 실패 (LS/RS/보폭/gap)"
                if not is_deck:
                    w += _sp_warn(list(_br[3] or []), u"X좌")
                    w += _sp_warn(list(_br[4] or []), u"X우")
            else:
                _xr = calc_spacing(ls, hl)
                if not _xr:
                    return "bad", u"X 배치 실패"
                w += _sp_warn(list(_xr[1] or []), u"X")
            _yr = calc_spacing(ys, hy)
            if not _yr:
                return "bad", u"Y 배치 실패"
            w += _sp_warn(list(_yr[1] or []), u"Y")
        except Exception as _e:
            return "bad", u"배치 계산 오류: {0}".format(_e)

        # ── 단면 (잭 / P17 / 유헤드) ──
        try:
            if is_deck:
                _bh5 = float(bh_v.get() or 800)
                _sec, _jk2, _fb2 = calc_deck_section(_h2, _bh5,
                                                     jack_user=jack_user)
                if _sec is None:
                    return "bad", u"잭/유헤드 계산 불가 (보높이 {0:.0f})".format(_bh5)
                _tops = [_sec["top"]]
                if _fb2:
                    w.append(u"잭 {0}→{1}".format(jack_user, _jk2))
            elif has_beam:
                _bh5 = float(bh_v.get() or 800)
                _s1, _s2 = calc_section_pair(_h2, st, _bh5, jack_user=jack_user)
                if _s1 is None or _s2 is None:
                    return "bad", u"잭/유헤드 계산 불가 (슬래브+보 동시)"
                _tops = [_s1["top"], _s2["top"]]
            else:
                _sec = calc_section(_h2, st, jack_user=jack_user)
                if _sec is None:
                    return "bad", u"잭/유헤드 계산 불가 (층고 {0:.0f}/슬래브 {1:.0f})".format(
                        _h2, st)
                _tops = [_sec["top"]]
        except Exception as _e:
            return "bad", u"단면 계산 오류: {0}".format(_e)

        for _t in _tops:
            if _t < 280 - 1e-6 or _t > 400 + 1e-6:
                return "bad", u"유헤드 {0:.0f} 범위밖 (280~400)".format(_t)

        return ("warn" if w else "ok"), (u", ".join(w) if w else u"정상")

    def _tab3_scan(i):
        """단면 i 의 행 범위(_r0 ~ _r3)에 놓인 색칠 대상 위젯."""
        if tab3_status_scan[i] is not None:
            return tab3_status_scan[i]
        _lo = i * 7
        _hi = _lo + 5          # 구분선(_lo+6)은 칸 경계라 제외
        out = []
        try:
            _slaves = tab3.grid_slaves()
        except Exception:
            _slaves = []
        for _w in _slaves:
            try:
                _r = int(_w.grid_info().get("row", -1))
            except Exception:
                continue
            if not (_lo <= _r <= _hi):
                continue
            # 입력칸과 버튼은 제 색을 지켜야 한다. 라벨/체크박스만 칠한다.
            _cls = _w.winfo_class()
            if _cls in ("Label", "Checkbutton"):
                out.append(_w)
        tab3_status_scan[i] = out
        return out

    def refresh_tab3_status():
        """전 단면을 다시 판정해 칸 전체 배경색을 입힌다."""
        for _i in range(total_qty):
            try:
                _stv, _why = _tab3_status_of(_i)
            except Exception:
                _stv, _why = "none", u"-"
            _bg = TAB3_ST_BG.get(_stv, DK_BG2)
            _f = tab3_status_bg[_i] if _i < len(tab3_status_bg) else None
            if _f is not None:
                try:
                    _f.config(bg=_bg)
                except Exception:
                    pass
            for _wd in _tab3_scan(_i):
                try:
                    _wd.config(bg=_bg)
                except Exception:
                    pass
                if _wd.winfo_class() == "Checkbutton":
                    # selectcolor(체크박스 네모 안쪽)는 건드리지 않는다.
                    # 바탕과 같게 하면 체크박스가 배경에 묻혀 안 보인다.
                    try:
                        _wd.config(activebackground=_bg)
                    except Exception:
                        pass
            try:
                dlog("TAB3_STATUS", n=_i + 1, status=_stv, why=_why)
            except Exception:
                pass

    # 입력이 바뀔 때마다 돌리면 무거우므로(상부경사는 잭 전수 탐색) 묶어서 돈다
    _st_job = [None]

    def _schedule_status(*a):
        try:
            if _st_job[0] is not None:
                dialog.after_cancel(_st_job[0])
        except Exception:
            pass
        try:
            _st_job[0] = dialog.after(400, refresh_tab3_status)
        except Exception:
            refresh_tab3_status()

    for _i in range(total_qty):
        for _v in list(entries_tab3[_i]) + list(entries_tab1[_i]):
            try:
                _v.trace_add("write", _schedule_status)
            except Exception:
                pass
        _uv = upslope_vars[_i] if _i < len(upslope_vars) else None
        if _uv:
            for _k in ("on", "drop", "dir"):
                try:
                    _uv[_k].trace_add("write", _schedule_status)
                except Exception:
                    pass
    try:
        refresh_tab3_status()
    except Exception:
        pass
    # ─────────────────────────────────────────────────────────────

    # \uc0bc\ub2e8\uba74 \uc790\ub3d9\uacc4\uc0b0 \ubc84\ud2bc
    def auto_calc_sam():
        for i in range(total_qty):
            ls_v,hl_v,ys_v,hy_v,has_v,rs_v,bw_v,bh_v,bg_v,jack_v,\
            stair_v,stair_R_v,stair_T_v,stair_N_v,stair_dir_v,\
            stair_aa_offset_v,stair_bb_offset_v,bgr_v,slope_v,stair_center_v = entries_tab3[i]
            slx_v,sly_v,box_v,boy_v = entries_tab2[i]
            # 탭1 데크 체크박스(bv) — entries_tab1[i] = (sv0,sv1,sv2,sv3,bv,deck_span_v,bigo_v)
            deck_v = entries_tab1[i][4]
            is_deck = deck_v.get()
            # 계단실+보: 도면과 같은 배치 결과로 개수를 쓴다
            _sbx = sb_boxes[i] if i < len(sb_boxes) else None
            if _sbx and _sbx.get("on") and not is_deck:
                _ev = excel_layout_values({"sb_mode": True, "sb_data": _sbx})
                if _ev is not None:
                    slx_v.set(str(_ev["slx"])); sly_v.set(str(_ev["sly"]))
                    box_v.set(str(_ev["box"]) if _ev["beam"] else "")
                    boy_v.set(str(_ev["boy"]) if _ev["beam"] else "")
                    continue
            try:
                ls=float(ls_v.get()); hl=float(hl_v.get() or "1219")
                ys=float(ys_v.get()); hy=float(hy_v.get() or "1219")
            except: continue
            if not ls or not ys: continue

            # 계단실 모드: draw_dongbari와 동일하게 최우선으로 처리(보 유무 무관)
            is_stair = stair_v.get()

            if is_stair:
                try:
                    stair_T = float(stair_T_v.get() or "260")
                    stair_dir_val = stair_dir_v.get().strip() or "LR"
                except:
                    continue
                low_gap, high_gap, aa_coords_st, aa_spacings_st = get_coords_stair(ls, hl, stair_T, stair_dir_val)
                if aa_coords_st:
                    slx_v.set(str(len(aa_coords_st)))
                # Y방향: 계단실 전용 규칙(중간재 유저지정 + 좌우 914/1219 대칭)
                _, bb_coords_st = get_coords_stair_y(
                    ys, hy, center=stair_center_value(stair_center_v.get() or 305))
                sly_v.set(str(len(bb_coords_st)) if bb_coords_st else "")
                boy_v.set("")
                box_v.set("")  # 계단실은 보 하부가 없으므로 공란(일반 슬래브와 동일 취급)
                continue

            # Y방향 (공통, 계단실이 아닌 경우에만)
            bb_gap,bb_coords=get_coords(ys,hy)
            if bb_coords:
                y_val=str(len(bb_coords))
                boy_v.set(y_val)          # 보Y는 데크/일반 모두 사용됨
                sly_v.set("" if is_deck else y_val)  # 데크는 슬래브 미지지 → 슬Y도 슬X처럼 공란

            has_beam = True if is_deck else has_v.get()
            if has_beam:
                try:
                    rs=float(rs_v.get()); beam_w=float(bw_v.get() or "500")
                    # 데크: beam_gap은 사용자가 1219/914 중 선택 (on_confirm/draw_dongbari와 동일 규칙)
                    if is_deck:
                        _bg_raw = bg_v.get().strip()
                        beam_gap = float(_bg_raw) if _bg_raw in ("914","1219") else 1219.0
                    else:
                        beam_gap = float(bg_v.get() or "305")
                except: continue
                _bgr2 = beam_gap if is_deck else float(bgr_v.get().strip() or beam_gap)
                beam_result=calc_spacing_with_beam(ls,rs,beam_w,beam_gap,hl,beam_gap_r=_bgr2)
                if beam_result[0] is None: continue
                _,aa_coords,_,left_sp,right_sp,_,beam_half=beam_result

                if is_deck:
                    # 데크: 슬래브를 직접 받치지 않으므로 슬X는 사용 안 함(공란).
                    # 보X 는 보 하부 수직재만 센다. 양옆 확장 수직재 2개는 형틀에
                    # 닿지 않는 보조 지지대라 하중을 받지 않는다(도면 no_cap_coords,
                    # MGT 유헤드 제외와 같은 이유). 보X 는 삼N 시트 BE27 로 가서
                    # 하중 분배 기준이 되므로 확장 수직재를 포함하면 안 된다.
                    # 도면/미리보기의 실제 배치는 확장 2개를 포함한 그대로다.
                    nvert = get_beam_vert_count(beam_w)
                    slx_v.set("")
                    box_v.set(str(nvert))
                else:
                    left_coords  = [c for c in aa_coords if c < -beam_half]
                    right_coords = [c for c in aa_coords if c > +beam_half]
                    # 슬X = min(len(left_coords), len(right_coords))
                    slx_v.set(str(min(len(left_coords), len(right_coords))))
                    # 보X = get_beam_vert_count(beam_w) (보 하부 수직재 개수)
                    box_v.set(str(get_beam_vert_count(beam_w)))
            else:
                # 보 없는 경우: 슬X만
                _,aa_coords=get_coords(ls,hl)
                if aa_coords:
                    slx_v.set(str(len(aa_coords)))
                box_v.set("")
                boy_v.set("")

    sam_btn_frame = tk.Frame(tab2, bg=DK_BG2)
    sam_btn_frame.grid(row=0, column=0, columnspan=6, sticky="w", padx=4, pady=2)
    dark_button(sam_btn_frame, text=u"\uc0bc\ub2e8\uba74 \uc790\ub3d9\uacc4\uc0b0",
              command=auto_calc_sam, color=DK_ACCENT).pack(side=tk.LEFT, padx=5, pady=3)
    dark_label(sam_btn_frame, text=u"(\ud0ed3 \uc785\ub825 \ud6c4 \ud074\ub9ad)", fg="#888888").pack(side=tk.LEFT)

    def collect():
        """입력값을 모아 dict 로 반환. 검증 실패 시 None."""
        danmyun=[]; dongbari=[]
        for i,(slab_v,bo1_v,bo2_v,cheungo_v,deck_v,deck_span_v,bigo_v,
               split_slab_v,split_slab_h_v,split_beam_v,split_beam_h_v) in enumerate(entries_tab1):
            slab=slab_v.get().strip()
            if not slab:
                notebook.select(tab1_page)
                messagebox.showwarning(u"\uacbd\uace0",u"{0}\ubc88 \uc2ac\ub798\ube0c \uac12 \uc785\ub825!".format(i+1)); return None
            slx,sly,box,boy=[v.get().strip() for v in entries_tab2[i]]
            # 분할타설: 체크됐는데 높이값이 비어있으면 경고
            if split_slab_v.get() and not split_slab_h_v.get().strip():
                notebook.select(tab1_page)
                messagebox.showwarning(u"\uacbd\uace0",u"{0}\ubc88 \ubd84\ud560(\uc2ac\ub798\ube0c) \ub192\uc774\uac12 \uc785\ub825!".format(i+1)); return None
            if split_beam_v.get() and not split_beam_h_v.get().strip():
                notebook.select(tab1_page)
                messagebox.showwarning(u"\uacbd\uace0",u"{0}\ubc88 \ubd84\ud560(\ubcf4) \ub192\uc774\uac12 \uc785\ub825!".format(i+1)); return None
            danmyun.append({"slab":slab,"bo1":bo1_v.get().strip(),"bo2":bo2_v.get().strip(),
                            "cheungo":cheungo_v.get().strip(),"deck":deck_v.get(),
                            "slx":slx,"sly":sly,"box":box,"boy":boy,
                            "bigo":bigo_v.get().strip(),"deck_span":deck_span_v.get().strip(),
                            "split_slab":split_slab_v.get(),"split_slab_h":split_slab_h_v.get().strip(),
                            "split_beam":split_beam_v.get(),"split_beam_h":split_beam_h_v.get().strip()})

        for i,(ls_v,hl_v,ys_v,hy_v,has_v,rs_v,bw_v,bh_v,bg_v,jack_v,
               stair_v,stair_R_v,stair_T_v,stair_N_v,stair_dir_v,
               stair_aa_offset_v,stair_bb_offset_v,bgr_v,slope_v,
               stair_center_v) in enumerate(entries_tab3):
            ls=ls_v.get().strip(); ys=ys_v.get().strip()
            if not ls or not ys:
                notebook.select(tab3_page)
                messagebox.showwarning(u"\uacbd\uace0",u"{0}\ubc88 \ub3d9\ubc14\ub9ac LS/YS \uc785\ub825!".format(i+1)); return None
            # \uce35\uace0/\uc2ac\ub798\ube0c: \ud0ed1 \uc6b0\uc120
            cheungo_val = danmyun[i]["cheungo"] or "6000"
            slab_val    = danmyun[i]["slab"]    or "150"
            is_deck     = danmyun[i]["deck"]
            # 데크(보만 받침, 데크+RC보 전용): has_beam 강제 True.
            # beam_gap은 데크의 경우 사용자가 1219 또는 914 중 선택 가능
            # (좁은 LS/RS에서 1219 고정 시 계산 실패하는 문제 완화). 그 외 값이면
            # 안전하게 1219로 폴백.
            if is_deck:
                _bg_raw = bg_v.get().strip()
                beam_gap_val = _bg_raw if _bg_raw in ("914", "1219") else "1219"
            else:
                beam_gap_val = bg_v.get().strip() or "305"
            db={"ls":ls,"hl":hl_v.get().strip() or "1219",
                "ys":ys,"hy":hy_v.get().strip() or "1219",
                "h":cheungo_val, "st":slab_val,
                "has_beam":True if is_deck else has_v.get(),
                "rs":rs_v.get().strip() or "0",
                "beam_w":bw_v.get().strip() or "500",
                "beam_h":bh_v.get().strip() or "800",
                "beam_gap":beam_gap_val,
                "beam_gap_r":(beam_gap_val if is_deck
                              else (bgr_v.get().strip() or beam_gap_val)),
                "jack_user":jack_v.get().strip() or None,
                "is_deck":is_deck,
                "stair_mode":stair_v.get(),
                "stair_R":stair_R_v.get().strip() or "175",
                "stair_T":stair_T_v.get().strip() or "260",
                "stair_N":stair_N_v.get().strip() or "10",
                "stair_dir":stair_dir_v.get().strip() or "LR",
                "stair_center":stair_center_v.get().strip() or "305",
                "stair_aa_offset":stair_aa_offset_v.get().strip() or "0",
                "stair_bb_offset":stair_bb_offset_v.get().strip() or "0",
                "sb_mode":bool(sb_boxes[i].get("on")),
                "sb_data":sb_boxes[i],
                "wt_on":bool(wt_boxes[i].get("on")),
                "wt_faces":(wt_boxes[i].get("faces") or {}),
                "wt_dist":wt_boxes[i].get("dist") or "",
                "wt_zmulti":bool(wt_boxes[i].get("zmulti")),
                "stair_profile_aa":stair_profiles[i].get("aa"),
                "stair_profile_bb":stair_profiles[i].get("bb"),
                "cc_left":cc_side_vars[i].get(),
                "cc_x":cc_x_vars[i].get().strip(),
                "slope_mode":slope_v.get(),
                "slope_profile":slope_profiles[i].get("p"),
                "upslope_mode":upslope_vars[i]["on"].get(),
                "upslope_drop":upslope_vars[i]["drop"].get().strip() or "0",
                "upslope_high":(upslope_vars[i]["dir"].get().strip().upper() or "R")}
            if db["upslope_mode"]:
                try:
                    _ud = float(db["upslope_drop"])
                except Exception:
                    _ud = 0.0
                if _ud <= 0:
                    notebook.select(tab3_page)
                    messagebox.showwarning(
                        u"경고", u"{0}번 상부 경사 낙차(mm)를 입력하세요.".format(i + 1))
                    return None
                if db["upslope_high"] not in ("L", "R"):
                    notebook.select(tab3_page)
                    messagebox.showwarning(
                        u"경고",
                        u"{0}번 상부 경사 '높은쪽' 은 L 또는 R 이어야 합니다.".format(i + 1))
                    return None
            dongbari.append(db)

        return {"ok": True, "danmyun": danmyun, "dongbari": dongbari,
                "region": region_var.get().strip(),
                "site1": site1_var.get().strip(),
                "site2": site2_var.get().strip()}

    def on_confirm():
        got = collect()
        if got is None:
            return
        result.update(got)
        dialog.destroy()

    def on_apply_click(only=None):
        """창을 닫지 않고 실행. 입력값이 그대로 남아 값만 고쳐 다시 돌릴 수 있다.

        only 에 1-based 단면 번호를 주면 그 단면만 다시 돌린다.
        [적용] 버튼은 인자 없이 호출되므로 기존 동작 그대로다."""
        got = collect()
        if got is None:
            return
        result.update(got)
        if on_apply is None:
            messagebox.showinfo(u"알림", u"실행 콜백이 없습니다.", parent=dialog)
            return
        try:
            dialog.grab_release()
        except Exception:
            pass
        try:
            on_apply(got, only=only)
        finally:
            try:
                dialog.grab_set()
            except Exception:
                pass

    def on_cancel(): dialog.destroy()

    # 예전 아래쪽 버튼 줄: 툴바 / 메뉴 / 명령창으로 옮겨 화면에 안 붙인다 (기능은 같음)
    btn_frame=tk.Frame(dialog, bg=DK_BG)
    # [적용]: 창을 닫지 않고 실행 — 값 하나만 고쳐 바로 다시 돌릴 수 있다.
    dark_button(btn_frame,text=u"\uc801\uc6a9",command=on_apply_click,width=12,color="#2e7ea8").pack(side=tk.LEFT,padx=10)
    dark_button(btn_frame,text=u"\ud655\uc778",command=on_confirm,width=12,color=DK_GREEN).pack(side=tk.LEFT,padx=10)
    dark_button(btn_frame,text=u"\ucde8\uc18c",command=on_cancel,width=12,color=DK_RED).pack(side=tk.LEFT,padx=10)
    dark_button(btn_frame,text=u"\ubc30\uce58 \ubbf8\ub9ac\ubcf4\uae30",width=14,
              color="#2ea86e",
              command=lambda: show_preview_window(
                  entries_tab3, entries_tab1, total_qty, parent=dialog,
                  upslope_vars=upslope_vars, slope_profiles=slope_profiles,
                  stair_profiles=stair_profiles)
              ).pack(side=tk.LEFT,padx=10)

    # [배치 검토]: 전 단면을 브라우저로 본다 (엑셀/도면/MGT 안 건드림)
    def on_review_click():
        got = collect()
        if got is None:
            return
        review_open(got, parent=dialog)
    dark_button(btn_frame, text=u"배치 검토", width=12, color="#2a8f8f",
                command=on_review_click).pack(side=tk.LEFT, padx=10)
    # UI 3단계: 입력 탭을 모형공간처럼 + CAD 십자선
    try:
        cad_modelspace(dialog, notebook, [tab1_page, tab2, tab3_page])
    except Exception as _e:
        print(u"[UI] 모형공간 적용 실패: {0}".format(_e))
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


# ============================================================
# 메인
# ============================================================
# ============================================================
# 단축키 창 투명도 조절 (Ctrl+Alt+Z / X / 1~9 / A, 끄기 Ctrl+Alt+Q)
#   - 투명도 변경은 단축키 스레드에서 바로 처리 (ZWCAD 작도 중에도 동작)
#   - 화면 표시('투명도 60%')만 tkinter 로 넘김. 표시창은 포커스를 뺏지 않는다
#   - 끌 때 / 프로그램 종료 때 바꾼 창 전부 원래대로
# ============================================================
OPACITY_HOTKEY_ON = True     # False 면 동바리 프로그램에서 켜지 않음
OPH_STEP = 10                # 한 번에 바뀌는 양 (%)
OPH_MIN_PCT = 10             # 이보다 더 흐려지지 않음
OPH_OSD_MS = 700             # 화면 표시 시간 (ms)
OPH_WHEEL = True             # Alt + 마우스 휠 로 조절 (마우스 아래 창). False 면 끔
_OPH_WM_WHEEL = 0x8051       # 훅 -> 단축키 스레드 메시지 (WM_APP + 0x51)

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
                   if self.failed else (u"투명도 조절 켜짐  (Alt + 휠, 휠 클릭 = 원래대로)" if OPH_WHEEL
                                        else u"투명도 조절 켜짐  (Ctrl+Alt+Z / X, 끄기 Ctrl+Alt+Q)"))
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
            if OPH_WHEEL:
                print(u"[투명도] Alt + 휠 위 / 아래: 마우스 아래 창 선명하게 / 흐리게, "
                      u"Alt + 휠 클릭: 원래대로")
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


# ============================================================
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

    # 루트 윈도우 초기화 (simpledialog/messagebox 사용 전 필수)
    console_hide_and_tee()          # CMD 창 숨김 (출력은 logs/console_*.txt)
    root = tk.Tk()
    root.withdraw()  # 메인 창 숨김

    log_init()
    opacity_hotkey_start(root)      # 단축키 창 투명도 조절 (Ctrl+Alt+Z / X ...)

    try:
        print("="*50)
        print(u"견적서 + 동바리 통합 프로그램")
        print("="*50)

        jpg_path = None
        title = u""; items = []; bigo_list = []

        # AI 스캔 여부 선택
        use_ai = messagebox.askyesno(
            u"견적서 AI 스캔",
            u"견적서 이미지를 AI로 스캔하시겠습니까?\n\n"
            u"예 → 견적서 JPG 선택 후 AI 분석\n"
            u"아니오 → 스킵 (단면 수 직접 입력)",
            parent=root
        )

        if use_ai:
            jpg_path = select_jpg()
            if not jpg_path: print(u"취소"); return

        excel_path = select_excel()
        if not excel_path: print(u"취소"); return

        if use_ai:
            print(u"\n[분석 중] Claude AI 견적서 분석...")
            ai_failed = False
            data = {}
            try:
                data = analyze_image(jpg_path)
            except Exception as e:
                ai_failed = True
                print(u"AI 분석 실패: {0}".format(str(e)))

            title = data.get("title", "") if not ai_failed else u""
            items = data.get("items", []) if not ai_failed else []
            if title: print(u"제목: {0}".format(title))

            target_names = [u"\uc2dc\uc2a4\ud15c \ub3d9\ubc14\ub9ac", u"\uc2dc\uc2a4\ud15c \ub3d9\ubc14\ub9ac \ucd94\uac00"]
            total_qty = 0
            for item in items:
                if item.get("name", "").strip() in target_names:
                    try: total_qty += int(item.get("quantity", 0))
                    except: _log_exc(u"main")

            if ai_failed or total_qty == 0:
                reason = u"AI 분석에 실패했습니다." if ai_failed else u"AI가 단면 수를 인식하지 못했습니다."
                qty_str = tkinter.simpledialog.askstring(
                    u"\ub2e8\uba74 \uc218 \uc785\ub825",
                    u"{0}\n단면 수를 직접 입력하세요:".format(reason),
                    parent=root
                )
                if not qty_str: print(u"취소"); return
                try: total_qty = int(qty_str.strip())
                except:
                    messagebox.showerror(u"오류", u"숫자를 입력하세요.", parent=root); return
            else:
                confirmed = tkinter.simpledialog.askstring(
                    u"\ub2e8\uba74 \uc218 \ud655\uc778",
                    u"AI 인식 단면 수: {0}개\n맞으면 엔터, 다르면 수정 후 엔터:".format(total_qty),
                    initialvalue=str(total_qty),
                    parent=root
                )
                if confirmed is None: print(u"취소"); return
                try: total_qty = int(confirmed.strip())
                except:
                    messagebox.showerror(u"오류", u"숫자를 입력하세요.", parent=root); return

            for item in items:
                if item.get("name", "").strip() in target_names:
                    note = item.get("note", "").strip()
                    if not note: continue
                    for part in note.split(","):
                        part = re.sub(r"\(.*?\)", "", part).strip()
                        if part: bigo_list.append(part)

        else:
            # AI 스킵: 단면 수 직접 입력
            qty_str = tkinter.simpledialog.askstring(
                u"\ub2e8\uba74 \uc218 \uc785\ub825",
                u"단면 수를 직접 입력하세요:",
                parent=root
            )
            if not qty_str: print(u"취소"); return
            try: total_qty = int(qty_str.strip())
            except:
                messagebox.showerror(u"오류", u"숫자를 입력하세요.", parent=root); return

        display_qty = min(total_qty, 8)
        if total_qty > 8:
            messagebox.showwarning(u"알림", u"수량 {0}개 → 8개로 제한".format(total_qty), parent=root)
        if display_qty < 1:
            messagebox.showwarning(u"경고", u"단면 수가 0입니다.", parent=root); return
        print(u"단면 수: {0}".format(display_qty))

        # 통합 입력창 — [적용]을 누르면 창을 닫지 않고 실행하고,
        # [확인]을 누르면 실행 후 창을 닫는다.
        def _apply_cb(got, only=None):
            run_all(got, excel_path, total_qty, display_qty, parent=None,
                    only=only)

        inp=show_integrated_dialog(display_qty, bigo_list, title=title,
                                   on_apply=_apply_cb)
        if not inp["ok"]: print("취소"); return

        run_all(inp, excel_path, total_qty, display_qty, parent=root)

    except Exception as e:
        err = traceback.format_exc()
        print(u"[예상치 못한 오류]\n{0}".format(err))
        messagebox.showerror(u"\uc608\uc0c1\uce58 \ubabb\ud55c \uc624\ub958",
                             u"{0}\n\n{1}".format(str(e), err), parent=root)

    finally:
        opacity_hotkey_stop()       # 바꾼 창 전부 원래대로
        root.destroy()


if __name__=="__main__":
    main()
