# -*- coding: utf-8 -*-
"""
cleanup_stage1.py
[정리 1단계] 결과가 바뀌지 않는 코드 정리 (점검 보고서 L1 / L2 / H2 일부)

대상 : integrated.py (같은 폴더)
선행 : fix_upslope_free_odd.py 까지 적용본 (패치 1~37)

[하는 것]  도면 / MGT / 엑셀 결과는 그대로
  1) 안 쓰는 함수 8개 삭제
       read_stair_geometry_from_cad, read_stair_reference_y_from_cad (예전 R/T/N 계단 읽기),
       upper_slope_head_targets, slope_floor_levels, stair_beam_outline_prof,
       get_beam_gap_block, wall_tie_summary, apply_dark
  2) 오류를 조용히 삼키던 계산 / 데이터 경로 13곳에 경고 한 줄 (_log_exc)
       명령창 + logs/console_*.txt 에 '[경고] 위치: 오류' 로 남는다 (같은 오류는 한 번만).
       진행은 예전처럼 계속한다.
       위치: 계단실+보 -> 탭3 값 넘기기(3곳), 상부경사 미지지 계산, 배치 미리보기(3곳),
             배치 검토(4곳), 탭3 상태 판정, 견적서 AI 스캔 수량 읽기
  3) 메시지 / 주석
       데크 X 배치 실패 메시지 '...보다 컴니다' -> '...보다 작습니다'
       엑셀 최대 수평재 머리 주석을 실제 코드(슬래브 X -> BW, Y -> BT)에 맞춤
       지운 함수를 가리키던 주석 / 구역 제목 정리

안전 : 자체테스트 -> 앵커 전수 확인(각 1곳) -> 자동 백업 -> 치환 ->
       py_compile -> 실패 시 원복
사용 : python cleanup_stage1.py   (또는 더블클릭)
"""
import os
import sys
import shutil
import datetime
import py_compile

TARGET = "integrated.py"
GUARD = 'def _log_exc('
NEED = "# 도면과 같은 '어긋남 한 단' 포함"
ENCODINGS = ("utf-8", "cp949")

PATCHES = [
    (u"블록 1", r'''    root.destroy(); return path

# ============================================================
# 계단실: 도면에서 R/T/N/방향 읽기
# ============================================================
''', r'''    root.destroy(); return path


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
'''),
    (u"블록 2", r'''    ZWCAD에 붙어 사용자가 화면에서 드래그/클릭으로 선택한 Line/LWPolyline들의
    좌표를 읽어온다. read_stair_geometry_from_cad와 read_stair_reference_y_from_cad
    가 공통으로 쓰는 연결/선택/좌표추출 로직.

''', r'''    ZWCAD에 붙어 사용자가 화면에서 드래그/클릭으로 선택한 Line/LWPolyline들의
    좌표를 읽어온다. 단면읽기 / 평면읽기 / 상부읽기 / 하부읽기 / 계단 읽기가
    공통으로 쓰는 연결/선택/좌표추출 로직.

'''),
    (u"블록 3", r'''    return line_pairs, all_points


def read_stair_geometry_from_cad():
    """
    이미 열려있는 ZWCAD 세션에 붙어서, 사용자가 화면에서 계단 외곽선
    (수평 발판 구간 + 수직 단높이 구간이 지그재그로 이어진 Line/LWPolyline들)을
    드래그(또는 개별 클릭)로 선택하면, 그 좌표를 분석해 (R, T, N, direction)을
    역산해서 반환한다. 반드시 "단일 플라이트"(계단참을 넘지 않는 한 방향 구간)만
    선택해야 N이 정확히 그 플라이트의 단수로 계산된다.

    - 수평 구간(Y 일정, X만 변함) → 발판 폭 = T (계단참처럼 유독 넓은 구간은
      최빈값(mode) 계산에서 자연히 걸러짐)
    - 수직 구간(X 일정, Y만 변함) → 단높이 = R
    - 수직 구간 개수 → 단수 N
    - Y가 커질수록 X도 커지면 "LR", Y가 커질수록 X가 작아지면 "RL"

    성공 시 (R, T, N, direction, y_min) 반환. y_min은 선택 영역의 절대 Y좌표
    최솟값으로, B-B 등 다른 플라이트와의 높이 오프셋을 계산할 때 기준점으로 쓴다.
    취소/실패 시 None.
    """
    line_pairs, all_points = _pick_cad_line_points()
    if line_pairs is None:
        return None

    tread_lengths = []
    riser_heights = []
    for (x1,y1),(x2,y2) in line_pairs:
        dx = abs(x2-x1); dy = abs(y2-y1)
        if dy < 1e-3 and dx > 1e-3:
            tread_lengths.append(dx)
        elif dx < 1e-3 and dy > 1e-3:
            riser_heights.append(dy)

    if not riser_heights:
        messagebox.showwarning(u"\uc778\uc2dd \uc2e4\ud328",
            u"\uc218\uc9c1(\ub2e8\ub192\uc774) \uad6c\uac04\uc744 \ucc3e\uc9c0 \ubabb\ud588\uc2b5\ub2c8\ub2e4.\n"
            u"\uc120\ud0dd\ud55c \uc120\uc774 \uacc4\ub2e8 \uc678\uacfd\uc120(\uc218\ud3c9/\uc218\uc9c1 \uc9c0\uadf8\uc7ac\uadf8)\uc778\uc9c0 \ud655\uc778\ud558\uc138\uc694.")
        return None

    from collections import Counter
    def _mode_round(vals, nd=1):
        rounded = [round(v, nd) for v in vals]
        return Counter(rounded).most_common(1)[0][0]

    R = _mode_round(riser_heights)
    T = _mode_round(tread_lengths) if tread_lengths else None
    N = len(riser_heights)

    uniq_points = list(set(all_points))
    ys_all = [p[1] for p in uniq_points]
    y_min = min(ys_all); y_max = max(ys_all)
    x_at_ymin = [p[0] for p in uniq_points if abs(p[1]-y_min) < 1e-3]
    x_at_ymax = [p[0] for p in uniq_points if abs(p[1]-y_max) < 1e-3]
    x_low = sum(x_at_ymin)/len(x_at_ymin)
    x_high = sum(x_at_ymax)/len(x_at_ymax)
    direction = "LR" if x_high > x_low else "RL"

    return R, T, N, direction, y_min


def read_stair_reference_y_from_cad():
    """
    B-B(또는 다른 플라이트) 외곽선을 화면에서 선택받아, 그 절대 Y좌표
    최솟값만 반환한다. R/T/N 패턴 분석은 하지 않음 — A-A와 B-B가 실제로
    몇 mm 높이차가 나는지를, 같은 도면 좌표계 안에서 두 선택의 Y최솟값을
    비교해 정확히(계단참 폭이나 플라이트별 단수가 달라도) 구하기 위한 용도.

    성공 시 y_min(float) 반환, 취소/실패 시 None.
    """
    line_pairs, all_points = _pick_cad_line_points()
    if line_pairs is None:
        return None
    return min(p[1] for p in all_points)

''', r'''    return line_pairs, all_points

'''),
    (u"블록 4", r'''def get_h_block_name_section(spacing):
    # 비표준 길이는 _H{길이} (get_beam_gap_block 과 같은 명명 규칙)
    mapping={1219:"_H12",914:"_H09",609:"_H06",305:"_H03"}
''', r'''def get_h_block_name_section(spacing):
    # 비표준 길이는 _H{길이} (비표준 길이 블록 명명 규칙)
    mapping={1219:"_H12",914:"_H09",609:"_H06",305:"_H03"}
'''),
    (u"블록 5", r'''    return rep


def wall_tie_summary(conf, nx, ny, n_z):
    """창에 뿌릴 한 줄 요약."""
    if not conf:
        return u"꺼짐"
    pts = wall_tie_points(nx, ny, n_z, conf["faces"], conf["z_multi"])
    fs = u", ".join(WALL_TIE_FACE_NAME[f] for f in WALL_TIE_FACES
                    if conf["faces"].get(f))
    zs = wall_tie_z_indices(n_z, conf["z_multi"])
    return u"{0} / 거리 {1:.0f} / Z {2}단 / 총 {3}개".format(
        fs, conf["dist"], len(zs), len(pts))

''', r'''    return rep

'''),
    (u"블록 6", r'''
def stair_beam_outline_prof(prof):
    """draw_stair_outline_profile 이 받는 형태로 포장한다(유효바닥 기준)."""
    seg = stair_beam_eff_seg(prof)
    if not seg:
        return None
    return {"seg": seg, "x_min": seg[0][0], "x_max": seg[-1][1],
            "width": seg[-1][1] - seg[0][0],
            "y_min": min(s[2] for s in seg),
            "y_max": max(s[2] for s in seg)}


def stair_beam_read_from_cad(beam_hint=None):
''', r'''
def stair_beam_read_from_cad(beam_hint=None):
'''),
    (u"블록 7", r'''                n += 1
        except Exception:
            pass
    return n

''', r'''                n += 1
        except Exception:
            _log_exc(u"_sb_push_to_tab3")
    return n

'''),
    (u"블록 8", r'''            done.append((label, val))
        except Exception:
            pass

    _set("ls", "{0:.0f}".format(L["ls"]), u"탭3 LS")
''', r'''            done.append((label, val))
        except Exception:
            _log_exc(u"_set")

    _set("ls", "{0:.0f}".format(L["ls"]), u"탭3 LS")
'''),
    (u"블록 9", r'''        except Exception:
            pass
    return done
''', r'''        except Exception:
            _log_exc(u"_sb_push_derived")
    return done
'''),
    (u"블록 10", r'''


# ============================================================
# 상부 경사 (하부 평평 / 상부만 경사)
''', r'''

# ============================================================
# 상부 경사 (하부 평평 / 상부만 경사)
'''),
    (u"블록 11", r'''    return cands[0]


def upper_slope_head_targets(prof, h_coords, base_y, form_h=UPSLOPE_FORM_H):
    """
    상부 경사 프로파일(= 슬래브 하단선)에서 수직재 위치별
    "유헤드 상단 목표 레벨"을 구한다.

    prof     : build_slope_profile() 결과
    h_coords : 수직재 지역 X 좌표 (0 ~ prof["width"])
    base_y   : 바닥 절대 Y (상부 경사는 하부가 평탄하므로 전 구간 동일)
    반환     : {x(float): 레벨(mm, 바닥=0 기준)}
    """
    levels = {}
    rows = []
    for x in h_coords:
        xf = float(x)
        ax = prof["x_min"] + xf
        y  = slope_level_at(prof, ax)
        lv = (y - float(base_y)) - float(form_h)
        levels[xf] = lv
        rows.append([xf, ax, y - float(base_y), lv])
    try:
        dlog_table("UPSLOPE_TARGET",
                   ["x", "abs_x", "slab_bottom", "head_top"], rows)
    except Exception:
        pass
    return levels

''', r'''    return cands[0]

'''),
    (u"블록 12", r'''        except Exception:
            pass
        _sp.append(lv)
''', r'''        except Exception:
            _log_exc(u"upslope_free_lengths")
        _sp.append(lv)
'''),
    (u"블록 13", r'''
def get_beam_gap_block(beam_gap,upper_beam,direction="section"):
    gap_int=int(beam_gap)
    STANDARD=[305,609,914,1219]
    if upper_beam>0 or gap_int not in STANDARD:
        if direction=="section": return "_H{0}".format(gap_int)
        elif direction=="h": return "_H{0}_h".format(gap_int)
        else: return "_H{0}_v".format(gap_int)
    else:
        # 실제 gap 크기에 맞는 표준 블록 사용(기존 하드코딩 _H03 버그 수정)
        base = get_h_block_name_section(gap_int)
        if direction=="section": return base
        elif direction=="h": return base+"_h"
        else: return base+"_v"

def draw_beam_connect(ms,sec_ox,oy,sec_beam,last_left_x,first_right_x,beam_gap,upper_beam,beam_half=304.5,is_deck=False,beam_gap_r=None):
''', r'''
def draw_beam_connect(ms,sec_ox,oy,sec_beam,last_left_x,first_right_x,beam_gap,upper_beam,beam_half=304.5,is_deck=False,beam_gap_r=None):
'''),
    (u"블록 14", r'''    return lines


''', r'''    return lines

'''),
    (u"블록 15", r'''    return s[3]


def slope_floor_levels(prof, h_coords, base_y):
    """수직재 지역 X좌표(0~width) 각각의 바닥 레벨. base_y 를 0 기준으로 한다."""
    levels = {}
    rows = []
    for x in h_coords:
        xf = float(x)
        ax = prof["x_min"] + xf
        y = slope_level_at(prof, ax)
        levels[xf] = y - base_y
        rows.append([xf, ax, y - base_y])
    try:
        dlog_table("SLOPE_LEVELS", ["x", "abs_x", "level"], rows)
    except Exception:
        pass
    return levels

''', r'''    return s[3]

'''),
    (u"블록 16", r'''                  u"  LS={2}, RS={3}, \ubcf4\ud3ed={4}, beam_gap={5}, \ubcf4 \ud558\ubd80 \ubc18\ud3ed={6:.1f}\n"
                  u"  → LS/RS \uac00 (beam_gap + \ubcf4\ud558\ubd80\ubc18\ud3ed - \ubcf4\ud3ed/2) \ubcf4\ub2e4 \ucef4\ub2c8\ub2e4. "
                  u"LS \ub610\ub294 RS\ub97c \ub298\ub9ac\uc138\uc694.".format(
''', r'''                  u"  LS={2}, RS={3}, \ubcf4\ud3ed={4}, beam_gap={5}, \ubcf4 \ud558\ubd80 \ubc18\ud3ed={6:.1f}\n"
                  u"  → LS/RS \uac00 (beam_gap + \ubcf4\ud558\ubd80\ubc18\ud3ed - \ubcf4\ud3ed/2) \ubcf4\ub2e4 \uc791\uc2b5\ub2c8\ub2e4. "
                  u"LS \ub610\ub294 RS\ub97c \ub298\ub9ac\uc138\uc694.".format(
'''),
    (u"블록 17", r'''    # 단면 N번: slab_row=171+(N-1)*2, bo_row=172+(N-1)*2
    # 슬래브 X최대 → BT{slab_row}, Y최대 → BW{slab_row}  (보 유무 관계없이 동일)
    # 보 하부 X최대 → BT{bo_row},   Y최대 → BW{bo_row}   (보 있는 경우만)
''', r'''    # 단면 N번: slab_row=171+(N-1)*2, bo_row=172+(N-1)*2
    # 슬래브 X최대 → BW{slab_row}, Y최대 → BT{slab_row}  (보 유무 관계없이 동일)
    # 보 하부 X최대 → BT{bo_row},   Y최대 → BW{bo_row}   (보 있는 경우만)
'''),
    (u"블록 18", r'''        except Exception:
            pass
        _slope_p   = (slope_profiles[i].get("p")
''', r'''        except Exception:
            _log_exc(u"show_preview_window")
        _slope_p   = (slope_profiles[i].get("p")
'''),
    (u"블록 19", r'''                except Exception:
                    pass

''', r'''                except Exception:
                    _log_exc(u"show_preview_window")

'''),
    (u"블록 20", r'''                except Exception:
                    pass
            sec_high = calc_stair_section(h, st, jack_user=jack_user)
''', r'''                except Exception:
                    _log_exc(u"show_preview_window")
            sec_high = calc_stair_section(h, st, jack_user=jack_user)
'''),
    (u"블록 21", r'''    cv.pack(side=tk.LEFT, padx=(2, 4))

def apply_dark(widget, bg=DK_BG2, fg=DK_FG, **kw):
    try: widget.config(bg=bg, fg=fg, **kw)
    except: pass

''', r'''    cv.pack(side=tk.LEFT, padx=(2, 4))

'''),
    (u"블록 22", r'''                         "gap2": float(length) - float(gap) - sum(sp)})
        except Exception:
            pass
        return None

''', r'''                         "gap2": float(length) - float(gap) - sum(sp)})
        except Exception:
            _log_exc(u"_rec_dims_plan")
        return None

'''),
    (u"블록 23", r'''        spacing = [float(s) for s in SPACING]
    except Exception:
        pass

    attach = {}
''', r'''        spacing = [float(s) for s in SPACING]
    except Exception:
        _log_exc(u"review_classify")

    attach = {}
'''),
    (u"블록 24", r'''    except Exception:
        pass
    members = columns = None
''', r'''    except Exception:
        _log_exc(u"review_build_section")
    members = columns = None
'''),
    (u"블록 25", r'''        except Exception:
            pass
        out["sections"].append(review_build_section(d, i + 1))
''', r'''        except Exception:
            _log_exc(u"review_build")
        out["sections"].append(review_build_section(d, i + 1))
'''),
    (u"블록 26", r'''                    _h2 = h - (min(_rw.values()) - _pr["y_min"])
            except Exception:
                pass

        # ── 배치 ──
''', r'''                    _h2 = h - (min(_rw.values()) - _pr["y_min"])
            except Exception:
                _log_exc(u"_tab3_status_of")

        # ── 배치 ──
'''),
    (u"블록 27", r'''


# ============================================================
# CMD(콘솔) 창 숨김 + 출력은 로그 파일 / UI 명령창으로
''', r'''

# ============================================================
# CMD(콘솔) 창 숨김 + 출력은 로그 파일 / UI 명령창으로
'''),
    (u"블록 28", r'''                    try: total_qty += int(item.get("quantity", 0))
                    except: pass

''', r'''                    try: total_qty += int(item.get("quantity", 0))
                    except: _log_exc(u"main")

'''),
]


def selftest():
    print(u"[자체테스트]")
    ok = True
    olds = [o for _n, o, _w in PATCHES]
    if len(set(olds)) != len(olds):
        print(u"   X  앵커 중복"); ok = False
    for _n, o, w in PATCHES:
        if w.count(GUARD) and o.count(GUARD):
            print(u"   X  가드 문자열이 원본에도 있음"); ok = False
    if ok:
        print(u"   O  치환 블록 {0}개, 서로 겹치지 않음".format(len(PATCHES)))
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
        print(u"[중단] fix_upslope_free_odd.py 까지 먼저 적용하세요.")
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
    print(u"[완료] 1단계 정리 끝 - 안 쓰는 함수 8개 삭제, 경고 13곳, 메시지 / 주석 정리 (결과 불변).")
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
