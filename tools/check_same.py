# -*- coding: utf-8 -*-
"""
check_same.py
지금 integrated.py 가 Claude 쪽 재구성본과 같은지 확인한다. 파일은 안 건드린다.

비교 방법
  - 줄끝(CRLF/LF) 차이는 무시한다 (윈도우에서 저장하면 CRLF 가 된다)
  - API_KEY = ... 줄은 빼고 계산한다 (키 값이 달라도 같은 것으로 본다)
  - 패치별 적용 여부도 함께 보여준다
사용 : integrated.py 와 같은 폴더에서 python check_same.py  (또는 더블클릭)
"""
import hashlib, os, sys

TARGET = "integrated.py"

KNOWN = {
    "__HASHES__": {
        "62f8646fca39cb1c": u"패치 0개 (기준본)",
        "b57418fd7dbd36c7": u"패치 1~1 적용 (마지막: apply_stair_beam_core)",
        "1b97b392cea39c6f": u"패치 1~2 적용 (마지막: apply_stair_beam_full)",
        "3ad795764c5ce49d": u"패치 1~3 적용 (마지막: apply_stair_beam_autofill)",
        "dc7d281fc57b6b27": u"패치 1~4 적용 (마지막: apply_stair_beam_pushback)",
        "79100227f68a3e1f": u"패치 1~5 적용 (마지막: apply_rerun_one)",
        "0f1dd65ec228ee59": u"패치 1~6 적용 (마지막: apply_wall_tie_1_input)",
        "71bbf86bc1e7f125": u"패치 1~7 적용 (마지막: fix_sb_tabvars_order)",
        "536a84ef76ba84f2": u"패치 1~8 적용 (마지막: fix_wall_tie_check)",
        "0b4ccdf6c52a015c": u"패치 1~9 적용 (마지막: apply_wall_tie_2_mgt)",
        "0c6df9d7906c86ba": u"패치 1~10 적용 (마지막: apply_wall_tie_2b_wind)",
        "6f5b28181d3beaf7": u"패치 1~11 적용 (마지막: apply_review_viewer)",
        "06c59b9d4bf3ce2b": u"패치 1~12 적용 (마지막: apply_wall_tie_3_draw)",
        "c1bf1fd788b0f021": u"패치 1~13 적용 (마지막: fix_stair_mid_slab)",
        "696894b14f0be9ab": u"패치 1~14 적용 (마지막: fix_mgt_y_brace)",
        "d9a61c4218779244": u"패치 1~15 적용 (마지막: fix_stair_detail_blocks)",
        "c3884b4b972f061d": u"패치 1~16 적용 (마지막: apply_wall_tie_4_excel)",
        "1c7d5a3bd44f78cb": u"패치 1~17 적용 (마지막: fix_stair_beam_link_check)",
        "f688906f418d1c62": u"패치 1~18 적용 (마지막: apply_stair_beam_mgt)",
        "50096e0e143667e3": u"패치 1~19 적용 (마지막: fix_stair_beam_nosing)",
        "0f60d4f5223f68eb": u"패치 1~20 적용 (마지막: fix_stair_beam_status)",
        "cc32c86c7f0f8484": u"패치 1~21 적용 (마지막: apply_stair_beam_cc_tallest 1판 - 2판으로 다시 실행 필요)",
        "1cd57516f36aceb1": u"패치 1~21 적용 (마지막: apply_stair_beam_cc_tallest 2판)",
        "27d5010714eb95d1": u"패치 1~22 적용 (마지막: fix_stair_beam_bb_align)",
        "0fd156d9de749785": u"패치 1~23 적용 (마지막: apply_stair_beam_ls_rs)",
        "934ebac3165bc848": u"패치 1~24 적용 (마지막: fix_stair_section_dims)",
        "03c0a0cacadac425": u"패치 1~25 적용 (마지막: fix_excel_stair_values)",
        "425cb0b7d8812b61": u"패치 1~26 적용 (마지막: apply_upslope_beam_1_read)",
        "e34bd7a72cdfd6c6": u"패치 1~27 적용 (마지막: apply_upslope_beam_2_draw)",
        "7028d458fb4cd793": u"패치 1~28 적용 (마지막: apply_upslope_beam_3_excel)",
        "ffb29c9aba8c0771": u"패치 1~29 적용 (마지막: fix_section_read_lines)",
        "bd153b624d71466f": u"패치 1~30 적용 (마지막: fix_plan_read_panels)",
        "621f2f4d9526237d": u"패치 1~31 적용 (마지막: apply_opacity_hotkey)",
        "ad6bc98400315f63": u"패치 1~32 적용 (마지막: apply_hide_console)",
        "319913ba0a17e537": u"패치 1~33 적용 (마지막: apply_ui_1_shell)",
        "f9c120b0c08eda8a": u"패치 1~34 적용 (마지막: apply_ui_2_review)",
        "fa3b9d0a3324a98d": u"패치 1~35 적용 (마지막: apply_ui_3_modelspace)",
        "02450b9deaebb2ea": u"패치 1~36 적용 (마지막: fix_ui_cad_cursor)",
        "11621b13ce78810a": u"패치 1~37 적용 (마지막: fix_upslope_free_odd)",
        "e343947b5efa352e": u"패치 1~38 적용 (마지막: cleanup_stage1)",
        "d124b685197b7b19": u"패치 1~39 적용 (마지막: fix_stair_y_mix)",
        "3dacb46198129f8e": u"패치 1~40 적용 (마지막: fix_opacity_wheel)",
        "8e9e7f357e1b0c10": u"패치 1~41 적용 (마지막: apply_case_1_core)",
        "d16a27c9840ebf33": u"패치 1~42 적용 (마지막: apply_case_2_autoread)",
        "6deebe8dd2a3977b": u"패치 1~43 적용 (마지막: fix_case_stair_detect)",
        "d66e7912565b734c": u"패치 1~44 적용 (마지막: fix_case_stair_ab)",
        "6e3cba07f02e8e53": u"패치 1~45 적용 (마지막: fix_stair_y_fallback)",
        "ee0fc6b847350ff2": u"패치 1~46 적용 (마지막: fix_stair_bb_rise)",
        "a0bcde4b77a8ab9c": u"패치 1~47 적용 (마지막: fix_stair_outline_dims)",
        "d081ffba87ed7d3e": u"패치 1~48 적용 (마지막: apply_case_3_picker)",
        "cf4a9da5194ee9d4": u"패치 1~49 적용 (마지막: apply_beam_form_detail)",
        "90a68655bd41345b": u"패치 1~50 적용 (마지막: apply_beam_form_blocks)",
        "502e9f2199c76f0f": u"패치 1~51 적용 (마지막: apply_beam_form_clip)",
        "05458a8261e894bb": u"패치 1~52 적용 (마지막: apply_beam_form_clip2)",
        "9243aa7fee299038": u"패치 1~53 적용 (마지막: fix_stair_two_flights)",
        "2848344656598931": u"패치 1~54 적용 (마지막: fix_cancel_no_rerun)",
        "ac2cf3063adbfca3": u"패치 1~55 적용 (마지막: apply_beam_form_ply_ext)",
        "d9ee9c1dcf8f3a7b": u"패치 1~56 적용 (마지막: apply_beam_form_slope_clip)",
        "05bae2a41c6bcf39": u"패치 1~57 적용 (마지막: fix_xclip_deferred)",
        "d85ff295ec42ecfb": u"패치 1~58 적용 (마지막: fix_stair_beam_bb_joist)",
        "730715764aa53161": u"패치 1~59 적용 (마지막: apply_beam_form_deck)",
        "dc11c90d82d4e561": u"패치 1~60 적용 (마지막: apply_joist_spacing_input)",
        "c9a764800e9d17fe": u"패치 1~61 적용 (마지막: apply_slab_lr_thickness)",
        "0d7dcf566da0a4b5": u"패치 1~62 적용 (마지막: apply_deck_ss_and_thick_dims)",
        "a85dfc3f6401bcec": u"패치 1~63 적용 (마지막: fix_stair_mid_slab_autoread)",
        "61c3418bb78178ba": u"패치 1~64 적용 (마지막: fix_stair_two_landings)",
        "538f900981a3b54a": u"패치 1~65 적용 (마지막: apply_stair_cc_default_high)",
        "4d8aa745fefaa33b": u"패치 1~66 적용 (마지막: apply_excel_copy_to_mgt)",
        "f700c8cfe3226060": u"패치 1~67 적용 (마지막: fix_slope_beam_height_read)",
        "4f0dfbf17d78f214": u"패치 1~68 적용 (마지막: apply_beam_side_spacing_input)",
        "aad49a0181b3b3a0": u"패치 1~69 적용 (마지막: apply_wall_tie_color6)",
        "e4c2e7f85b90d187": u"패치 1~70 적용 (마지막: apply_excel_bracket_path)",
        "9b96fae325758249": u"패치 1~71 적용 (마지막: apply_one_side_slab_beam)",
        "1b5de471a05c0a67": u"패치 1~72 적용 (마지막: apply_one_side_slab_slx)",
        "7b9be9ecb74628a8": u"패치 1~73 적용 (마지막: apply_one_side_slab_status)",
        "e8bcdfcbfd64879c": u"패치 1~74 적용 (마지막: apply_one_side_slab_count)",
        "f5fee9e2317a154a": u"패치 1~75 적용 (마지막: apply_upslope_polyline)",
        "e718cd50813b1591": u"패치 1~76 적용 (마지막: apply_preview_upslope_beam)",
        "f4b1b80aced6b398": u"패치 1~77 적용 (마지막: apply_stair_return_pair)",
        "725e1f40adfc2aa6": u"패치 1~78 적용 (마지막: apply_bb_floor_slope)",
        "fa5c0fa4e795d8dd": u"패치 1~79 적용 (마지막: apply_stair_wall_gap)",
        "8fa1ca02f1d53e2e": u"패치 1~80 적용 (마지막: apply_stair_zone_revert)",
        "e7c69470a799ea4f": u"패치 1~81 적용 (마지막: apply_bb_floor_preview)",
        "ed003ced7db67b9e": u"패치 1~82 적용 (마지막: apply_bb_floor_mgt_brace)",
        "6ca59e373cd05e31": u"패치 1~83 적용 (마지막: apply_stair_jack_fit)",
        "defd0b0242e87008": u"패치 1~84 적용 (마지막: apply_bb_floor_wt_slab)",
    },
}

PATCHES = [
    ("apply_stair_beam_core.py",      "stair_beam_split_slab"),
    ("apply_stair_beam_full.py",      "draw_dongbari_stair_beam"),
    ("apply_stair_beam_autofill.py",  "_sb_pull_from_tab3"),
    ("apply_stair_beam_pushback.py",  "_sb_push_derived"),
    ("apply_rerun_one.py",            "_RERUN_CURSOR"),
    ("apply_wall_tie_1_input.py",     "wall_tie_points"),
    ("fix_sb_tabvars_order.py",       '_sb_tabvars["slope_mode"]'),
    ("fix_wall_tie_check.py",         "# 체크박스는 글씨를 못 받는다"),
    ("apply_wall_tie_2_mgt.py",       "wall_tie_elem_line"),
    ("apply_wall_tie_2b_wind.py",     "벽연결재에도 풍하중을 건다"),
    ("apply_review_viewer.py",        "def review_record_section("),
    ("apply_wall_tie_3_draw.py",      "def draw_wall_ties("),
    ("fix_stair_mid_slab.py",         "def stair_profile_normalize("),
    ("fix_mgt_y_brace.py",            "def mgt_y_brace_class("),
    ("fix_stair_detail_blocks.py",    "def _ss_floor_rise("),
    ("apply_wall_tie_4_excel.py",     "def wall_tie_active("),
    ("fix_stair_beam_link_check.py",  "def beam_gap_link_levels("),
    ("apply_stair_beam_mgt.py",       "def generate_mgt_stair_beam("),
    ("fix_stair_beam_nosing.py",      "def stair_beam_level_bumped("),
    ("fix_stair_beam_status.py",      "def stair_beam_status("),
    ("apply_stair_beam_cc_tallest.py", "def stair_beam_cc_x("),
    ("  └ C-C 2판(슬래브 쪽)",         'STAIR_BEAM_CC_MODE = "tallest_slab"'),
    ("fix_stair_beam_bb_align.py",    "def stair_beam_bb_shift("),
    ("apply_stair_beam_ls_rs.py",     '"ls_user"'),
    ("fix_stair_section_dims.py",     "def section_dims_col("),
    ("fix_excel_stair_values.py",     "def excel_layout_values("),
    ("apply_upslope_beam_1_read.py",  "def upslope_detect_beam("),
    ("apply_upslope_beam_2_draw.py",  "def upslope_beam_layout("),
    ("apply_upslope_beam_3_excel.py", "def upslope_beam_status("),
    ("fix_section_read_lines.py",     "def build_section_geometry_lines("),
    ("fix_plan_read_panels.py",       "def build_plan_panels("),
    ("apply_opacity_hotkey.py",       "class OpacityHotkey("),
    ("apply_hide_console.py",         "def console_hide_and_tee("),
    ("apply_ui_1_shell.py",           "def cad_tool_icon("),
    ("apply_ui_2_review.py",          "UI 2단계: 명령창 / 상태바"),
    ("apply_ui_3_modelspace.py",      "def cad_modelspace("),
    ("fix_ui_cad_cursor.py",          "def cad_cursor_file("),
    ("fix_upslope_free_odd.py",       "# 도면과 같은 '어긋남 한 단' 포함"),
    ("apply_case_3_picker.py",        "def _make_case_pick("),
    ("apply_beam_form_detail.py",     "def draw_beam_form_detail("),
    ("apply_beam_form_blocks.py",     "BEAM_FORM_EURO_L"),
    ("apply_beam_form_clip.py",       "BEAM_FORM_EURO_CLIP"),
    ("apply_beam_form_clip2.py",      "BEAM_FORM_CLIP_PL_COLOR"),
    ("fix_stair_two_flights.py",      "def find_stair_flights("),
    ("fix_cancel_no_rerun.py",        "# 취소 / 창 X: [적용] 이 남긴 ok 를 지운다"),
    ("apply_beam_form_ply_ext.py",    "BEAM_FORM_PLY_EXT"),
    ("apply_beam_form_slope_clip.py", "def xclip_block_poly("),
    ("fix_xclip_deferred.py",         "def xclip_flush("),
    ("fix_stair_beam_bb_joist.py",    "joist=True)       # A-A / B-B 둘 다 X 방향 단면"),
    ("apply_beam_form_deck.py",       "BEAM_FORM_DECK"),
    ("apply_joist_spacing_input.py",  "def joist_sp_apply("),
    ("apply_slab_lr_thickness.py",    "def slab_lr_parse("),
    ("apply_deck_ss_and_thick_dims.py", "def draw_section_ss_blocks_deck("),
    ("fix_stair_mid_slab_autoread.py", "def stair_mid_slab_lines("),
    ("fix_stair_two_landings.py",     "# 계단참을 두 줄(한 단 차이)로 그린 도면"),
    ("apply_stair_cc_default_high.py", "# C-C 절단 위치: 기본 H (패치 65)"),
    ("apply_excel_copy_to_mgt.py",    "def excel_copy_to_mgt("),
    ("fix_slope_beam_height_read.py", "# 보 하단 = 보 폭 구간 안의 수평선 (패치 67)"),
    ("apply_beam_side_spacing_input.py", "def beam_sp_parse("),
    ("apply_wall_tie_color6.py", "WALL_TIE_COLOR  = 6          # 도면 색(ACI) (패치 69)"),
    ("apply_excel_bracket_path.py", "def excel_work_copy("),
    ("apply_one_side_slab_beam.py", "def slab_side_flags("),
    ("apply_one_side_slab_slx.py", "_nsx = [len(c) for c in (left_coords, right_coords) if c]"),
    ("apply_one_side_slab_status.py", "_one_side and not _sides[0]"),
    ("apply_one_side_slab_count.py", "_sam_one and not _sam_sides[0]"),
    ("apply_upslope_polyline.py", "def upslope_read_prof("),
    ("apply_preview_upslope_beam.py", "# 상부경사+보: 도면 / 탭3 상태 색과 같은 upslope_beam_layout (패치 76)"),
    ("apply_stair_return_pair.py", "def stair_pair_prepare("),
    ("apply_bb_floor_slope.py", "def build_bb_floor_profile("),
    ("apply_stair_wall_gap.py", "_z = 1 if gap < 200.0 - 1e-6 else 0"),
    ("apply_stair_zone_revert.py", "STAIR_PAIR_ZONE_MIN = 600.0  # 위 계단 맨 위 바닥 폭이 이 이상"),
    ("apply_bb_floor_preview.py", "def bb_floor_preview("),
    ("apply_bb_floor_mgt_brace.py", "패치 82: 하부 가변 링크(yext)는 바닥이 다른 바로 그 이웃 사이에만"),
    ("apply_stair_jack_fit.py", "def stair_jack_fit("),
    ("apply_bb_floor_wt_slab.py", "floor_y=None, wall_tie=None, slab_only=False):"),
]


def norm_hash(raw):
    txt = raw.replace(b"\r\n", b"\n").replace(b"\r", b"\n")
    keep = [ln for ln in txt.split(b"\n")
            if not ln.lstrip().startswith(b"API_KEY")]
    return hashlib.sha256(b"\n".join(keep)).hexdigest()[:16]


def main():
    if not os.path.exists(TARGET):
        print(u"[중단] integrated.py 가 있는 폴더에서 실행하세요."); return 1
    raw = open(TARGET, "rb").read()
    src = raw.decode("utf-8", "replace")
    print(u"[대상] integrated.py  {0:,} bytes".format(len(raw)))
    print("")
    n = 0
    for fn, g in PATCHES:
        on = g in src
        n += on
        print(u"   {0}  {1}".format(u"O" if on else u"·", fn))
    print(u"\n   적용 {0} / {1}".format(n, len(PATCHES)))
    h = norm_hash(raw)
    print(u"\n[비교값] {0}".format(h))
    hit = KNOWN["__HASHES__"].get(h) if KNOWN["__HASHES__"] else None
    if hit:
        print(u"   => Claude 재구성본과 같습니다 ({0})".format(hit))
    else:
        print(u"   => 재구성본 어느 단계와도 다릅니다. 직접 고치신 곳이 있거나")
        print(u"      패치 순서가 다릅니다. 이 경우 파일을 보내주세요.")
    return 0


if __name__ == "__main__":
    _rc = 1
    try:
        _rc = main()
    except Exception:
        import traceback; traceback.print_exc()
    try:
        input(u"\n계속하려면 Enter 를 누르세요...")
    except Exception:
        pass
    sys.exit(_rc)
