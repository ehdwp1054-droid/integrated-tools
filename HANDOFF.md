# HANDOFF.md — 지금까지의 작업 인수인계 (2026-11-26)

claude.ai 대화에서 진행한 내용 요약. 다음 작업자(Claude Code)가 이어받기 위한 문서.

## 지금 상태 (한눈에)
- 기준 파일: 패치 1~47 적용 `integrated.py`. 패치 스크립트는 `tools/patches/` (24~47).
- **사용자 확인 대기**: 패치 47 (계단실 외곽 박스 / 세로 치수) 을 실제 ZWCAD 에서 확인 중.
  치수 글자가 아직 겹치면 그 부분 캡처를 받아 치수선 간격 조정.
- 다음 후보: 케이스 2단계 2차 (탭3 '케이스' 선택칸 + 체크박스 정리) → 이후 UI 배치 개편.

## 패치 이력 (24~47)
| # | 파일 | 내용 |
|---|---|---|
| 24 | fix_stair_section_dims | 계단 B-B 세로 치수를 실제 가장 높은 수직재 기준으로 |
| 25 | fix_excel_stair_values | `excel_layout_values(db)` — 계단 / 계단+보 엑셀 값 |
| 26 | apply_upslope_beam_1_read | 상부경사+보: CAD 에서 보까지 읽기 |
| 27 | apply_upslope_beam_2_draw | 상부경사+보 도면 / MGT (`upslope_beam_layout`) |
| 28 | apply_upslope_beam_3_excel | 상부경사+보 엑셀 / 탭3 상태색 |
| 29 | fix_section_read_lines | 선이 복잡한 단면 읽기 (선 역할 분석) |
| 30 | fix_plan_read_panels | 평면읽기: 패널 인식, YS = 짧은 패널 + 경고 |
| 31 | apply_opacity_hotkey | 창 투명도 단축키 내장 |
| 32 | apply_hide_console | CMD 창 숨김 + 로그 파일 |
| 33~36 | apply_ui_1_shell / ui_2_review / ui_3_modelspace / fix_ui_cad_cursor | ZWCAD 스타일 UI, 검토 브라우저, 모형공간, CAD 커서 |
| 37 | fix_upslope_free_odd | 상부경사 자유장에 '어긋남 한 단' 포함 |
| 38 | cleanup_stage1 | 정리 1단계: 안 쓰는 함수 8개 삭제, `_log_exc`, 오타 (결과 불변) |
| 39 | fix_stair_y_mix | 계단실 Y 배치 실패율 67~73% → 0% (혼합 탐색 + 실패 알림) |
| 40 | fix_opacity_wheel | 투명도 Alt + 마우스 휠 (마우스 아래 창) |
| 41 | apply_case_1_core | 케이스 판정 `section_case` 한 곳으로 (결과 불변) |
| 42 | apply_case_2_autoread | 단면읽기 하나로 케이스 자동 판별, 하부/상부/A-A 버튼 숨김 |
| 43 | fix_case_stair_detect | 실제 도면 계단이 '보' 로 판별되던 문제: 선 기울기 정리 + 디딤판 사슬 |
| 44 | fix_case_stair_ab | 계단이면 A-A(앞) / B-B(뒤) 매번 질문, B-B 버튼도 숨김 |
| 45 | fix_stair_y_fallback | C-C 21@305 문제: 조건 없는 YS 는 여유 최소 + 부재 최소 |
| 46 | fix_stair_bb_rise | B-B 미읽음 시 A-A 끝 높이에서 시작하는 리턴 계단으로 |
| 47 | fix_stair_outline_dims | 계단 외곽 박스 슬래브까지, 오프셋 단면 세로 치수, 짧은 치수 겹침 |
| 50 | apply_beam_form_blocks | 유로폼 폼L/폼R 블록 (세로 배율), 플랫타이 가운데 노란 폴리선 2.45 |
| 51 | apply_beam_form_clip | 유로폼 세로 배율 폐기 → 1200 블록 쌓기 + 남는 높이 XCLIP, 가새 윗단 = 플랫타이 1·2단 사이 |
| 52 | apply_beam_form_clip2 | XCLIP 영역 유로폼에 딱 맞춤 + 경계 폴리선 색 4, 가새 윗단 = 플랫타이 1단+150 (800/150 도 450), 윗단 X = 보 옆면 선 |
| 53 | fix_stair_two_flights | 왕복 계단 2개를 한 번에 선택하면 위 계단만 읽혀 층고가 계단참 기준(4350)으로 나오던 것 → 두 계단 A-A/B-B 둘 다 읽기, 층고 = 최저 바닥 기준(5712.5) |
| 54 | fix_cancel_no_rerun | [적용] 뒤 취소 / 창 X 로 닫으면 result ok=True 가 남아 main 이 run_all 을 한 번 더 돌리던 것 → 취소·X 는 ok=False 로 닫기 |
| 55 | apply_beam_form_ply_ext | 보 하부 12 합판 양쪽 35 더 내밈 (버팀목 바깥 + 35, 보 옆면에서 148.5) |
| 56 | apply_beam_form_slope_clip | 상부경사+보: 유로폼 윗단을 슬래브 경사 따라 사다리꼴 XCLIP(다각형) + 같은 모양 색 4 폴리선. 수평 단면은 그대로 |
| 57 | fix_xclip_deferred | 6단면 실행 중 계단실+보에서 멈춤(로그·콘솔 오류 없음) → 유로폼 XCLIP 을 그리는 도중이 아니라 Regen 뒤 마지막에 한 번에 SendCommand (XCLIP_DEFER) |
| 58 | fix_stair_beam_bb_joist | 계단실+보 B-B 에 슬래브 장선(js50) 빠짐 → draw_section_outline(joist=) 추가, 계단실+보는 A-A/B-B 둘 다 장선 |
| 59 | apply_beam_form_deck | 데크(데크+RC보 / 하부경사+데크) 보에도 보 거푸집 상세 (BEAM_FORM_DECK). MGT 불변 |
| 60 | apply_joist_spacing_input | 탭3 3행 끝 [장선(슬래브)] [장선(보)] 단면별 입력 (기본 180/120, 빈칸·50~1000 밖은 기본). 180 박힌 6곳 → SLAB_JOIST_SP |
| 61 | apply_slab_lr_thickness | 좌우 슬래브 두께 다름(상단 같음, 하단 100 이내): 탭3 [슬래브 좌/우], 단면읽기 자동, 일반 보 A-A 각자 두께 + 세 곳 공통 잭. 엑셀/MGT/B-B 는 두꺼운 쪽 |
| 62 | apply_deck_ss_and_thick_dims | 데크 A-A 상세표시 (ssd 자리 ssa / sse 자리 ssd / ssf 자리 sse, ssb·ssc 좌측 확장), 좌우 슬래브 다르면 A-A 수직 치수를 두꺼운 쪽(오른쪽이면 오른쪽) |
| 63 | fix_stair_mid_slab_autoread | 단면읽기 자동 판별(계단)이 사슬 선만 넘겨 중간 슬래브(계단참) 가 빠지던 것 → 계단마다 참 선을 붙여 넘김 (예전 A-A/B-B 읽기와 같은 obst 인식) |
| 64 | fix_stair_two_landings | 왕복 계단의 참이 한 단 차이 두 줄(-145117/-144934)로 그려지면 계단 1개로 판정 -> B-B 가 리턴 계단 가정(한 단 낮고 참이 반대쪽)으로 그려지던 것 → 겹치는 참 두 줄도 같은 참으로 보고 A-A/B-B 둘 다 읽음 |
| 65 | apply_stair_cc_default_high | 계단실 탭3 [C-C위치] 기본값 빈칸(계단참 중앙) → H (동바리 최고 지점). 빈칸으로 지우면 예전 동작 |
| 66 | apply_excel_copy_to_mgt | 엑셀 기입이 끝난 파일을 MGT 폴더(danmyun_N.txt 와 같은 곳)에 같은 이름으로 복사, 완료 창에 사본 경로 표시 |
| 67 | fix_slope_beam_height_read | 경사+보 단면읽기에서 보 옆면 선이 슬래브 하단 5.6 아래서 시작하면 그 끝점이 보 하단으로 잡혀 보 높이 215.6(실제 1900) → 보 폭 구간 안 수평선으로 보 하단 판정 |
| 68 | apply_beam_side_spacing_input | 탭3 [X간격 좌/우] 입력: 보 옆 X 간격을 사용자가 지정 (예 `/914,609` = 좌 자동, 우 914+609). 빈칸 = 예전 자동 그대로. 일반 보 / 하부경사+보 / 상부경사+보의 도면·MGT·엑셀·미리보기·상태. 데크 / 계단실+보 제외 |
| 69 | apply_wall_tie_color6 | 벽연결재 도면 색 240 → 6 (사용자 지정). `WALL_TIE_COLOR` 한 곳. 폭 / 위치 / MGT 그대로 |
| 84 | apply_bb_floor_wt_slab | B-B 바닥: 벽연결재(MGT + 도면, 자리 = 보 MGT 규칙) / 슬래브만 단면(도면 B-B + MGT slab_only + 엑셀 층고) / 탭3 상태색 + 미리보기(슬래브) 층고·위치별 잭 경고. 평탄 바닥으로 돌리면 예전 MGT 와 절점·부재·구속 동일(슬래브 / 보, 벽연결재 유무 4가지). 피트 무작위 28+28건 도면 B-B 가새 = MGT, 연결 OK. B-B 바닥 없는 결과 불변 |
| 83 | apply_stair_jack_fit | 계단실 위치별 잭 190~400: 자동 잭이 한 지점 기준이라 하부재 간격 때문에 187~189 / 401~403 이 생김 (무작위 계단 21%). 모든 위치가 맞는 가장 가까운 잭으로. 42점 350->340. 계단 시험 157건 중 27건 바뀜(모두 전에 범위 밖), 후 범위 밖 0, 미리보기 잭 = 도면 157/157 |
| 82 | apply_bb_floor_mgt_brace | B-B 바닥 피트 MGT: 피트 두 기둥이 각자 다른 이웃에게서 받은 같은 높이 yext 로 피트-피트 사이 가짜 Y 수평재 -> 맨 아래 칸 1077+648 로 쪼개져 가새 빠짐. conn_y 를 그 이웃 쌍만으로. 직각 피트 가새 132->140, 부재 수 그대로. 검토 화면(배치 검토 HTML)은 MGT 를 그리므로 거기서 보였음. 하부경사(X) conn_x 도 같은 구조 - 아직 손대지 않음 |
| 81 | apply_bb_floor_preview | 미리보기 보+슬래브: [B-B바닥] 읽었으면 층고 = 최고 Y 줄 (도면과 같은 잭 / P17), Y 줄 비고에 B-B 바닥 요약 + ⚠잭범위외 / ⚠미지지, YS 다르면 평탄 안내 |
| 80 | apply_stair_zone_revert | STAIR_PAIR_ZONE_MIN 1 -> 600 원복 (사용자: 42점은 벽+140 부터 1219x3 이 맞음). 패치 78 대비 바뀜 = 끝 여유 0 이던 경우만 |
| 79 | apply_stair_wall_gap | 끝 여유 0 해(벽 위 수직재)는 다른 해 없을 때만 (sort_key 앞에 _z), 왕복 계단 중간 슬래브 최소 폭 600 -> 1 (좁은 위층 바닥도 4.2m 규칙). 42점 계단: 벽 위 수직재 없어짐, 왼쪽 280 위층 바닥 아래 제외 |
| 78 | apply_bb_floor_slope | 보+슬래브 B-B 방향 바닥 경사 / 단차: 탭3 [B-B바닥] 읽기, A-A / 층고 = 동바리 최고 Y 줄, B-B = 읽은 바닥 + 위치별 하부, MGT floor_y (generate_mgt_slope_beam 일반화), 엑셀 층고 |
| 77 | apply_stair_return_pair | 왕복 계단: 위/아래층 바닥이 계단참보다 길어도 2개 인식 + A-A / B-B 벽~벽 같은 X 구간 (stair_pair_prepare), 중간 슬래브 구간은 두 단면 모두 그 위, 중간 슬래브 상단~상부 슬래브 하단 > 4200 이면 그 위도 시스템 동바리 / 이내면 계단실만, 배치 = 계단 시작 + T/2 부터 (stair_coords) |
| 76 | apply_preview_upslope_beam | 미리보기 표: 상부경사+보가 '아직 지원 안 함' 으로만 나오던 것 → upslope_beam_layout 으로 X(좌)/X(보)/X(우)/Y 4줄 (잭, P17, 상부재, 유헤드 범위, 보 상·하단, B-B 층고) |
| 75 | apply_upslope_polyline | 상부경사 슬래브 상단이 꺾인 선(평탄 + 경사 여러 단)이면 그 모양으로 읽기 / 배치 / A-A / MGT / B-B / 엑셀 층고 / 상태 색 / 미리보기 (예: 평탄 2951 + 4.9° 1521 + 9.6° 7957, 보 500x600 — 예전엔 구간폭 7957 · 두께 126 · 보 못 찾음) |
| 74 | apply_one_side_slab_count | 좌측 슬래브 끔(LS 0)이면 탭2 [삼단면 자동계산] / [미리보기] 가 그 단면을 건너뛰어 엑셀 개수(BE22/23/27/28)가 비던 것 → 끈 쪽 0 으로 계산 (예시 1: 슬X 4 / 슬Y 5 / 보X 5 / 보Y 5) |
| 73 | apply_one_side_slab_status | 탭3 상태 색: 좌측 슬래브 끔(LS 0)이면 'LS/YS 미입력' 으로 색이 빠지던 것 → 끈 쪽 0 으로 판정해 칠함, 체크 토글 때 다시 칠함 |
| 72 | apply_one_side_slab_slx | 한쪽만 슬래브 있는 보의 엑셀 슬X 가 0 으로 들어가던 것 → 수직재 있는 쪽 개수 (예시 1: 4, 예시 2: 3) |
| 71 | apply_one_side_slab_beam | 한쪽만 슬래브 있는 보: 탭3 [슬래브유무 좌/우] 체크 → LS/RS 0, 그쪽 수직재 없음(보 하부에서 끝), 바깥 유로폼 보 전체 높이, B-B 는 동바리 최고 지점, 단면읽기도 체크 따라 끝 보 포함 |
| 70 | apply_excel_bracket_path | 경로에 `[ ]` 있으면 엑셀 '파일 열기 실패' (선택창 `/` 경로 + `[` 를 Excel 이 URL 로 보고 %5b 로 바꿈) → 경로 Windows 형식 + `[ ]` 면 %TEMP%\dongbari_xl\dongbari_work 사본에서 기입 후 원래 파일에 덮어씀 |
| 49 | apply_beam_form_detail | 보 단면에 거푸집 상세 (유로폼 / 플랫타이 / 버팀목 / 합판 / 장선 / 84각관 / 가새) |
| 48 | apply_case_3_picker | 탭3 '케이스' 칸에서 케이스 선택 (section_case_flags), 계단실/하부경사/상부경사 체크박스 숨김 |

## 이번 세션의 주요 결정 (사용자)
- 정리는 "1+2단계 먼저" → 1단계(38) / 2단계(39) 완료. 3단계(부재 목록 통일, 모드 표, 거대 함수 분리)는 Codex 의견 받고 결정.
- 계단실 끝 여유: 지금 배치 유지. 305 촘촘 배치가 나은 경우도 있음. 바깥 609 + 여유 400~500 은 사용자가 판단.
- 버튼이 너무 많아 헷갈림 → **케이스별 정리** 를 먼저, UI 배치 변경은 그 다음.
- 단면읽기 하나로 케이스 자동 판별 (보 판별은 원래 잘 되던 기능 — 그대로 활용).
- 계단 A-A / B-B 는 매번 묻는다.
- 투명도: Alt + 휠.

## 단면읽기 자동 판별 동작 (패치 42~44)
1. 단면 전체 선택 → `snap_ortho_lines` (1mm 이하 기울기 정리, 같은 높이선 합치기)
2. `classify_section_lines`: 계단(디딤판 사슬 3단 이상) → 위/아래 경사 → 평탄(보 유무)
3. 케이스에 맞는 기존 읽기 함수를 `run_reads_with_lines` 로 같은 선을 넘겨 실행 (`_PICK_PRESET`)
4. 결과 창 하나: "판별 / 근거 / 읽은 단면"
- 계단실 체크가 켜져 있는데 판별이 다르면 "계단으로 읽을까요?" 질문.
- `CASE_AUTO_READ = False` 면 예전 버튼 방식.
- 시험: 19개 단면 + 선 기울기 ±0.01/0.1/0.5mm 노이즈 1,140건 오판별 0.

## Codex (ChatGPT) 와의 논의 — Jetpost 노트
- 코드 점검: https://www.jetpost.com/notes/qr4p88r4to/integrated-py-codex
  - 반영: 계단 Y 혼합 배치, 실패 시 사유 표시. 정정 주고받음 (400 = 양끝 합계 하한).
  - Codex 가 찾은 것: 혼합 배치에서 끝 여유를 큰 간격 기준으로 판정 (바깥 609 + 여유 >400 이 108건) → 사용자 결정으로 유지.
  - 남은 것: `except: pass` 분류 숫자 재집계 (83 + 53 ≠ 132).
- 공통 단면 모델(SectionModel) 설계: https://www.jetpost.com/notes/q2l458ur0e/sectionmodel-codex
  - Codex 답변 대기. 제안 방향: 슬래브부터 모드 하나씩, 기존 경로와 병행 실행해 결과 동일 확인 후 전환.
    새 기능(상부+하부 경사 동시)은 처음부터 모델 방식으로.

## 남은 일 (우선순위 순)
1. 패치 47 사용자 피드백 반영 (치수 글자 겹침 등)
2. ~~케이스 2단계 2차~~ → 패치 48 완료 (사용자 ZWCAD 확인 대기)
3. 상부경사 보가 있어도 검토화면 이름은 '상부경사' — '상부경사+보' 로 바꿀지 사용자 확인 필요
4. SectionModel (Codex 답변 후)
5. 상부 + 하부 경사 동시 (원래 기능 개발 순서상 다음)
6. 계단 / 경사 모드 벽연결재, 데크 + 상부경사, 내부 보 2개 이상 단면
7. API 키 `.env` 분리
8. 일반 X 배치(`calc_spacing`)도 끝 여유를 큰 간격 기준으로 판정 — 결과가 바뀌므로 별도 판단 필요

## 알려진 주의점
- 기존 계단 함수 `build_stair_profile` 은 수평 판정 허용오차가 0.001mm 로 매우 엄격 — 실제 도면은 `snap_ortho_lines` 를 거쳐야 함.
- B-B 높이는 CAD 절대 Y 기준 (B-B 단면을 A-A 와 같은 바닥 기준으로 그려 둬야 함).
- 검토 화면 / 탭3 상태 / 엑셀 / 도면이 같은 배치 함수를 쓰는지 항상 확인 (어긋남 버그의 주원인).
