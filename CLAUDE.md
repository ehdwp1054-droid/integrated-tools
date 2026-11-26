# CLAUDE.md — 동바리 자동화 (integrated.py)

이 파일은 Claude Code 가 이 폴더에서 일할 때마다 먼저 읽는 규칙이다.
자세한 이력 / 결정 배경은 `HANDOFF.md`, 검증 도구는 `tools/` 참고.

## 1. 프로젝트 한 줄 요약
시스템 동바리 설계 자동화. ZWCAD 도면을 읽어(COM) 배치를 계산하고 →
ZWCAD 에 평면 / 단면(A-A, B-B, C-C) 도면을 그리고 → MIDAS MGT 파일을 만들고 →
엑셀 구조검토서를 VBS/VBA 로 채운다. tkinter GUI (ZWCAD 2018 스타일).
현재 기준: **패치 1~62 적용본** (`integrated.py`, 약 14,900줄). 단계 확인은 `tools/check_same.py`.

## 2. 실행 환경 (반드시 지킬 것)
- **Windows 7 + Python 3.4 호환**: f-string 금지, `str.format()` 사용. 3.5+ 문법(타입힌트, `async`, `**` 언패킹 확장 등) 금지.
- ZWCAD COM(`win32com`, `pythoncom`), 엑셀은 VBS(`cscript`) 경유. MIDAS 는 Civil 2009 (Open API 없음, VM 에서 실행) → MGT 파일만 생성.
- 콘솔 창 숨김 + 출력은 `logs/console_*.txt` 로 (패치 32). 외부 프로세스 호출엔 `_NO_WINDOW` creationflags.
- LISP 파일을 만들면 항상 **ANSI(CP949)** 로 저장.

## 3. 작업 방식 (사용자 지정 — 가장 중요)
- **대형 파일은 "분할코딩"**: `integrated.py` 전체를 다시 쓰지 말 것.
  기능 단위로 **별도 패치 스크립트** 를 하나씩 만들어 원본에 적용한다.
  기능이 다 확정된 뒤에 원본을 받아 한 번에 정리한 완성본을 만든다.
- 패치 스크립트 규격 (기존 `tools/patches/*.py` 와 같은 형태):
  1. `selftest()` — 바꿀 조각 문법 검사 + 가능하면 동작 시험. 실패하면 파일을 건드리지 않음
  2. `GUARD`(이미 적용됐는지) / `NEED`(직전 패치가 적용됐는지) 문자열 확인
  3. 모든 앵커 문자열이 **정확히 1회** 있는지 확인 → 아니면 중단
  4. `integrated.py.bak_YYYYMMDD_HHMMSS` 자동 백업
  5. 치환 → 원래 인코딩(utf-8 / cp949)으로 저장 → `py_compile` → 실패 시 백업으로 원복
  6. 마지막에 `input("계속하려면 Enter")` (더블클릭 실행 대비)
- 패치마다 `tools/check_same.py` 의 단계 해시 표에 새 단계를 등록한다.
- 답변 형식: **전제 → 해결 단계 → 결과 → 검증 → 근거** 순서로 간결하게.
- **패치가 나올 때마다 반드시 다운로드 카드로 보낸다** (사용자 지정, 매번): 새 패치 스크립트와
  갱신한 `tools/check_same.py` 두 개만 채팅에 파일 첨부(SendUserFile, display=attach)로 보낸다.
  `integrated.py` 완성본은 보내지 않는다 (사용자가 요청할 때만). GitHub 에 올리는 것과 별도.
  회사 PC 는 OfficeKeeper 로 업로드가 막힌다.

## 4. 보안
- 원본 `integrated.py` 에 Anthropic API 키가 하드코딩돼 있던 적이 있다.
  **키를 출력 / 로그 / 커밋 / 전송하지 말 것.** `.env` 로 분리하는 작업이 남아 있음.
- GitHub (`integrated-tools`) 에 올리기 전에 `grep sk-ant` 로 확인.

## 5. 검증 원칙
- 리팩터링 / 정리 패치는 **결과 불변** 이 원칙: 6개 샘플 모드의 도면 블록 + MGT 해시,
  엑셀 VBS 전체 문자열, 무작위 300건, 입력창 버튼 121개가 패치 전과 같아야 한다.
- 결과가 바뀌는 패치는 무엇이 왜 바뀌는지 숫자로 보여줄 것 (예: 바뀐 YS 개수, 부재 수 전후).
- 도면은 `tools/render.py` 로 선 / 치수 / 블록을 기록해 PNG 로 확인할 수 있다.
- 실제 ZWCAD 확인은 사용자가 한다 → 끝에 "무엇을 봐 달라" 를 짧게 적는다.

## 6. 도메인 규칙 (사용자 확정 사항)
- 부재: P17 = 1725, 상부재 `UPPER_PARTS=[1507,1291,1079,863,648,432,216]`,
  수평재 `SPACING=[305,609,914,1219]`, 가새 V `[863,1079,1291,1507,1725]` / H `[609,914,1219]`.
- 수직재 구성(아래→위): 잭(190~400) + [하부재] + P17×n + [상부재] + 유헤드(jjo, 280~400)
  = 층고 − 슬래브두께 − 187 (슬래브 거푸집 187, 보 거푸집 271 = 84 + 187).
- 잭 자동계산은 10mm 단위. 동바리가 가장 높은 지점(실제 수직재가 서는 바닥 중 최저) 기준으로 잭 + 1725×n.
- **엑셀 '이' 시트 최대 수평재**: 슬래브 행 X→BW·Y→BT, 보 하부 행 X→BT·Y→BW. **바꾸지 말 것.**
- 보높이 = 보 중심에서 슬래브 상단 ~ 보 하단 (수직).
- 상부경사: 유헤드 280~450 (400 초과 경고), 잭은 전 구간 공통, P17 개수는 위치별.
  상부경사+보: 보는 경사와 직교, 보 하단 수평, 잭은 슬래브·보 공통. 배치는 `upslope_beam_layout(db)` 한 곳.
- 단면읽기: 양 끝 보는 구간 밖. 평면읽기: YS 만, 패널이 다르면 짧은 쪽 + 경고.
- 계단실 Y(C-C) 배치: 중심 305 + 좌우 대칭, 끝 여유 200 이상·간격 절반 이하(609 는 400).
  조건 맞는 조합 없으면 끝 여유 최소 + 10mm 안에서 부재 최소 (패치 45). 바깥 609 + 여유 400~500 은 사용자가 판단.
- 계단 A-A(앞) / B-B(뒤)는 선 모양으로 구분 불가 → 단면읽기 때 매번 묻는다 (패치 44).
  B-B 미읽음 + 오프셋 0 이면 A-A 계단 끝 높이에서 반대로 오르는 리턴 계단으로 가정 (패치 46).
  왕복 계단 2개(아래 계단 + 계단참 + 위 계단)를 한 번에 선택하면 두 계단을 따로 찾아 A-A / B-B 둘 다 읽는다 (패치 53,
  예 = 아래 계단 A-A). 탭1 층고 = 슬래브 상단 - 읽은 A-A / B-B 중 최저 바닥 (도면 계산과 같은 기준).
- 데크 / RC보는 단면 선 모양이 같아 자동 판별하지 않는다 (탭1 데크 체크).
- 좌우 슬래브 두께 다름 (패치 61, 사용자 확정): 상단 같음 / 하단만 100 이내 차이. 탭1 슬래브 = 두꺼운 쪽 (엑셀 / MGT / B-B 가 씀),
  탭3 [슬래브 좌/우] "좌/우". 일반 보 A-A 만 각자 두께로 그리고 잭은 좌 / 보 / 우 공통(calc_section_triple),
  얇은 쪽은 유헤드 / 상부재로 흡수. 보 거푸집은 step(계단) - 좌우 각자 사각 XCLIP. 데크 / 경사 / 계단실은 아직 한 값.
  A-A 수직 치수 / 층고선은 두꺼운 쪽 (오른쪽이 두꺼우면 단면 오른쪽, draw_dims_section side="R") (패치 62).
- 상세표시 데크 A-A (패치 62, 사용자 지정): 일반 보 ssd 자리 = ssa, sse 자리 = ssd, ssf 자리 = sse,
  ssb = 좌측 확장 칸 맨 위 가새, ssc = 좌측 확장 수직재 잭. 데크+RC보 / 하부경사+데크 같음. B-B 는 일반 규칙.
- 슬래브 장선(js50) 블록은 X 방향 단면에만 (일반은 A-A 만). 계단실+보는 A-A / B-B 둘 다 X 방향이라 둘 다 (패치 58).
- 장선 간격: 탭3 3행 끝 [장선(슬래브)] 기본 180 (`SLAB_JOIST_SP`), [장선(보)] 기본 120 (`BEAM_FORM_JOIST_SP`). 단면마다
  draw_dongbari 첫머리 joist_sp_apply(db) 로 정한다 (패치 60). 장선 간격에 180 / 120 을 직접 쓰지 말 것.
- 보 거푸집 상세 (패치 49, 보를 가로로 자른 단면만, 패치 59 부터 데크도 포함 `BEAM_FORM_DECK`): 유로폼 63.5 (보높이-슬래브), 플랫타이 보 하단부터 300 간격
  (슬래브 하단 150 아래까지, 하나도 없으면 150 한 단, 양 끝 `플랫중앙`), 버팀목 `버팀목5050`, 합판 12 (버팀목 폭만큼 내밈),
  합판 버팀목 폭 + 35 더 (패치 55), 장선 `js50` 120 간격 (가운데형 / 60형 중 많은 쪽), 84각관 보 옆면에서 250, 가새 발끝 = 각관 끝, 윗단 보 하단+600 (낮으면 슬래브 하단).
  패치 50: 유로폼 = 블록 `폼L` / `폼R` (63.5x1200, 삽입점 좌측 하단), 플랫타이 가운데 선 = 폴리선 색 2 · 전역폭 2.45.
  패치 51: 유로폼은 **늘리지 않는다** — 1200 을 보 하단부터 배율 1 로 쌓고 남는 높이는 XCLIP(사각)으로 자른다.
  패치 52: XCLIP 영역은 유로폼에 딱 맞춤(여유 없음) + 같은 사각형 닫힌 폴리선 색 4 (XC -> P 와 같음).
  가새 윗단 = 플랫타이 1단 + 150 (1단뿐이어도 450, 플랫타이 없으면 600, 낮으면 슬래브 하단), 윗단 X 는 보 옆면 선에서 시작.
  패치 56: 상부경사+보(ytl != ytr)는 슬래브 하단 = 보 양면을 잇는 직선. 유로폼 윗단을 그 경사 따라 사다리꼴 XCLIP(_P 다각형),
  쌓는 장수는 바깥/안쪽 중 높은 쪽 기준, 1200 윗단을 가로지르면 오각형. 수평 단면은 사각 XCLIP 그대로.
  패치 57: XCLIP(SendCommand) 은 그리는 도중 보내지 않는다 — 모아 두었다가 모든 단면 + Regen 뒤 ZWCAD 마지막 호출로 한 번에
  (xclip_flush). 그리는 중 SendCommand 는 COM 호출과 엉켜 멈출 수 있다. 앞으로 SendCommand 를 쓰는 기능도 같은 방식.

## 7. 코드 지도 (패치 47 기준 줄 번호, 대략)
| 영역 | 함수 |
|---|---|
| 공통 로그 | `_log_exc` (~124) — `except: pass` 대신 1회 경고 |
| 단면읽기 자동 판별 | `snap_ortho_lines` 151, `find_stair_chain` 192, `classify_section_lines` 269, `run_reads_with_lines` 376, `_PICK_PRESET` |
| CAD 선 읽기 | `_pick_cad_line_points` 396, `build_section_geometry` 591, `build_plan_panels` 709, `build_stair_profile` 860, `read_stair_profile_from_cad` 1271 |
| 케이스(모드) 판정 | `SECTION_CASES`, `section_case` 1839, `section_case_flags`, `section_case_label` — **모드 우선순위는 여기 한 곳** |
| 배치 계산 | `calc_spacing` 1337, `calc_spacing_one_dir` 1364, `calc_spacing_with_beam` 1422, `calc_section` 1492, `calc_spacing_stair_y` 4716 / `_stair_y_mixed` 4750 |
| 공통 배치(선례) | `upslope_beam_layout` 8107, `stair_beam_layout` 3148, `excel_layout_values` 9090 |
| 도면 | `draw_dongbari` 8825 (분기), `draw_dongbari_stair` 4815, `draw_dims_section` 2157, `section_dims_col` 2139 |
| MGT | `generate_mgt` 5526, `generate_mgt_beam` 5676, `generate_mgt_stair` 6073, `generate_mgt_upslope` 7848 |
| 엑셀 | `run_vba` 9355 |
| UI | `show_integrated_dialog` 12483 (1,836줄), `show_preview_window` 9847, `cad_modelspace` 10734, 투명도 `OpacityHotkey` (Alt+휠) |

큰 숙제: 모드마다 도면 / MGT 가 계산을 따로 한다 (도면 함수 8개, MGT 6개). 공통 단면 모델(SectionModel)로 모으는 안을 Codex 와 의논 중 — `HANDOFF.md` 참고.
