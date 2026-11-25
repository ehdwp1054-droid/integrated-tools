# tools/

- `patches/` : 패치 24~47 원본 스크립트 (같은 규격 — 새 패치는 이 형식을 따를 것)
- `check_same.py` : 지금 integrated.py 가 패치 몇 단계 적용본인지 정규화 해시로 확인
- `harness/` : claude.ai 작업 공간에서 쓰던 검증 도구 (참고용)
  - `load_mod.py` : win32com / pythoncom 등을 가짜로 넣고 integrated.py 를 모듈로 불러옴 (리눅스에서도 계산 함수 시험 가능)
  - `dlg2.py` : 입력창 버튼 121개 헤드리스 클릭
  - `eq.py` / `fuzz.py` : 두 버전을 무작위 입력 300건으로 비교 / 무작위 입력 크래시 검사
  - `render.py` : 도면 함수가 그리는 선 / 치수 / 블록을 기록해 PNG 로 (matplotlib)
  - `stcases.py` : 계단실 전체 단면 시험용 선 생성기
  - 파일 안의 경로(`/home/claude/work/...`)는 그 작업 공간 기준이므로, 쓰려면 로컬 경로로 바꿀 것.
