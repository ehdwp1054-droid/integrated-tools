# -*- coding: utf-8 -*-
"""
apply_ui_2_review.py
[UI 2단계] [배치 검토] 브라우저 화면을 ZWCAD 디자인으로

대상 : integrated.py (같은 폴더)
선행 : apply_ui_1_shell.py 까지 적용본

[바뀌는 것] (검토 화면 HTML 의 모양만. 계산 / 데이터 / 조작은 그대로)
  - 색: ZWCAD 2018 다크 (통합 입력창과 같은 색)
  - 맨 위: 얇은 제목줄 (현장명 · 생성 시각)
  - 왼쪽: '단면' 패널 (특성 창 모양, 상태색 줄)
  - 가운데: 툴바(자를 줄 / 수평재 높이 / 치수 / 맞춤) -> 범례 -> 모형공간(격자)
            -> 아래 '평면 / A-A / B-B / 3D' 탭 (ZWCAD 모형·배치 탭 자리)
            -> 명령창: 단면을 고를 때마다 요약 한 줄
  - 오른쪽: '특성' 패널 (그룹 머리 밑줄 / 행 구분선)
  - 맨 아래 상태바: 지금 단면 · 정상 / 확인 필요 / 오류 개수 · 지금 보기

안전 : 자체테스트 -> 앵커 전수 확인(각 1곳) -> 자동 백업 -> 치환 ->
       py_compile -> 실패 시 원복
사용 : python apply_ui_2_review.py   (또는 더블클릭)
"""
import os
import sys
import shutil
import datetime
import py_compile

TARGET = "integrated.py"
GUARD = "UI 2단계: 명령창 / 상태바"
NEED = "def cad_tool_icon("
ENCODINGS = ("utf-8", "cp949")

A_OLD = r'''<style>
html,body{margin:0;padding:0;height:100%;overflow:hidden;background:#1e1e1e;color:#e0e0e0;
  font-family:"Malgun Gothic","맑은 고딕","Apple SD Gothic Neo","Noto Sans CJK KR",sans-serif;font-size:13px}
*{box-sizing:border-box}
#top{height:44px;display:flex;align-items:center;padding:0 14px;background:#252526;border-bottom:1px solid #555}
#top .ttl{font-size:16px;font-weight:bold;margin-right:18px;white-space:nowrap}
#top .site{color:#bdbdbd;margin-right:18px;white-space:nowrap;overflow:hidden;text-overflow:ellipsis}
#top .made{color:#8a8a8a;margin-left:auto;white-space:nowrap}
#wrap{position:absolute;top:44px;left:0;right:0;bottom:0;display:flex}
#left{width:190px;flex:none;overflow-y:auto;background:#2d2d2d;border-right:1px solid #555}
#mid{flex:1;display:flex;flex-direction:column;min-width:0}
#right{width:370px;flex:none;overflow-y:auto;background:#2d2d2d;border-left:1px solid #555;padding:10px}
.card{padding:9px 10px;border-bottom:1px solid #3c3c3c;cursor:pointer;border-left:4px solid transparent}
.card:hover{background:#353535}
.card.on{background:#094771}
.card .n{font-weight:bold;font-size:14px}
.card .m{color:#bdbdbd;margin-top:2px}
.card .h{color:#9a9a9a;margin-top:2px;font-size:12px}
.st-ok{border-left-color:#5cb85c}.st-warn{border-left-color:#e6a817}.st-bad{border-left-color:#d9534f}
.badge{display:inline-block;padding:1px 7px;border-radius:9px;font-size:11px;margin-left:6px;color:#111}
.b-ok{background:#5cb85c}.b-warn{background:#e6a817}.b-bad{background:#d9534f;color:#fff}
#tabs{display:flex;background:#252526;border-bottom:1px solid #555;flex:none}
#tabs .tab{padding:9px 16px;cursor:pointer;color:#bdbdbd;border-right:1px solid #3c3c3c;user-select:none}
#tabs .tab:hover{background:#333}
#tabs .tab.on{background:#1e1e1e;color:#fff;font-weight:bold;box-shadow:inset 0 -2px 0 #4a9eff}
#bar{display:flex;align-items:center;flex-wrap:wrap;padding:6px 10px;background:#262626;border-bottom:1px solid #3c3c3c;flex:none;min-height:38px}
#bar .grp{display:flex;align-items:center;margin-right:16px}
#bar label{margin-right:6px;color:#bdbdbd;white-space:nowrap}
#bar select,#bar button{background:#3a3a3a;color:#e0e0e0;border:1px solid #555;padding:3px 8px;font:inherit;cursor:pointer}
#bar button:hover{background:#454545}
#bar input[type=checkbox]{vertical-align:middle}
#legend{display:flex;flex-wrap:wrap;padding:5px 10px;background:#232323;border-bottom:1px solid #3c3c3c;flex:none}
#legend .lg{display:flex;align-items:center;margin:2px 12px 2px 0;cursor:pointer;user-select:none;white-space:nowrap}
#legend .lg.off{opacity:.35}
#legend .sw{width:16px;height:5px;margin-right:5px;border-radius:2px}
#legend .cnt{color:#8a8a8a;margin-left:3px;font-size:11px}
#view{flex:1;position:relative;overflow:hidden;background:#161616}
#cv{position:absolute;left:0;top:0;cursor:grab}
#tip{position:absolute;pointer-events:none;background:rgba(20,20,20,.95);border:1px solid #666;padding:6px 8px;
  font-size:12px;line-height:1.5;display:none;white-space:nowrap;z-index:5;max-width:420px}
#msg{position:absolute;left:0;right:0;top:40%;text-align:center;color:#bdbdbd;font-size:15px;display:none;padding:0 30px}
#hint{position:absolute;right:10px;top:8px;color:#777;font-size:11px;pointer-events:none;background:rgba(22,22,22,.8);padding:2px 6px}
h3{font-size:13px;margin:14px 0 6px;color:#fff;border-bottom:1px solid #444;padding-bottom:4px}
h3:first-child{margin-top:2px}
table{border-collapse:collapse;width:100%}
td,th{padding:3px 5px;border-bottom:1px solid #3a3a3a;text-align:left;vertical-align:top}
th{color:#9a9a9a;font-weight:normal}
td.r,th.r{text-align:right}
.kv td:first-child{color:#9a9a9a;width:96px}
.row{cursor:pointer}.row:hover{background:#383838}
.row.on{background:#094771}
.warn{color:#f0b43c}.bad{color:#ff6b6b}.ok{color:#7bd17b}.mut{color:#8a8a8a}
.msg{border:1px solid #4a3c1c;background:#2b2618;padding:6px 8px;margin:5px 0;border-radius:3px}
.msg.k-error{border-color:#5c2525;background:#2b1a1a}
.msg.k-info{border-color:#24425e;background:#1a2530}
.msg .t{font-weight:bold;margin-bottom:3px}
.msg pre{margin:0;white-space:pre-wrap;font:inherit;color:#cfcfcf;max-height:170px;overflow:auto}
.dot{display:inline-block;width:9px;height:9px;border-radius:2px;margin-right:5px;vertical-align:middle}
details summary{cursor:pointer;color:#bdbdbd;margin:8px 0}
pre.log{white-space:pre-wrap;font-family:Consolas,monospace;font-size:11px;color:#aaa;max-height:260px;overflow:auto;
  background:#1b1b1b;padding:6px;border:1px solid #3a3a3a}
.note{background:#1a2530;border:1px solid #24425e;padding:6px 8px;border-radius:3px;margin:6px 0;color:#cfe3f7}
.chain{color:#bdbdbd;font-size:12px}
</style>'''
A_NEW = r'''<style>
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
</style>'''

B_OLD = r'''<div id="top">
  <div class="ttl">동바리 배치 검토</div>
  <div class="site" id="site"></div>
  <div class="made" id="made"></div>
</div>
<div id="wrap">
  <div id="left"></div>
  <div id="mid">
    <div id="tabs">
      <div class="tab" data-v="plan">평면</div>
      <div class="tab" data-v="aa">A-A 단면 (X 방향)</div>
      <div class="tab" data-v="bb">B-B 단면 (Y 방향)</div>
      <div class="tab" data-v="3d">3D</div>
    </div>
    <div id="bar"></div>
    <div id="legend"></div>
    <div id="view">
      <canvas id="cv"></canvas>
      <div id="tip"></div>
      <div id="msg"></div>
      <div id="hint"></div>
    </div>
  </div>
  <div id="right"></div>
</div>
'''
B_NEW = r'''<div id="top">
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
'''

C_OLD = r'''  ctx.fillStyle = "#161616"; ctx.fillRect(0, 0, W, H);
'''
C_NEW = r'''  ctx.fillStyle = "#1f2125"; ctx.fillRect(0, 0, W, H);
  // ZWCAD 모형공간 격자 (화면 고정, 25px / 굵은 선 125px)
  if(S.view !== "3d"){
    for(var gx = 0; gx <= W; gx += 25){ ctx.fillStyle = (gx % 125 === 0) ? "#33373d" : "#272a2f"; ctx.fillRect(gx, 0, 1, H); }
    for(var gy = 0; gy <= H; gy += 25){ ctx.fillStyle = (gy % 125 === 0) ? "#33373d" : "#272a2f"; ctx.fillRect(0, gy, W, 1); }
  }
'''

D_OLD = r'''setView("plan");
selectSec(S.sec);
resize();
window.__REVIEW_READY__ = true;
'''
D_NEW = r'''// ---------------------------------------------------------------- UI 2단계: 명령창 / 상태바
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
'''

PATCHES = [
    (u"A 검토 화면 색 / 배치 (CSS)", A_OLD, A_NEW),
    (u"B 화면 구성 (탭 아래로, 명령창 / 상태바)", B_OLD, B_NEW),
    (u"C 모형공간 바탕 / 격자", C_OLD, C_NEW),
    (u"D 명령창 / 상태바 연결", D_OLD, D_NEW),
]


def selftest():
    print(u"[자체테스트]")
    ok = True
    for nm, o, n in PATCHES:
        if "\'\'\'" in n:
            print(u"   X  {0}: 따옴표 충돌".format(nm)); ok = False
    for k in ('id="tabs"', 'id="bar"', 'id="legend"', 'id="view"', 'id="cv"', 'id="tip"',
              'id="msg"', 'id="hint"', 'id="left"', 'id="right"', 'id="site"', 'id="made"'):
        if k not in B_NEW:
            print(u"   X  화면 요소 빠짐: {0}".format(k)); ok = False
    if ok:
        print(u"   O  기존 화면 요소(id) 모두 유지")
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
        print(u"[중단] apply_ui_1_shell.py 까지 먼저 적용하세요.")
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
    print(u"[완료] [배치 검토] 화면이 ZWCAD 디자인으로 바뀝니다.")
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
