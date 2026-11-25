# -*- coding: utf-8 -*-
"""통합 입력창을 헤드리스로 구성하고, 만들어진 모든 버튼/체크를 눌러본다."""
import sys, traceback
sys.path.insert(0,'/home/claude/harness')
from load_mod import load
path = sys.argv[1]; qty = int(sys.argv[2]) if len(sys.argv)>2 else 4
m = load(path)
tk = sys.modules["tkinter"]

CMDS = []   # (라벨, 콜러블)
class W(object):
    def __init__(self,*a,**k):
        self._v = k.get("value","")
        c = k.get("command")
        if callable(c):
            CMDS.append((str(k.get("text") or "")[:24] or "(no text)", c))
    def __getattr__(self,n):
        if n in ("grid_slaves","winfo_children","pack_slaves","place_slaves"):
            return lambda *a,**k: []
        if n=="grid_info": return lambda *a,**k: {}
        if n=="winfo_class": return lambda *a,**k: "Label"
        return W()
    def __call__(self,*a,**k): return W()
    def __iter__(self): return iter([])
    def get(self): return self._v if isinstance(self._v,(str,bool,int,float)) else ""
    def set(self,v): self._v=v
for n in ["Tk","Toplevel","Frame","Label","Entry","Button","Checkbutton","Canvas",
          "StringVar","BooleanVar","IntVar","DoubleVar","Scrollbar","Text","Listbox",
          "Menu","PhotoImage","LabelFrame","Radiobutton","Spinbox"]:
    setattr(tk,n,W)
import tkinter.ttk as ttk
for n in ("Notebook","Frame","Style","Treeview","Combobox","Scrollbar","Separator","Progressbar"):
    setattr(ttk,n,W)

big=[{"cheungo":"3300","slab":"150","bo1":"","bo2":""} for _ in range(qty)]
try:
    m.show_integrated_dialog(qty, big, title="t")
except Exception as e:
    print("FAIL(구성)  %s: %s"%(type(e).__name__,e))
    print("   "+traceback.format_exc().strip().split("\n")[-3]); sys.exit(1)
print("OK  창 구성 완료 (단면 %d) — 콜백 %d개 수집"%(qty,len(CMDS)))

ZW = ("win32com","Dispatch","ZWCAD","pythoncom","CoInitialize","COM")
bad=[]; zw=0
for label, fn in CMDS:
    try:
        fn()
    except Exception as e:
        tb = traceback.format_exc()
        if any(k in tb for k in ZW): zw += 1; continue
        bad.append((label, type(e).__name__, str(e)[:90],
                    [l.strip() for l in tb.strip().split("\n") if "integrated.py" in l][-1:]))
print("   눌러봄 %d  /  ZWCAD 필요해 건너뜀 %d  /  실패 %d"%(len(CMDS),zw,len(bad)))
for lb,tp,msg,where in bad:
    print("   FAIL [%s] %s: %s"%(lb,tp,msg))
    for w in where: print("          "+w)
sys.exit(1 if bad else 0)
