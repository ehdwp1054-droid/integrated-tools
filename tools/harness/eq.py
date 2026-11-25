import sys, io, contextlib, random
sys.path.insert(0,'/home/claude/work/harness')
from load_mod import load
import win32com.client as _wc, pythoncom as _pc
_wc.VARIANT=lambda t,v:v; _pc.VT_ARRAY=1; _pc.VT_R8=1
A=load(sys.argv[1]); B=load(sys.argv[2])
class MB(object):
    def __getattr__(s,n): return lambda *a,**k: True
for m in (A,B):
    m.dlog=lambda *a,**k:None; m.dlog_table=lambda *a,**k:None; m.messagebox=MB()
class O(object):
    def __setattr__(s,n,v): object.__setattr__(s,n,v)
    def __getattr__(s,n): return lambda *a,**k: O()
class MS(object):
    def __init__(s): s.r=[]
    def __getattr__(s,n):
        def f(*a,**k):
            s.r.append((n,repr(a)[:300])); return O()
        return f
def run(m,d,tag):
    ms=MS(); p='/tmp/eq_%s.mgt'%tag
    with contextlib.redirect_stdout(io.StringIO()) as b: w=m.draw_dongbari(ms,0,0,dict(d),p,dan_idx=None)
    try: t=open(p,encoding='utf-8').read()
    except Exception: t=''
    return w, ms.r, t
exec(open('fuzz.py',encoding='utf-8').read().split("for mode in")[0].split("m=load(")[0])
src=open('fuzz.py',encoding='utf-8').read(); rnd_src=src[src.index("def rnd(mode):"):src.index("for mode in")]
exec(rnd_src)
random.seed(21); n=0; bad=0
import os
for mode in ('slab','beam','deck','up','upbeam'):
    for k in range(60):
        d=rnd(mode)
        if mode=='deck': d['rs']=str(random.randrange(1500,8000,10))
        for f in ('/tmp/eq_a.mgt','/tmp/eq_b.mgt'):
            if os.path.exists(f): os.remove(f)
        ra=run(A,d,'a'); rb=run(B,d,'b'); n+=1
        if ra!=rb: bad+=1; print("다름", mode, {k2:d[k2] for k2 in ('ls','ys','h')})
print("무작위 %d건 비교: 다름 %d"%(n,bad))
