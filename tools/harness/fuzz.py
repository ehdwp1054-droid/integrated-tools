import sys, io, contextlib, random, traceback, collections
sys.path.insert(0,'/home/claude/work/harness')
from load_mod import load
import win32com.client as _wc, pythoncom as _pc
_wc.VARIANT=lambda t,v:v; _pc.VT_ARRAY=1; _pc.VT_R8=1
m=load('/home/claude/work/rv/up.py')
m.dlog=lambda *a,**k:None; m.dlog_table=lambda *a,**k:None
class MB(object):
    def __getattr__(s,n): return lambda *a,**k: True
m.messagebox=MB()
class O(object):
    def __setattr__(s,n,v): object.__setattr__(s,n,v)
    def __getattr__(s,n): return lambda *a,**k: O()
class MS(object):
    def __getattr__(s,n): return lambda *a,**k: O()
random.seed(11)
R=collections.Counter(); ERR=collections.defaultdict(list)
def rnd(mode):
    st=random.choice([150,180,200,250,300]); h=random.randrange(2600,9000,10)
    d={'ls':str(random.randrange(1500,12000,10)),'hl':random.choice(['1219','914','609']),'ys':str(random.randrange(1500,9000,10)),
       'hy':random.choice(['1219','914','609']),'h':str(h),'st':str(st),'has_beam':False,'rs':'0','beam_w':'500','beam_h':'800',
       'beam_gap':'305','beam_gap_r':'305','jack_user':None,'is_deck':False,'stair_mode':False,'slope_mode':False,'upslope_mode':False}
    if mode in ('beam','upbeam'):
        d.update(has_beam=True, rs=str(random.randrange(1500,9000,10)), beam_w=str(random.choice([300,400,500,600,700,800])),
                 beam_h=str(random.randrange(st+300,1200,10)))
    if mode=='deck': d.update(is_deck=True, has_beam=True, beam_w=str(random.choice([400,500,600])), beam_h=str(random.randrange(500,1000,10)))
    if mode in ('up','upbeam'): d.update(upslope_mode=True, upslope_drop=str(random.randrange(100,1800,10)), upslope_high=random.choice('LR'))
    return d
for mode in ('slab','beam','deck','up','upbeam'):
    for k in range(120):
        d=rnd(mode)
        try:
            with contextlib.redirect_stdout(io.StringIO()):
                w=m.draw_dongbari(MS(),0,0,dict(d),'/tmp/fz.mgt',dan_idx=None)
            R[(mode,'ok' if w else 'skip')]+=1
        except Exception as e:
            R[(mode,'EXC')]+=1
            tb=traceback.extract_tb(e.__traceback__)[-1]
            ERR[(mode,type(e).__name__,str(e)[:70],tb.lineno)].append({k:d[k] for k in ('ls','rs','ys','h','st','beam_w','beam_h') if k in d})
for k,v in sorted(R.items()): print(k,v)
for k,v in ERR.items(): print("ERR",k,len(v),v[0])
