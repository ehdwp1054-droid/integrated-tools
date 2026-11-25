# 계단실 도면 함수가 그리는 선/치수/블록을 기록해 PNG 로 그린다.
import sys, io, contextlib, json
sys.path.insert(0,'/home/claude/work/harness'); sys.path.insert(0,'/home/claude/work/c43')
from load_mod import load
import matplotlib; matplotlib.use('Agg'); import matplotlib.pyplot as plt
def L(*p): return [((p[i][0],p[i][1]),(p[i+1][0],p[i+1][1])) for i in range(len(p)-1)]
def flight(y0, up_right=True, n=8, R=166.25, T=260, land1=1300, land2=1300, top=5455, x_off=0):
    ln=L((0,y0),(land1,y0)); x=land1; y=y0
    for k in range(n):
        ln+=L((x,y),(x,y+R)); y+=R; w=T if k<n-1 else land2; ln+=L((x,y),(x+w,y)); x+=w
    ln+=L((0,top),(x,top))+L((0,top-150),(x,top-150))
    if not up_right: ln=[((x-a[0],a[1]),(x-b[0],b[1])) for a,b in ln]
    return [((a[0]+x_off,a[1]),(b[0]+x_off,b[1])) for a,b in ln]
def make(path):
    m=load(path)
    class MB:
        def __getattr__(s,n): return lambda *a,**k: True
    m.messagebox=MB()
    return m
def prof_of(m, lp):
    r=m.classify_section_lines(m.snap_ortho_lines(lp)); m._PICK_PRESET[:]=[r["stair_lines"]]; return m.read_stair_profile_from_cad()
def render(m, db, out, title=""):
    LN=[]; DM=[]; BL=[]
    m.draw_line=lambda ms,x1,y1,x2,y2: LN.append((x1,y1,x2,y2))
    m.add_dim=lambda ms,x1,y1,x2,y2,dx,dy,text: DM.append((x1,y1,x2,y2,dx,dy,text))
    m.insert_block=lambda ms,name,x,y,z=0.0,scale=1.0,rotation=0.0: BL.append((name,x,y))
    class MS:
        def __getattr__(s,n): return lambda *a,**k: MS()
    buf=io.StringIO()
    with contextlib.redirect_stdout(buf): m.draw_dongbari(MS(),0,0,dict(db),'/tmp/r.mgt',dan_idx=1)
    fig,ax=plt.subplots(figsize=(22,7)); ax.set_facecolor('black'); fig.patch.set_facecolor('black')
    for x1,y1,x2,y2 in LN: ax.plot([x1,x2],[y1,y2],color='white',lw=0.6)
    for name,x,y in BL:
        c='lime' if name.startswith('_') else 'orange'
        ax.plot([x],[y],marker='s',ms=2,color=c)
    for x1,y1,x2,y2,dx,dy,t in DM:
        # 치수: 정의점 + 치수선 위치
        if abs(x1-x2)<1e-6:   # 수직 치수
            xl=dx; ax.plot([xl,xl],[y1,y2],color='cyan',lw=0.8); ax.plot([x1,xl],[y1,y1],color='cyan',lw=0.3); ax.plot([x2,xl],[y2,y2],color='cyan',lw=0.3)
            txt=t.replace('<>','{0:,.0f}'.format(abs(y2-y1)))
            ax.text(xl-60,(y1+y2)/2,txt,color='yellow',fontsize=6,rotation=90,ha='right',va='center')
        else:
            yl=dy; ax.plot([x1,x2],[yl,yl],color='cyan',lw=0.8); ax.plot([x1,x1],[y1,yl],color='cyan',lw=0.3); ax.plot([x2,x2],[y2,yl],color='cyan',lw=0.3)
            txt=t.replace('<>','{0:,.0f}'.format(abs(x2-x1)))
            ax.text((x1+x2)/2,yl+60,txt,color='yellow',fontsize=6,ha='center',va='bottom')
    ax.set_aspect('equal'); ax.axis('off'); ax.set_title(title,color='white')
    fig.savefig(out,dpi=110,bbox_inches='tight',facecolor='black'); plt.close(fig)
    return LN,DM,BL,buf.getvalue()
