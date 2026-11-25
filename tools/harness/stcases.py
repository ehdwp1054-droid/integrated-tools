def L(*p): return [((p[i][0],p[i][1]),(p[i+1][0],p[i+1][1])) for i in range(len(p)-1)]
def full_stair(n=12, R=166.667, T=260, land1=1500, land2=1300, ts=150, H_top=None, upper_partial=True,
               beam_at_landing=False, dims=False, ground=True, waist=True, x0=0.0, y0=0.0, flip=False):
    """실제 계단실 단면처럼: 아래 계단참(슬래브 두께) + 계단 + 위 계단참(밑면) + 위층 슬래브 + 아래층 바닥."""
    ln=[]
    # 아래 계단참 상면 / 밑면
    ln+=L((x0,y0),(x0+land1,y0)); ln+=L((x0,y0-ts),(x0+land1,y0-ts))
    x=x0+land1; y=y0
    for k in range(n):
        ln+=L((x,y),(x,y+R)); y+=R
        w = T if k<n-1 else land2
        ln+=L((x,y),(x+w,y)); x+=w
    W=x
    ln+=L((W-land2,y-ts),(W,y-ts))            # 위 계단참 밑면
    if waist: ln+=L((x0+land1,y0-ts),(W-land2,y-ts))
    top=y+ (H_top or 2800)
    if upper_partial: ln+=L((x0,top),(W*0.7,top))+L((x0,top-150),(W*0.7,top-150))   # 위층 슬래브(일부폭)
    else: ln+=L((x0,top),(W,top))+L((x0,top-150),(W,top-150))
    if ground: ln+=L((x0-300,y0-1800),(W+300,y0-1800))                              # 아래층 바닥
    ln+=L((x0,y0-1800),(x0,top))+L((W,y0-1800),(W,top))                            # 벽
    if beam_at_landing: ln+=L((W-land2,y-ts),(W-land2,y-ts-450),(W-land2+300,y-ts-450),(W-land2+300,y-ts))
    if dims: ln+=L((x0,y0-2300),(W,y0-2300))+L((x0+land1,y0-2200),(x0+land1+T,y0-2200))
    if flip: ln=[((-a[0],a[1]),(-b[0],b[1])) for a,b in ln]
    return ln
C={
 "계단만(외곽선)":full_stair(ts=0,upper_partial=False,ground=False,waist=False),
 "전체 단면":full_stair(),
 "전체 + 위층 전폭":full_stair(upper_partial=False),
 "전체 + 치수선":full_stair(dims=True),
 "전체 + 계단참 보":full_stair(beam_at_landing=True),
 "전체 (왼쪽으로 오름)":full_stair(flip=True),
 "전체 R185 T280 14단":full_stair(n=14,R=185.0,T=280),
}
