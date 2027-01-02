# depth maps for carved wood. red = how deep, green = orange paint in the cut, blue = bone paint
import math,random,sys
from PIL import Image,ImageDraw,ImageFilter,ImageChops
def noise(rs,x):  # smooth 1d noise
    i=math.floor(x);f=x-i;f=f*f*(3-2*f);return rs[i%len(rs)]*(1-f)+rs[(i+1)%len(rs)]*f
class B:
    def __init__(s,w,h):s.w,s.h=w,h;s.d=Image.new('L',(w,h));s.g=Image.new('L',(w,h));s.b=Image.new('L',(w,h));s.f=Image.new('L',(w,h))
    def line(s,pts,wd,ch='',depth=230,close=False):
        # V cut: several strokes, wide and shallow to thin and deep
        if close:pts=pts+[pts[0]]
        L=Image.new('L',(s.w,s.h));D=ImageDraw.Draw(L)
        for k in range(6):
            W=max(1,wd*(1-k/6));c=int(depth*(k+1)/6)
            D.line(pts,fill=c,width=round(W),joint='curve')
            for p in (pts[0],pts[-1]):D.ellipse([p[0]-W/2,p[1]-W/2,p[0]+W/2,p[1]+W/2],fill=c)
        s.d=ImageChops.lighter(s.d,L)
        if ch:
            m=L.point(lambda v:255 if v>depth*.30 else 0)
            if ch=='o':s.g=ImageChops.lighter(s.g,m)
            else:s.b=ImageChops.lighter(s.b,m)
    def sink(s,poly,depth,ch='',soft=3):  # lower a whole area
        L=Image.new('L',(s.w,s.h));ImageDraw.Draw(L).polygon(poly,fill=depth);L=L.filter(ImageFilter.GaussianBlur(soft));s.d=ImageChops.lighter(s.d,L)
        if ch:
            m=Image.new('L',(s.w,s.h));ImageDraw.Draw(m).polygon(poly,fill=255)
            if ch=='o':s.g=ImageChops.lighter(s.g,m)
            else:s.b=ImageChops.lighter(s.b,m)
    def keep(s,poly,soft=3):  # leave an area standing
        L=Image.new('L',(s.w,s.h),255);ImageDraw.Draw(L).polygon(poly,fill=0);L=L.filter(ImageFilter.GaussianBlur(soft));s.d=ImageChops.multiply(s.d,L);s.g=ImageChops.multiply(s.g,L);s.b=ImageChops.multiply(s.b,L)
    def land(s,poly):
        ImageDraw.Draw(s.f).polygon(poly,fill=255)
    def sea(s,dep=72):  # everything that is not land goes down; shores keep a rough, cut edge
        m=s.f.filter(ImageFilter.GaussianBlur(2.2));low=m.point(lambda v:int(dep*(1-v/255)));s.d=ImageChops.add(s.d.point(lambda v:int(v*(1-dep/255))),low)
    def save(s,f):
        soft=lambda i:i.filter(ImageFilter.GaussianBlur(1.1));Image.merge('RGB',(soft(s.d),soft(s.g),soft(s.b))).save(f)
def blob(cx,cy,rx,ry,seed,n=90,rough=.34):
    r=random.Random(seed);rs=[r.random() for _ in range(11)];r2=[r.random() for _ in range(29)];o=[]
    for i in range(n):
        a=2*math.pi*i/n;k=1+rough*(noise(rs,i*11/n)-.5)*2+rough*.45*(noise(r2,i*29/n)-.5)*2
        o.append((cx+rx*k*math.cos(a),cy+ry*k*math.sin(a)))
    return o
def grow(p,cx,cy,k):return[(cx+(x-cx)*k,cy+(y-cy)*k)for x,y in p]
def curve(pts,n=24):  # smooth line through points
    o=[];P=[pts[0]]+pts+[pts[-1]]
    for i in range(1,len(P)-2):
        a,b,c,d=P[i-1:i+3]
        for k in range(n):
            t=k/n;f=lambda q:.5*(2*b[q]+(c[q]-a[q])*t+(2*a[q]-5*b[q]+4*c[q]-d[q])*t*t+(3*b[q]-a[q]-3*c[q]+d[q])*t**3);o.append((f(0),f(1)))
    return o+[pts[-1]]
def dashes(b,pts,dash,gap,wd,ch):
    acc=0;seg=[pts[0]];on=True
    for p,q in zip(pts,pts[1:]):
        acc+=math.hypot(q[0]-p[0],q[1]-p[1]);
        if on:seg.append(q)
        if acc>(dash if on else gap):
            if on and len(seg)>1:b.line(seg,wd,ch)
            on=not on;seg=[q];acc=0
def island(b,cx,cy,rx,ry,seed,ridge=True):
    p=blob(cx,cy,rx,ry,seed);o=grow(p,cx,cy,1.0);b.keep(grow(p,cx,cy,1.04),2)
    b.land(p);b.line(grow(p,cx,cy,1.05),7,'',150,True);b.line(grow(p,cx,cy,1.24),4,'',80,True)
    if ridge:
        r=random.Random(seed+5)
        for i in range(max(2,int(rx/26))):
            x=cx+(i-(rx//26-1)/2)*rx*.42+r.uniform(-6,6);y=cy+r.uniform(-.15,.25)*ry;h=min(rx,ry)*r.uniform(.42,.62)
            b.line([(x-h*.8,y+h*.5),(x,y-h*.5),(x+h*.8,y+h*.5)],6,'',200);b.line([(x,y-h*.5),(x+h*.12,y-h*.05),(x-h*.05,y+h*.3)],4,'',150)
def waves(b,x,y,n,s,depth=130):
    for k in range(n):
        q=[(x+k*s*2.1+s*math.cos(a/10*math.pi),y-s*.55*math.sin(a/10*math.pi)) for a in range(10,-1,-1)];b.line(q,4.5,'',depth)
def ship(b,x,y,s,f=1):
    X=lambda a,c:(x+f*a*s,y+c*s)
    hull=curve([X(-1.05,-.52),X(-.92,.02),X(-.5,.30),X(0,.36),X(.5,.30),X(.92,.02),X(1.12,-.62)],14);deck=curve([X(1.12,-.62),X(.55,.02),X(0,.08),X(-.55,.02),X(-1.05,-.52)],14)
    b.keep(hull+deck,2);b.sink(hull+deck[1:],120,'',2);b.line(hull,7,'');b.line(deck,5,'')
    cu=[];a=-1.2;px,py=X(1.12,-.62)
    for i in range(40):
        cu.append((px,py));a-=.02+.0062*i;px+=f*math.cos(a)*s*.045;py+=math.sin(a)*s*.045
    b.line(cu,6,'')
    sail=curve([X(-.62,-1.35),X(-.50,-.85),X(-.62,-.28)],10)+curve([X(.62,-.28),X(.84,-.80),X(.62,-1.35)],10)
    b.keep(sail,2);b.sink(sail,110,'o',2);b.line(sail,6,'',230,True);b.line([X(0,-1.55),X(0,.05)],6,'')
    for k in(-.3,.33):b.line([X(k,-1.35),X(k*1.15,-.8),X(k,-.28)],4,'',200)
def plaitband(b,x0,x1,y,h,per,wd=7):
    # our own border: two cords that cross over and under
    n=int((x1-x0)/3);
    for c in(0,1):
        pts=[(x0+i*3,y+h*.5*math.sin(2*math.pi*(i*3)/per+math.pi*c)) for i in range(n+1)]
        seg=[]
        for p in pts:
            ph=((p[0]-x0)/per*2)%1;k=int((p[0]-x0)/per*2+.0)
            under=(k+c)%2==0 and (ph<.13 or ph>.87) or ((k+c)%2==1 and False)
            if under:
                if len(seg)>1:b.line(seg,wd,'',200)
                seg=[]
            else:seg.append(p)
        if len(seg)>1:b.line(seg,wd,'',200)
