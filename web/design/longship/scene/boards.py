from carving import *
# 1 map head, phone and computer
def head(w,h,f,pts,isl,wv,coastpts,sh):
    b=B(w,h)
    for x,y,n,s in wv:waves(b,x,y,n,s)
    for c in coastpts:
        q=curve(c,14);b.keep(q+[(w*2,-99) if c[0][0]>w/2 else (-99,-99)],2);b.land(q+[(w*2,-99) if c[0][0]>w/2 else (-99,-99)]);b.line(q,7,'',150)
        # short lines along the shore, for cliffs
        for i in range(4,len(q)-4,7):
            (x0,y0),(x1,y1)=q[i-1],q[i+1];L=math.hypot(x1-x0,y1-y0) or 1;nx,ny=(y1-y0)/L,-(x1-x0)/L;s=1 if c[0][0]>w/2 else -1
            if c[0][1]>c[-1][1]:s=-s
            l=22+10*math.sin(i*1.7);b.line([(x0+nx*s*8,y0+ny*s*8),(x0+nx*s*l,y0+ny*s*l)],5,'',170)
    for i,(x,y,rx,ry) in enumerate(isl):island(b,x,y,rx,ry,i*7+3)
    dashes(b,curve(pts,40),24,13,10,'o')
    ship(b,*sh);b.sea();b.save(f)
head(780,440,'map.ppm',[(92,470),(88,390),(150,330),(300,330),(390,262),(455,196)],[(262,255,64,44),(470,372,86,42),(700,352,50,30)],
 [(330,90,3,15),(150,392,2,13),(590,262,2,14),(330,408,2,12),(620,428,2,13),(30,300,1,14)],[[(600,-20),(590,40),(660,80),(690,150),(760,170),(800,230)]],(545,168,56))
head(2160,440,'mapw.ppm',[(92,470),(88,392),(200,330),(430,350),(620,250),(820,300),(1040,330),(1250,240),(1440,215)],[(330,240,70,46),(560,372,92,40),(800,180,80,52),(1060,212,56,34),(1230,362,104,46),(1790,372,86,38)],
 [(660,90,3,15),(160,395,2,13),(960,90,3,15),(900,392,3,13),(1420,400,3,14),(1560,330,2,14),(1180,100,2,13),(1620,90,2,13),(2010,400,2,13)],[[(1800,-20),(1770,40),(1850,80),(1880,150),(1990,190),(2040,270),(2180,300)]],(1550,190,64))
# 2 the route that goes on for ever: 1200 x 560, repeats downwards
b=B(1200,560);p=[(92+17*math.sin(2*math.pi*y/280),y) for y in range(-60,640,4)]
def per(b,pts,dash,gap,wd):  # dashes that fit the height exactly
    P=dash+gap
    for k in range(-2,int(560/P)+2):
        seg=[(92+17*math.sin(2*math.pi*(k*P+t)/280),k*P+t) for t in range(0,dash+1,4)];b.line(seg,wd,'o')
per(b,p,25,15,10)
for x,y in((24,90),(20,330),(128,210),(130,470)):waves(b,x,y,1,11,110)
b.sea();b.save('route.ppm')
# 3 a stop: a small island, and the home harbour at the end
b=B(176,176);p=blob(88,88,56,50,21,90,.22);b.land(p);b.line(grow(p,88,88,1.06),7,'',150,True);b.line(grow(p,88,88,1.26),4,'',80,True);b.line([(56,108),(80,62),(104,108)],8,'',240);b.line([(92,84),(106,70),(124,104)],7,'',220);b.sea();b.save('stop.ppm')
b=B(220,200);p=blob(112,104,82,68,33,90,.16);b.land(p);b.line(grow(p,112,104,1.05),7,'',150,True);b.line(grow(p,112,104,1.2),4,'',80,True)
for x,y,k in((74,112,1),(122,92,1.25)):
    R=lambda a,c:(x+a*k,y+c*k)
    b.sink([R(-24,0),R(0,-34),R(24,0)],120,'o',2);b.line([R(-28,4),R(0,-36),R(28,4)],8,'',240);b.line([R(-20,4),R(-20,32),R(20,32),R(20,4)],7,'',220);b.sink([R(-6,32),R(-6,14),R(6,14),R(6,32)],220,'',1)
b.sea();b.save('home-port.ppm')
# 4 the oath tablet
b=B(700,380);plaitband(b,92,664,31,24,76,7);plaitband(b,92,664,349,24,76,7)
for y in(104,276):
    L=Image.new('L',(700,380));ImageDraw.Draw(L).ellipse([30,y-19,68,y+19],fill=255);b.d=ImageChops.lighter(b.d,L.filter(ImageFilter.GaussianBlur(2)))
b.line([(88,58),(672,58),(672,322),(88,322),(88,58)],6,'',200);b.save('tablet.ppm')
# 5 plain boards, used behind things
b=B(1200,840);b.sea();b.save('planks.ppm')
