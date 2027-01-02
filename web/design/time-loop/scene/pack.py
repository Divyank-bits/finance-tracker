# makes the small WebP files the app will use from the big drawings. pack.py bigfolder outfolder
import sys,os,io
from PIL import Image,ImageDraw,ImageFilter,ImageChops
b,o=sys.argv[1:3];LIM=190_000;g=lambda n:Image.open(f'{b}/{n}.png')
def save(im,n,q=82,lo=40):
    while 1:
        f=io.BytesIO();im.save(f,'WEBP',quality=q,method=6,alpha_quality=90)
        if f.tell()<LIM or q<=lo:break
        q-=6
    open(f'{o}/{n}.webp','wb').write(f.getvalue());print(f'{n:22} {im.width}x{im.height} q{q} {f.tell()//1000} KB'+(' TOO BIG' if f.tell()>200_000 else ''))
def fit(im,w):return im.resize((w,round(im.height*w/im.width)),Image.LANCZOS) if im.width>w else im
def only(im,rings): # a lit picture keeps only its rings, the rest is never seen
    m=Image.new('L',im.size,0);d=ImageDraw.Draw(m)
    for x,y,r in rings:d.ellipse([x-r,y-r,x+r,y+r],fill=255)
    return Image.composite(im.convert('RGB'),Image.new('RGB',im.size,0),m)
P=[(195,194,150*1.34),(82,394,42*1.34),(308,394,42*1.34)];W=[(540,262,206*1.34),(196,404,76*1.34),(884,404,76*1.34)];k=lambda a,s=2:[(x*s,y*s,r*s) for x,y,r in a]
for s in ['','-over']:
    save(g('home-phone'+s),'home-phone'+s);save(only(g(f'home-phone{s}-lit'),k(P)),f'home-phone{s}-lit')
    save(fit(g('home-wide'+s),1620),'home-wide'+s);save(fit(only(g(f'home-wide{s}-lit'),k(W)),1620),f'home-wide{s}-lit')
save(g('gate-phone'),'gate-phone');save(fit(g('gate-wide'),1800),'gate-wide');save(g('strip'),'strip');save(only(g('strip-lit'),k([(950,96,76*1.34)])),'strip-lit')
for n in ['saved','gauge','gauge-lit','cards','cards-lit','import','floor','wheel','wheel-lit','hand','cap','bead','shroom','gear-lamp']+[f'gear-{i}' for i in (16,20,22,27,33,38,46)]:
    i=g(n)
    if n=='wheel-lit':
        a=Image.new('L',i.size,0);d=ImageDraw.Draw(a);d.ellipse([0,0,1299,1299],fill=255);d.ellipse([650-465]*2+[650+465]*2,fill=0);i=Image.composite(i.convert('RGB'),Image.new('RGB',i.size,0),a)
    if n in('wheel','gauge'): # panes that are spent are dark and cold
        u=i.width/2.6;c=i.width/2;a=Image.new('L',i.size,0);d=ImageDraw.Draw(a);d.ellipse([c-1.075*u]*2+[c+1.075*u]*2,fill=255);d.ellipse([c-.957*u]*2+[c+.957*u]*2,fill=0);j=i.convert('RGB');q=j.convert('L').point(lambda v:int(v*.55));i=Image.composite(Image.merge('RGB',(q.point(lambda v:int(v*.80)),q,q.point(lambda v:int(v*.98)))),j,a.filter(ImageFilter.GaussianBlur(u/130)))
    if n=='cards':i=i.convert('RGB').point(lambda v:int(v*.66))
    if n=='import':i=i.crop((140,0,1080,620))
    save(i,n)
# moments: soft edges, see-through, 400 x 530
def soft(im,box,n,r=.90):
    im=im.convert('RGB').crop(box).resize((400,530),Image.LANCZOS);m=Image.new('L',(400,530),0);ImageDraw.Draw(m).ellipse([200-200*r+18,265-265*r+18,200+200*r-18,265+265*r-18],fill=255);im.putalpha(m.filter(ImageFilter.GaussianBlur(17)));save(im,'m-'+n)
s=g('saved');soft(s,(170,300,570,830),'entry-saved');i=g('import');h=560;soft(i,(470,30,470+round(h/1.325),30+h),'statement-read')
c=g('home-phone-over').convert('RGB');l=g('home-phone-over-lit').convert('RGB');m=Image.new('L',c.size,0);ImageDraw.Draw(m).pieslice([390-330,388-330,390+330,388+330],270-4*360/70,270,fill=255);c=Image.composite(l,c,m);hd=g('hand');u=300/1.18
def put(c,deg,al):
    L=.8*u;w,hh=round(.266*L),round(1.33*L);q=hd.resize((w,hh),Image.LANCZOS);S=Image.new('RGBA',(800,800),(0,0,0,0));S.paste(q,(400-w//2,round(400-1.02*L)));S=S.rotate(-deg,Image.BICUBIC);S.putalpha(S.getchannel('A').point(lambda v:int(v*al)));c.paste(S,(390-400,388-400),S)
for j in range(6,0,-1):put(c,324+j*(7+j*.8),.34-.04*j)
put(c,324,1);cp=g('cap').resize((38,38),Image.LANCZOS);c.paste(cp,(390-19,388-19),cp);r=330;soft(c,(390-r,388-round(r*1.325)+60,390+r,388+round(r*1.325)+60),'over-budget',.97)
c=g('home-wide');x,y=884*2,404*2;r=190;soft(c,(x-r,y-round(r*1.325),x+r,y+round(r*1.325)),'nothing-found')
lp=g('loop');I=Image.new('RGBA',(400,530),(0,0,0,0));q=lp.resize((380,380),Image.LANCZOS);gl=Image.new('RGBA',(400,530),(0,0,0,0));gl.paste((255,150,40,110),(10,75),q.getchannel('A').point(lambda v:v//2));I=Image.alpha_composite(gl.filter(ImageFilter.GaussianBlur(14)),I);t=Image.new('RGBA',(400,530),(0,0,0,0));t.paste(q,(10,75),q);save(Image.alpha_composite(I,t),'m-loan-returned')
pv=g('gate-wide').convert('RGB');save(pv.crop((1100,40,2420,634)).resize((400,180),Image.LANCZOS),'preview')
