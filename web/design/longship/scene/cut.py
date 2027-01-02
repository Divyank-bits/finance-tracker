import struct,random,math
from PIL import Image,ImageDraw,ImageFilter,ImageChops
from carving import blob,grow
import os;D=os.environ['OUT']+'/'
def soft(size,poly,b):m=Image.new('L',size);ImageDraw.Draw(m).polygon(poly,fill=255);return m.filter(ImageFilter.GaussianBlur(b))
def put(im,m,f):im=im.convert('RGBA');im.putalpha(m);im.save(D+f,optimize=True)
def wp(im,m,f):im=im.convert('RGBA');im.putalpha(m);im.save(D+f,quality=86)
# islands: only the land and its cut shore
p=blob(88,88,56,50,21,90,.22);put(Image.open('b7.png'),soft((176,176),grow(p,88,88,1.30),3),'stop.png')
p=blob(112,104,82,68,33,90,.16);put(Image.open('b4.png'),soft((220,200),grow(p,112,104,1.16),3),'home-port.png')
# the oath tablet: a hand-cut outline, with a lit upper edge and a dark lower one
W,H=700,380;r=random.Random(5);o=[]
def side(a,b,n):
    for i in range(n):
        t=i/n;o.append((a[0]+(b[0]-a[0])*t+r.uniform(-2.2,2.2),a[1]+(b[1]-a[1])*t+r.uniform(-2.2,2.2)))
side((34,8),(672,6),60);side((690,26),(692,350),34);side((670,373),(30,374),60);side((10,346),(9,32),34)
t=Image.open('b3.png').convert('RGB');m=Image.new('L',(W,H));ImageDraw.Draw(m).polygon(o,fill=255);m=m.filter(ImageFilter.GaussianBlur(.9))
def edge(t,m):
    hi=ImageChops.subtract(m,ImageChops.offset(m.filter(ImageFilter.GaussianBlur(2.5)),4,4)).point(lambda v:min(255,int(v*.75)));lo=ImageChops.subtract(m,ImageChops.offset(m.filter(ImageFilter.GaussianBlur(3)),-5,-5)).point(lambda v:min(255,int(v*1.1)))
    t=Image.composite(Image.new('RGB',t.size,(40,18,6)),t,lo);return Image.composite(Image.new('RGB',t.size,(232,150,70)),t,hi)
def holes(t,m):  # the cord through the two holes
    d=ImageDraw.Draw(t)
    for y in(104,276):d.ellipse([33,y-17,66,y+17],fill=(14,8,5))
    return t
base=holes(edge(t,m),m)
def cord(im):
    L=Image.new('RGBA',im.size);d=ImageDraw.Draw(L)
    for dx,col,w in((3,(20,10,5,190),15),(0,(120,84,48,255),12),(-2,(176,130,78,255),5)):
        d.line([(50+dx,104),(40+dx,150),(44+dx,230),(50+dx,276)],fill=col,width=w,joint='curve')
    for i in range(22):
        y=106+i*8;x=50-10*math.sin((y-104)/172*math.pi);d.line([(x-6,y+3),(x+6,y-3)],fill=(70,44,22,200),width=2)
    im.alpha_composite(L);return im
a=base.convert('RGBA');a.putalpha(m);a=cord(a);a.save(D+'tablet.webp',quality=86)
# the kept oath: the tablet is split in two across its width
z=[(498,-5)];y=0
while y<H:y+=r.uniform(14,30);z.append((498+r.uniform(-16,16),y))
z.append((498,H+5))
L_=Image.new('L',(W,H));ImageDraw.Draw(L_).polygon([(-5,-5)]+z+[(-5,H+5)],fill=255);R_=ImageChops.invert(L_)
out=Image.new('RGBA',(W,H))
def piece(mask,ang,c,off,rope):
    mm=ImageChops.multiply(m,mask.filter(ImageFilter.GaussianBlur(.8)));q=holes(edge(t,mm),mm).convert('RGBA');q.putalpha(mm)
    if rope:q=cord(q)
    q=q.rotate(ang,Image.BICUBIC,center=c,translate=off);out.alpha_composite(q)
piece(R_,-5.5,(600,190),(4,6),False);piece(L_,0,(0,0),(0,0),True);out.save(D+'tablet-paid.webp',quality=86)
# the sail: shading picture, mask, and the yard with its ropes
import array
f=open('s10.bin','rb');w,h=struct.unpack('2i',f.read(8));raw=f.read();f.close()
s=Image.open('s10.png').convert('RGB');M=Image.new('L',(w,h));RG=Image.new('L',(w,h));a1=M.load();a2=RG.load()
for y in range(h):
    for x in range(w):
        i=(y*w+x)*22;k=struct.unpack_from('e',raw,i+20)[0];k=int(k)//8
        if k==3:a1[x,y]=255
        elif k>0:a2[x,y]=255
M=M.filter(ImageFilter.MaxFilter(3)).filter(ImageFilter.GaussianBlur(.8));RG=RG.filter(ImageFilter.GaussianBlur(.7))
bb=(0,0,w,int(h*.93));print(ImageChops.lighter(M,RG).getbbox(),w,h)
b=ImageChops.lighter(M,RG).getbbox();b=(b[0],max(0,b[1]),b[2],min(b[3],M.getbbox()[3]+4))
g=s.convert('L').point(lambda v:min(255,int(v*1.06)));g=ImageChops.lighter(g,M.point(lambda v:0 if v>200 else 200));g.crop(b).save(D+'sail.jpg',quality=86);q=Image.new('RGBA',(w,h),(0,0,0,0));q.putalpha(M);q.crop(b).save(D+'sail-mask.png',optimize=True)
q=s.copy().convert('RGBA');q.putalpha(RG);q.crop(b).save(D+'rig.webp',quality=84)
print('sail',b)
# five heaps of gold
o=Image.new('RGB',(100,500))
for i in range(5):o.paste(Image.open(f'pi{i}.png').convert('RGB').crop((28,58,172,200)).resize((100,100),Image.LANCZOS),(0,100*i))
o.save(D+'piles.jpg',quality=86)
# the small moment pictures, and the preview
c=lambda f,box,size,n:Image.open(D+f).convert('RGB').crop(box).resize(size,Image.LANCZOS).save(D+n,quality=84)
c('coins.jpg',(150,300,610,837),(288,336),'m-saved.jpg');c('letter.jpg',(150,20,560,498),(288,336),'m-letter.jpg');c('B-phone-over.jpg',(60,180,720,950),(288,336),'m-storm.jpg')
im=Image.open(D+'planks.jpg').convert('RGB').crop((0,0,560,653)).point(lambda v:int(v*.55));tt=Image.open(D+'tablet-paid.webp');tt=tt.resize((520,282),Image.LANCZOS);im.paste(tt,(20,185),tt);im.resize((288,336),Image.LANCZOS).save(D+'m-oath.jpg',quality=84)
x=Image.open(D+'C-wide-now.jpg').convert('RGB');x.crop((330,80,1830,755)).resize((400,180),Image.LANCZOS).save(D+'preview.jpg',quality=84)
