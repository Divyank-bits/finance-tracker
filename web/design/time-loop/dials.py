# contrast of the numbers painted on the dials, measured on the finished screens: darkest strokes against the plate around them
import sys,math
from PIL import Image
O=sys.argv[1]
f=lambda v:(v/255)/12.92 if v<=10 else ((v/255+.055)/1.055)**2.4
L=lambda p:.2126*f(p[0])+.7152*f(p[1])+.0722*f(p[2])
def m(im,x,y,r):
    a=sorted(L(p) for p in im.crop([int(2*(x-r)),int(2*(y-r)),int(2*(x+r)),int(2*(y+r))]).getdata());n=len(a);d=sum(a[:n//12])/(n//12);l=sum(a[n//2:n*9//10])/len(a[n//2:n*9//10]);return (l+.05)/(d+.05)
for n,x,y,u,k,rr in [('h',195,194,127.1,.681,.10),('ho',195,194,127.1,.681,.10),('wh',740,262,174.6,.681,.10),('who',740,262,174.6,.681,.10),('ad',118,30,230,.6825,.12),('wad',432,300,330,.6825,.12)]:
    im=Image.open(f'{O}/{n}.png').convert('RGB');o=[]
    for d in range(5,31,5):
        a=d*12*math.pi/180;X=x+k*u*math.sin(a);Y=y-k*u*math.cos(a)
        if 0<X<im.width/2-9 and 9<Y<im.height/2:o.append(f'{d}:{m(im,X,Y,rr*u):.1f}')
    print(n,' '.join(o))
