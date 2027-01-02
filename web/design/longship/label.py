# label.py out.jpg columns height name=label ...   a sheet with a name over each picture
import sys
from PIL import Image,ImageDraw,ImageFont
out,c,h,*n=sys.argv[1:];c=int(c);h=int(h);f=ImageFont.truetype('/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf',26)
I=[]
for x in n:
    p,l=x.split('=',1);i=Image.open(p).convert('RGB');I.append((i.resize((int(i.width*h/i.height),h),Image.LANCZOS),l))
w=max(i.width for i,_ in I);r=-(-len(I)//c);o=Image.new('RGB',(c*(w+20)+20,r*(h+62)+20),'#05060f');d=ImageDraw.Draw(o)
for k,(i,l) in enumerate(I):x=20+(k%c)*(w+20);y=20+(k//c)*(h+62);d.text((x,y),l,fill='#FFB060',font=f);o.paste(i,(x,y+40))
o.save(out,quality=88);print(out,o.size)
