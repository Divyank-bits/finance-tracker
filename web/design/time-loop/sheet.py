# sheet.py out.jpg height per_row picture|label ...   (labels are optional)
import sys,os
from PIL import Image,ImageDraw,ImageFont
out,h,*n=sys.argv[1:];h=int(h);per=99
if n and n[0].isdigit():per=int(n.pop(0))
f=None
for p in ['/usr/share/fonts/truetype/dejavu/DejaVuSerif-Bold.ttf','/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf']:
    if os.path.exists(p):f=ImageFont.truetype(p,34);break
a=[]
for x in n:
    p,_,t=x.partition('|');i=Image.open(p).convert('RGB');a.append((i.resize((round(i.width*h/i.height),h),Image.LANCZOS),t))
L=64 if any(t for _,t in a) else 0;rows=[a[i:i+per] for i in range(0,len(a),per)];W=max(sum(i.width for i,_ in r)+24*(len(r)+1) for r in rows);o=Image.new('RGB',(W,len(rows)*(h+L+24)+24),'#05060f');d=ImageDraw.Draw(o);y=24
for r in rows:
    x=24
    for i,t in r:
        if t:d.text((x+2,y+8),t,font=f,fill='#E9DFC6')
        o.paste(i,(x,y+L));x+=i.width+24
    y+=h+L+24
o.save(out,quality=88);print(out,o.size,os.path.getsize(out)//1000,'KB')
