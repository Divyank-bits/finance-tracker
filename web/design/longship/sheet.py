import sys
from PIL import Image
out,h,*n=sys.argv[1:];h=int(h);a=[Image.open(x).convert('RGB') for x in n];a=[i.resize((int(i.width*h/i.height),h),Image.LANCZOS) for i in a];o=Image.new('RGB',(sum(i.width for i in a)+20*(len(a)+1),h+40),'#05060f');x=20
for i in a:o.paste(i,(x,20));x+=i.width+20
o.save(out,quality=91)
