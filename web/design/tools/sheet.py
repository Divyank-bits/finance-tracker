# One sheet from many pictures: sheet.py out.jpg <columns> <width of each> picture...   Needs Pillow.
import sys
from PIL import Image
o, c, w = sys.argv[1], int(sys.argv[2]), int(sys.argv[3])
L = [Image.open(p).convert('RGB') for p in sys.argv[4:]]
L = [p.resize((w, p.height * w // p.width), Image.LANCZOS) for p in L]
rows = [L[i:i + c] for i in range(0, len(L), c)]
S = Image.new('RGB', (c * (w + 6), sum(max(p.height for p in r) + 6 for r in rows)), (60, 60, 90)); y = 0
for r in rows:
    for i, p in enumerate(r): S.paste(p, (i * (w + 6), y))
    y += max(p.height for p in r) + 6
S.save(o, quality=88)
