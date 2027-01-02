#!/bin/bash
# draws every picture of Time Loop again. build.sh WORKFOLDER OUTFOLDER [quick]   full quality is slow; quick is rough, for a test (about 3 minutes)
set -e; cd "$(dirname "$0")"; E="$PWD"; mkdir -p "$1/big" "$2"; W="$(cd "$1"; pwd)"; OUT="$(cd "$2"; pwd)"; S=1; [ "$3" = quick ] && S=12; n(){ echo $(( ($1+S-1)/S )); }
bash tex.sh "$W/tex" "enamel moon plain hub paper"; for k in moon forest wheels develop cut; do gcc -O3 -march=native -ffast-math -w -o "$W/$k" $k.c -lm -lpthread; done; cd "$W"; N="nice -n 10"
# the moon clock: ring dark and ring lit, no hand (the app draws the hand)
for k in "big 800 0 bdark" "big 800 70 blit" "over 800 0 odark" "over 800 70 olit"; do set -- $k; $N ./moon $1 $2 $(n 20) 4 tex $4.bin $3 bare; done; for k in last next; do $N ./moon $k 400 $(n 20) 4 tex ${k:0:1}dark.bin 0; $N ./moon $k 400 $(n 20) 4 tex ${k:0:1}lit.bin 70; done
png(){ python3 -c "import sys;from PIL import Image;Image.open(sys.argv[1]).save(sys.argv[2])" "$1" "big/$2.png"; }; export -f png; export N
wood(){ set -- $1; $N ./forest $1 $2 2 $3.bin l$4.bin n$4.bin f-$5.ppm; png f-$5.ppm $5; rm f-$5.ppm; echo $5; }; export -f wood
printf '%s\n' "strip now bdark dark strip" "strip now blit lit strip-lit" "gate now blit lit gate-phone" "hall now blit lit gate-wide" "phone now bdark dark home-phone" "phone now blit lit home-phone-lit" "phone over odark dark home-phone-over" "phone over olit lit home-phone-over-lit" "wide now bdark dark home-wide" "wide now blit lit home-wide-lit" "wide over odark dark home-wide-over" "wide over olit lit home-wide-over-lit" | xargs -d '\n' -P 4 -I{} bash -c 'wood "$1"' _ {}
# single things on a see-through ground
one(){ $N ./wheels $1 $2 $3 $(n 24) 1 4 tex s.bin $4 2>/dev/null; ./develop "1 1 1" 1.12 -1 t.ppm s.bin; ./cut t.ppm s.bin s.pam; python3 - s.pam "big/$5.png" <<'P'
import sys
from PIL import Image
b=open(sys.argv[1],'rb').read();h,d=b.split(b'ENDHDR\n',1);t=dict(l.split(b' ',1) for l in h.split(b'\n') if b' ' in l);Image.frombytes('RGBA',(int(t[b'WIDTH']),int(t[b'HEIGHT'])),d).save(sys.argv[2])
P
echo $5; }
one hand 300 1500 0 hand; one cap 200 200 0 cap; one bead 200 200 0 bead; one shroom 480 480 0 shroom; one loop 560 560 0 loop; one lamp 912 912 56 gear-lamp; for k in 16 20 22 27 33 38 46; do one gear $((k*16+72)) $((k*16+72)) $k gear-$k; done
# wheels in the moss; "lit" also keeps the glow of the teeth
moss(){ $N ./wheels $1 $2 $3 $(n $4) 1 4 tex w.bin 2>/dev/null; ./develop "1 1 1" 1.12 0 t.ppm w.bin; png t.ppm $5$6; if [ -n "$6" ]; then ./develop "1 1 .02" 1.12 0 t.ppm w.bin; png t.ppm $5; fi; echo $5; }
moss saved 780 1000 30 saved; moss gauge 440 440 30 gauge -lit; moss cards 1200 690 18 cards -lit; moss import 1080 620 20 import; moss floor 780 1100 12 floor; moss top 1300 1300 20 wheel -lit
python3 "$E/pack.py" big "$OUT"
