#!/bin/bash
# draw.sh RAW   makes every Longship picture again. RAW is an empty folder for the big raw files (needs about 1 GB). 4 threads, about one hour.
# The food steps: LIT=0..10. The treasure steps: GOLD=0 .25 .5 .75 1
set -e; export OUT="$(cd "$(dirname "$0")" && pwd)"; RAW="$1"; mkdir -p "$RAW"; cd "$RAW"
for p in north dev oil;do gcc -O3 -march=native -fno-math-errno -fno-trapping-math -w -o $p "$OUT/$p.c" -lm -lpthread;done   # never -ffast-math
cp "$OUT"/{carving,boards,cut}.py .; python3 boards.py
png(){ python3 -c "from PIL import Image;Image.open('$1').save('$2.png')"; }
jpg(){ python3 -c "
import os;from PIL import Image;Image.open('$1.png').convert('RGB').save(os.environ['OUT']+'/$2.jpg',quality=84,progressive=True)"; }
d(){ nice ./north $2 $3 $4 $5 $1.bin; ./dev $1.bin $1.ppm $6 $7 $8; png $1.ppm $1; [ -n "$KEEP" ] || rm $1.bin; rm $1.ppm; }          # name scene w h samples exposure clean look
p(){ nice ./north $S $2 $3 $4 $1.bin; ./dev $1.bin $1.a.ppm $5 2 $S; ./oil $1.bin $1.a.ppm $1.b.ppm $6; png $1.b.ppm $1; rm $1.bin $1.a.ppm $1.b.ppm; } # painted: S=1 day, S=2 storm
# the deck
d f1 3 780 1492 26 1.25 3 3; jpg f1 C-phone-now; d f3 3 2160 1600 12 1.25 4 3; jpg f3 C-wide-now
export RAIN=1; d f2 4 780 1492 20 1.4 3 3; jpg f2 C-phone-over; d f4 4 2160 1600 9 1.4 4 3; jpg f4 C-wide-over; unset RAIN
# the treasure close up, the hold
DROP=1 d f5 6 780 960 24 1.25 3 3; jpg f5 coins; DROP=0 d f6 6 780 960 24 1.25 3 3; jpg f6 treasure
for i in 0 1 2;do OPEN=$i d h$i 5 1000 700 20 1.25 3 3; jpg h$i hold-$i;done
# carved wood
export LK=1.45 DP=.022 PL=.14
BOARD=map.ppm BW=.78 NU=900 d b1 7 780 440 22 1.15 1 3; jpg b1 map-phone; BOARD=mapw.ppm BW=2.16 NU=1900 d b2 7 2160 440 16 1.15 1 3; jpg b2 map-wide
BOARD=route.ppm BW=1.2 NU=1300 d b5 7 1200 560 18 1.15 1 3; jpg b5 route; BOARD=planks.ppm BW=1.2 NU=700 d b6 7 1200 840 14 1.15 1 3; jpg b6 planks
BOARD=stop.ppm BW=.176 NU=400 d b7 7 176 176 40 1.15 1 3; BOARD=home-port.ppm BW=.22 NU=500 d b4 7 220 200 40 1.15 1 3
LK=1.7 DP=.018 PL=.40 BOARD=tablet.ppm BW=.70 NU=900 ID=8 d b3 7 700 380 22 1.15 1 3; unset LK DP PL
# small things
d le 8 720 500 30 1.25 3 3; jpg le letter; for i in 0 1 2 3 4 5;do THING=$i d th$i 9 252 192 40 1.25 3 3; jpg th$i thing-$i;done
THING=0 FOV=14.5 TZ=.46 d ba 9 256 380 40 1.25 3 3; jpg ba barrel
i=0;for g in .02 .25 .55 .85 1.15;do GOLD=$g DROP=0 FOV=9.5 TZ=.42 EY=0 EX=-2.5 EZ=2.7 d pi$i 6 200 200 40 1.25 3 3;i=$((i+1));done
KEEP=1 d s10 10 704 560 30 1.0 2 0
# the paintings
S=1;export LIT=10;C="EX=-64 EY=-26 EZ=4 FOV=10.5 SY=-.02 TZ=5"
(export $C SX=-.24;p st 780 256 30 .95 0;jpg st strip-phone);(export $C SX=-.80;p sw 2160 300 20 .95 0;jpg sw strip-wide)
(export EX=-52 EY=-17 EZ=5 FOV=20 SX=.01 SY=-.16;p si 780 1688 20 .95 0;jpg si signin-phone;SAILS=0 p wa 780 1688 20 .95 0;jpg wa waiting-phone)
(export EX=-50 EY=-22 EZ=3.6 FOV=13.5 SY=-.050;SX=.10 p siw 1920 1200 10 .95 0;jpg siw signin-wide;SAILS=0 SX=0 p waw 1920 1200 10 .95 0;jpg waw waiting-wide)
(export EX=-105 EY=-36 EZ=4 FOV=8 SX=-.05 SY=-.02 FK=.011 FH=30;p no 700 480 24 1.15 0;jpg no m-nothing); unset LIT
python3 cut.py   # tablets, islands, sail, heaps of gold, small pictures, preview (uses B-phone-over.jpg)
