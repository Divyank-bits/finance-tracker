#!/bin/bash
# turns our drawn dials into plain picture files for the path tracer
cd "$(dirname "$0")"; T="$1"; mkdir -p "$T"; for k in ${2:-enamel moon small plain hub paper}; do timeout 60 google-chrome --headless=new --user-data-dir="$T/pd" --hide-scrollbars --window-size=1600,1600 --virtual-time-budget=6000 --screenshot="$T/$k.png" "file://$(pwd | sed 's/ /%20/g')/dial.html?k=$k" >/dev/null 2>&1; python3 -c "import sys;from PIL import Image;Image.open(sys.argv[1]).convert('RGB').save(sys.argv[2])" "$T/$k.png" "$T/$k.ppm"; done
