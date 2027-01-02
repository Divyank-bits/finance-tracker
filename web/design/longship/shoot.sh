#!/bin/bash
# shoot.sh outdir name|query|size ... ; 4 pictures at a time
cd "$(dirname "$0")"; export O="$1"; shift; mkdir -p "$O"; export U="file://$(pwd | sed 's/ /%20/g')/${PAGE:-home}.html"
one(){ IFS='|' read -r f qs sz <<<"$1"; timeout 60 google-chrome --headless=new --user-data-dir="$O/p-$f" --allow-file-access-from-files --hide-scrollbars --force-device-scale-factor=2 --window-size=$sz --virtual-time-budget=8000 --screenshot="$O/$f.png" "$U?$qs" >/dev/null 2>&1; rm -rf "$O/p-$f"; }; export -f one
printf '%s\n' "$@" | xargs -d '\n' -P 4 -I{} bash -c 'one "$1"' _ {}
