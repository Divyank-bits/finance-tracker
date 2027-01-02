#!/bin/bash
# checks every screen. checkall.sh [only these screens]
cd "$(dirname "$0")"; U="file://$(pwd | sed 's/ /%20/g')/screens.html"; export U
L=$(mktemp)
one(){ D=$(mktemp -d); W=390,900; case "$1" in *computer*) W=1280,900;; esac; echo "$1: $(timeout 60 google-chrome --headless=new --user-data-dir=$D --allow-file-access-from-files --window-size=$W --virtual-time-budget=9000 --dump-dom "$U?$1&check=1" 2>/dev/null | grep -o '<pre id="r">.*</pre>' | sed 's/<[^>]*>//g')"; rm -rf $D; }; export -f one
for p in ${@:-home home\&mode=over signin waiting refused add edit saved history nothing charts cards cardform import check categories summary settings lending copy moments more}; do echo "p=$p"; done > "$L"
[ -z "$1" ] && for p in home home\&mode=over signin waiting add history charts cards cardform import check categories summary settings edit copy more; do echo "p=$p&size=computer"; done >> "$L"
xargs -d '\n' -P 4 -I{} bash -c 'one "$1"' _ {} < "$L"
