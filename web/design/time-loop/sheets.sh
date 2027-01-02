#!/bin/bash
# labelled sheets of every screen. sheets.sh FOLDER_WITH_PHOTOS
cd "$(dirname "$0")"; O="${1:?folder}"; D=pictures/screens; mkdir -p "$D"
sh_(){ o=$1; h=$2; per=$3; shift 3; a=(); for x in "$@"; do a+=("$O/${x%%|*}.png|${x#*|}"); done; python3 sheet.py "$D/$o.jpg" $h $per "${a[@]}"; }
sh_ 1-phone 1400 4 "01|Home" "02|Home, over budget" "03|Home, scrolled down" "04|Sign in"
sh_ 2-phone 1400 4 "05|Loading" "06|Add" "07|Saved" "08|Edit an entry"
sh_ 3-phone 1400 4 "09|History" "10|History, nothing found" "11|Charts" "12|Charts, scrolled"
sh_ 4-phone 1400 4 "13|Charts, end" "14|Credit cards" "15|New card" "16|Import"
sh_ 5-phone 1400 4 "17|Import, check" "18|Categories" "19|Monthly summary" "20|Settings"
sh_ 6-phone 1400 4 "21|Settings, loans" "22|Settings, end" "23|Copy from the Sheet" "24|Small messages"
sh_ 7-computer 1000 2 "w1|Home" "w2|Home, over budget" "w3|Sign in" "w4|Add" "w5|History" "w6|Charts"
sh_ 8-computer 1000 2 "w7|Credit cards" "w8|Import" "w9|Categories" "wa|Monthly summary" "wb|Settings" "wc|Edit an entry" "wm|Home, scrolled down" "wn|Import, check"
