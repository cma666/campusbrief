#!/usr/bin/env bash
# Rebuild the deck and export a PDF through Microsoft PowerPoint (macOS).
#   NODE_PATH  - node_modules containing pptxgenjs, sharp and lucide
#   PPTX_SKILL - folder that holds scripts/apply_theme.js (writes theme colours; optional)
#   PY         - optional python with pypdfium2 + Pillow, to render previews into $1
set -e
cd "$(dirname "$0")"
: "${NODE_PATH:?Set NODE_PATH to a node_modules folder with pptxgenjs, sharp and lucide}"
export NODE_PATH PPTX_SKILL
node build-deck.cjs
F="$PWD/CampusBrief_GE2340_Group13.pptx"; O="$PWD/CampusBrief_GE2340_Group13.pdf"; rm -f "$O"
osascript -e "tell application \"Microsoft PowerPoint\"
open POSIX file \"$F\"
delay 3
save active presentation in POSIX file \"$O\" as save as PDF
close active presentation saving no
end tell"
if [ -n "$1" ] && [ -n "$PY" ]; then
  mkdir -p "$1"; rm -f "$1"/*.png
  "$PY" -c "
import pypdfium2 as p,sys
from PIL import Image
d=p.PdfDocument(sys.argv[1]);ims=[d[i].render(scale=1.6).to_pil() for i in range(len(d))]
w,h=ims[0].size
for k in range(0,len(ims),4):
  g=Image.new('RGB',(w*2,h*2),'white')
  for j,im in enumerate(ims[k:k+4]): g.paste(im,((j%2)*w,(j//2)*h))
  g.save(f'{sys.argv[2]}/grid{k//4+1}.png')
print(len(ims),'pages')" "$O" "$1"
fi
