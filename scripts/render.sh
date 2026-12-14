#!/bin/bash
# render.sh deck.pptx outdir : 全スライドを PNG にし、一覧 sheet.png も作る。LibreOffice と poppler が必要。
# Mac では Meiryo が LibreOffice から見えず字形が崩れるので、確認用の写しだけヒラギノに置き換えて描く（元の pptx は変えない）。
set -e; IN="$(cd "$(dirname "$1")" && pwd)/$(basename "$1")"; mkdir -p "$2"; OUT="$(cd "$2" && pwd)"; T=$(mktemp -d); trap 'rm -rf "$T"' EXIT
python3 - "$IN" "$T/deck.pptx" <<'P'
import sys, zipfile, platform
with zipfile.ZipFile(sys.argv[1]) as a, zipfile.ZipFile(sys.argv[2], "w", zipfile.ZIP_DEFLATED) as b:
    for i in a.infolist():
        d = a.read(i)
        if platform.system() == "Darwin" and i.filename.endswith(".xml"): d = d.replace(b'"Meiryo"', b'"Hiragino Sans"')
        b.writestr(i, d)
P
soffice "-env:UserInstallation=file://$T/p" --headless --convert-to pdf --outdir "$T" "$T/deck.pptx" >/dev/null 2>&1
rm -f "$OUT"/slide-*.png; pdftoppm -r 96 -png "$T/deck.pdf" "$OUT/slide"; cp "$T/deck.pdf" "$OUT/deck.pdf"
command -v montage >/dev/null && montage "$OUT"/slide-*.png -tile 4x -geometry 640x+6+6 -background '#888' "$OUT/sheet.png"; ls "$OUT"
