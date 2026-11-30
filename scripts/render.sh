#!/bin/zsh
# Render a pptx to PDF with the installed PowerPoint, then split it into PNG pages in ./render next to the pptx.
# Usage: render.sh file.pptx
# PowerPoint is sandboxed: every file outside its own container triggers a "Grant File Access" prompt.
# So we copy the deck INTO PowerPoint's container, export there (no prompt), and copy the PDF back.
set -e
D="$(cd "$(dirname "$1")" && pwd)"; SRC="$D/$(basename "$1")"; P="${SRC%.pptx}.pdf"
BOX="$HOME/Library/Containers/com.microsoft.Powerpoint/Data/tmp/claude-render"
mkdir -p "$BOX"
# unique name: PowerPoint can export a stale cached copy when a same-named file was opened before
STAMP="$(date +%s)-$$"
F="$BOX/$STAMP-$(basename "$1")"; OUT="$BOX/$STAMP.pdf"
cp "$SRC" "$F"; rm -f "$P"
osascript <<A
tell application "Microsoft PowerPoint"
  open POSIX file "$F"
  -- never use "active presentation": the user may have their own deck open and in front (2026-11-19 incident).
  set target to missing value
  repeat 20 times
    repeat with i from 1 to (count of presentations)
      try
        if (full name of presentation i) is "$F" then set target to presentation i
      end try
    end repeat
    if target is not missing value then exit repeat
    delay 0.5
  end repeat
  if target is missing value then error "render copy did not open"
  save target in (POSIX file "$OUT") as save as PDF
  -- close only our own copy (its name carries the unique stamp)
  repeat with i from (count of presentations) to 1 by -1
    try
      if (full name of presentation i) contains "$STAMP" then close presentation i saving no
    end try
  end repeat
end tell
A
for i in 1 2 3 4 5 6 7 8 9 10; do [ -s "$OUT" ] && break; sleep 1; done
cp "$OUT" "$P"; rm -f "$F" "$OUT"
python3 - "$P" <<'PY'
import sys, pypdf, subprocess, os, glob
p = sys.argv[1]; d = os.path.join(os.path.dirname(p), 'render'); os.makedirs(d, exist_ok=True)
for old in glob.glob(f'{d}/s*.png'): os.remove(old)
r = pypdf.PdfReader(p)
for i, pg in enumerate(r.pages, 1):
    w = pypdf.PdfWriter(); w.add_page(pg); one = f'{d}/s{i}.pdf'; w.write(one)
    subprocess.run(['sips', '-s', 'format', 'png', '-Z', '1600', one, '--out', f'{d}/s{i}.png'], capture_output=True); os.remove(one)
print(len(r.pages), 'pages rendered')
PY
