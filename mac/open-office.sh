#!/bin/bash
# Opens one Local Office app:   open-office.sh docs|sheets|slides
# The page is copied to one fixed place and opened from there every time, so the browser keeps
# unsaved work and settings between launches. Nothing is uploaded.
set -euo pipefail

case "${1:-}" in
  docs) page_name="Local-Docs.html" ;;
  sheets) page_name="Local-Sheets.html" ;;
  slides) page_name="Local-Slides.html" ;;
  *) echo "Use: open-office.sh docs|sheets|slides" >&2; exit 2 ;;
esac
RES="$(cd "$(dirname "$0")" && pwd)"
DEST="$HOME/Library/Application Support/Local Office"
mkdir -p "$DEST"
page="$DEST/$page_name"
cmp -s "$RES/$page_name" "$page" 2>/dev/null || cp "$RES/$page_name" "$page"

[ -n "${LOCAL_OFFICE_DRY_RUN:-}" ] && { echo "$page"; exit 0; }

url="file://$(printf '%s' "$page" | sed 's/ /%20/g')"
for app in "/Applications/Google Chrome.app/Contents/MacOS/Google Chrome" \
           "$HOME/Applications/Google Chrome.app/Contents/MacOS/Google Chrome" \
           "/Applications/Microsoft Edge.app/Contents/MacOS/Microsoft Edge" \
           "/Applications/Brave Browser.app/Contents/MacOS/Brave Browser" \
           "/Applications/Chromium.app/Contents/MacOS/Chromium"; do
  if [ -x "$app" ]; then
    nohup "$app" --app="$url" >/dev/null 2>&1 &
    exit 0
  fi
done
open "$page"   # default browser (Safari): works; saving then always downloads a copy
