#!/bin/bash
# Opens one Local Office app:   open-office.sh docs|sheets|slides
# (the .deb also links it as local-docs, local-sheets and local-slides, which pick the app by name).
# The page is copied to one fixed place and opened from there every time, so the browser keeps
# unsaved work and settings between launches. Nothing is uploaded.
set -euo pipefail

RES="$(cd "$(dirname "$(readlink -f "$0")")" && pwd)"
key="${1:-}"
case "$(basename "$0")" in local-docs) key=docs ;; local-sheets) key=sheets ;; local-slides) key=slides ;; esac
case "$key" in
  docs) page_name="Local-Docs.html" ;;
  sheets) page_name="Local-Sheets.html" ;;
  slides) page_name="Local-Slides.html" ;;
  *) echo "Use: open-office.sh docs|sheets|slides" >&2; exit 2 ;;
esac

# Pick a browser. Chromium-based browsers open it as an app window and can save back into the same file.
browser=""
for b in google-chrome google-chrome-stable chromium chromium-browser microsoft-edge microsoft-edge-stable brave-browser vivaldi; do
  if command -v "$b" >/dev/null 2>&1; then browser="$(command -v "$b")"; break; fi
done
flatpak_id=""
if [ -z "$browser" ] && command -v flatpak >/dev/null 2>&1; then
  for id in com.google.Chrome org.chromium.Chromium com.microsoft.Edge com.brave.Browser; do
    if flatpak info "$id" >/dev/null 2>&1; then flatpak_id="$id"; break; fi
  done
fi

# Snap and Flatpak browsers cannot see hidden folders, so use a folder they can read.
DEST="${XDG_DATA_HOME:-$HOME/.local/share}/local-office"
case "$(readlink -f "$browser" 2>/dev/null || true)" in
  /snap/*) DEST="$HOME/snap/$(basename "$(readlink -f "$browser")")/common/LocalOffice" ;;
esac
[ -n "$flatpak_id" ] && DEST="$HOME/.var/app/$flatpak_id/data/LocalOffice"
mkdir -p "$DEST"
page="$DEST/$page_name"
cmp -s "$RES/$page_name" "$page" 2>/dev/null || cp "$RES/$page_name" "$page"

[ -n "${LOCAL_OFFICE_DRY_RUN:-}" ] && { echo "$page"; exit 0; }

url="file://$(printf '%s' "$page" | sed 's/ /%20/g')"
if [ -n "$browser" ]; then
  nohup "$browser" --app="$url" >/dev/null 2>&1 &
elif [ -n "$flatpak_id" ]; then
  nohup flatpak run "$flatpak_id" --app="$url" >/dev/null 2>&1 &
else
  xdg-open "$page" >/dev/null 2>&1 &   # default browser (Firefox): works; saving then always downloads a copy
fi
