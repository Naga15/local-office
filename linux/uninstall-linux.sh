#!/bin/bash
# Removes what install-linux.sh added. Your documents, spreadsheets and presentations are not touched.
set -euo pipefail
DATA="${XDG_DATA_HOME:-$HOME/.local/share}"
for f in open-office.sh Local-Docs.html Local-Sheets.html Local-Slides.html; do rm -f "$DATA/local-office-app/$f"; done
rmdir "$DATA/local-office-app" 2>/dev/null || true
for k in docs sheets slides; do
  rm -f "$DATA/applications/local-$k.desktop" "$DATA/icons/hicolor/256x256/apps/local-$k.png"
done
command -v update-desktop-database >/dev/null 2>&1 && update-desktop-database "$DATA/applications" >/dev/null 2>&1 || true
echo "Local Office removed. Your files were not touched."
