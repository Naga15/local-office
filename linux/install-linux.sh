#!/bin/bash
# Installs Local Docs, Local Sheets and Local Slides for this user: entries in the applications menu.
# Nothing needs root. Run from the unpacked folder:   bash linux/install-linux.sh
set -euo pipefail

HERE="$(cd "$(dirname "$0")" && pwd)"
DATA="${XDG_DATA_HOME:-$HOME/.local/share}"
DEST="$DATA/local-office-app"
APPS="$DATA/applications"

mkdir -p "$DEST" "$APPS" "$DATA/icons/hicolor/256x256/apps"
cp "$HERE/../Local-Docs.html" "$HERE/../Local-Sheets.html" "$HERE/../Local-Slides.html" "$HERE/open-office.sh" "$DEST/"
chmod +x "$DEST/open-office.sh"

entry() {   # key, name, generic name, comment
  cp "$HERE/../icons/$1.png" "$DATA/icons/hicolor/256x256/apps/local-$1.png"
  cat > "$APPS/local-$1.desktop" <<EOF
[Desktop Entry]
Type=Application
Name=$2
GenericName=$3
Comment=$4
Exec="$DEST/open-office.sh" $1
Icon=local-$1
Terminal=false
Categories=Office;
StartupNotify=false
EOF
}
entry docs "Local Docs" "Word Processor" "Write documents and open and save Word files, on this computer only"
entry sheets "Local Sheets" "Spreadsheet" "Spreadsheets that open and save Excel and CSV files, on this computer only"
entry slides "Local Slides" "Presentation" "Make and present slides; opens and saves PowerPoint files, on this computer only"

command -v update-desktop-database >/dev/null 2>&1 && update-desktop-database "$APPS" >/dev/null 2>&1 || true
command -v gtk-update-icon-cache >/dev/null 2>&1 && gtk-update-icon-cache -q -t "$DATA/icons/hicolor" >/dev/null 2>&1 || true

echo
echo "Installed Local Docs, Local Sheets and Local Slides for $(whoami). Open them from your applications menu."
echo "Google Chrome, Chromium, Edge or Brave is recommended: they can save straight back into the file you opened."
echo "To remove them:  bash linux/uninstall-linux.sh   (your files are not touched)"
