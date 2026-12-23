#!/bin/bash
# Builds dist/local-office_<version>_all.deb for Debian, Ubuntu, Mint and other dpkg-based systems.
# Run on Linux after `python3 build.py`:   bash linux/build-deb.sh [version]
set -euo pipefail
HERE="$(cd "$(dirname "$0")" && pwd)"; ROOT="$HERE/.."
VER="${1:-1.0.0}"
STAGE="$(mktemp -d)/local-office_${VER}_all"
SHARE="$STAGE/usr/share"
mkdir -p "$STAGE/DEBIAN" "$STAGE/usr/bin" "$SHARE/local-office" "$SHARE/applications" "$SHARE/icons/hicolor/256x256/apps" "$SHARE/doc/local-office"

install -m 644 "$ROOT/dist/Local-Docs.html" "$ROOT/dist/Local-Sheets.html" "$ROOT/dist/Local-Slides.html" "$SHARE/local-office/"
install -m 755 "$HERE/open-office.sh" "$SHARE/local-office/open-office.sh"
install -m 644 "$ROOT/LICENSE" "$SHARE/doc/local-office/copyright"

desktop() {   # key, name, generic name, comment, keywords
  ln -s ../share/local-office/open-office.sh "$STAGE/usr/bin/local-$1"
  install -m 644 "$ROOT/mac/$1.png" "$SHARE/icons/hicolor/256x256/apps/local-$1.png"
  cat > "$SHARE/applications/local-$1.desktop" <<DESK
[Desktop Entry]
Type=Application
Name=$2
GenericName=$3
Comment=$4
Exec=/usr/bin/local-$1
Icon=local-$1
Terminal=false
Categories=Office;
Keywords=$5
StartupNotify=false
DESK
}
desktop docs "Local Docs" "Word Processor" "Write documents and open and save Word files, on this computer only" "word;docx;document;writer;"
desktop sheets "Local Sheets" "Spreadsheet" "Spreadsheets that open and save Excel and CSV files, on this computer only" "excel;xlsx;csv;spreadsheet;calc;"
desktop slides "Local Slides" "Presentation" "Make and present slides; opens and saves PowerPoint files, on this computer only" "powerpoint;pptx;slides;presentation;"

cat > "$STAGE/DEBIAN/control" <<CTRL
Package: local-office
Version: $VER
Section: editors
Priority: optional
Architecture: all
Maintainer: Naga15 <15844219+Naga15@users.noreply.github.com>
Homepage: https://github.com/Naga15/local-office
Recommends: chromium | chromium-browser | google-chrome-stable | microsoft-edge-stable | firefox
Description: Documents, spreadsheets and slides that never leave your computer
 Local Docs opens and saves Word files, Local Sheets opens and saves Excel
 and CSV files, and Local Slides makes and presents slides and opens and
 saves PowerPoint files. They run entirely on this computer inside a browser
 window, and the pages themselves block every internet connection.
CTRL
mkdir -p "$ROOT/dist"
dpkg-deb --build --root-owner-group "$STAGE" "$ROOT/dist/local-office_${VER}_all.deb" >/dev/null
echo "$ROOT/dist/local-office_${VER}_all.deb"
