#!/bin/bash
# Builds "Local Docs.app", "Local Sheets.app" and "Local Slides.app" on this Mac and installs them to
# ~/Applications (Spotlight and Launchpad find them).
# Run in Terminal from the downloaded folder, after `python3 build.py`:   bash mac/install-mac.sh
set -euo pipefail

HERE="$(cd "$(dirname "$0")" && pwd)"
ROOT="$HERE/.."
# LOCAL_OFFICE_APP_DIR builds the apps somewhere else (used to make the download on GitHub).
APPDIR="${LOCAL_OFFICE_APP_DIR:-$HOME/Applications}"
mkdir -p "$APPDIR"

make_app() {   # key, name, page, bundle id
  local key="$1" name="$2" page="$3" id="$4"
  local APP="$APPDIR/$name.app" SCRIPT
  rm -rf "$APP"
  SCRIPT="$(mktemp -d)/main.applescript"
  cat > "$SCRIPT" <<OSA
-- $name.app: double-click opens $name in a browser app window.
on run
	set helper to (POSIX path of (path to me)) & "Contents/Resources/open-office.sh"
	do shell script "/bin/bash " & quoted form of helper & " $key > /dev/null 2>&1 &"
end run
OSA
  osacompile -o "$APP" "$SCRIPT"
  local RES="$APP/Contents/Resources"
  cp "$ROOT/dist/$page" "$HERE/open-office.sh" "$RES/"
  chmod +x "$RES/open-office.sh"

  local ICONSET; ICONSET="$(mktemp -d)/applet.iconset"
  mkdir -p "$ICONSET"
  for s in 16 32 128 256; do
    sips -z $s $s "$HERE/$key.png" --out "$ICONSET/icon_${s}x${s}.png" >/dev/null
    sips -z $((s * 2)) $((s * 2)) "$HERE/$key.png" --out "$ICONSET/icon_${s}x${s}@2x.png" >/dev/null
  done
  iconutil -c icns "$ICONSET" -o "$RES/applet.icns"

  local PL="$APP/Contents/Info.plist" PB=/usr/libexec/PlistBuddy
  $PB -c "Delete :CFBundleIdentifier" "$PL" 2>/dev/null || true
  $PB -c "Add :CFBundleIdentifier string $id" "$PL"
  $PB -c "Set :CFBundleName $name" "$PL" 2>/dev/null || $PB -c "Add :CFBundleName string $name" "$PL"

  # Editing Info.plist breaks the applet's signature; re-sign it locally (required on Apple Silicon).
  codesign --force --deep --sign - "$APP" 2>/dev/null
  xattr -cr "$APP" 2>/dev/null || true
  if [ -z "${LOCAL_OFFICE_APP_DIR:-}" ]; then
    /System/Library/Frameworks/CoreServices.framework/Frameworks/LaunchServices.framework/Support/lsregister -f "$APP"
    touch "$APP"
  fi
  echo "Built: $APP"
}

make_app docs "Local Docs" Local-Docs.html local.office.docs
make_app sheets "Local Sheets" Local-Sheets.html local.office.sheets
make_app slides "Local Slides" Local-Slides.html local.office.slides

[ -n "${LOCAL_OFFICE_APP_DIR:-}" ] && exit 0
echo
echo "Installed Local Docs, Local Sheets and Local Slides in $APPDIR."
echo "Open them from Spotlight (Cmd+Space, type Local Docs) or Launchpad."
echo "Google Chrome or Microsoft Edge is recommended: they can save straight back into the file you opened."
