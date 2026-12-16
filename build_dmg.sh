#!/bin/bash
# Membuat file DMG installer: Toolkit Dokumen Offline.app + pintasan ke Applications.
set -e
cd "$(dirname "$0")"
NAMA="Toolkit Dokumen Offline"
DIST="dist"
STAGE="$DIST/stage"
APP="$STAGE/$NAMA.app"
rm -rf "$DIST"
mkdir -p "$APP/Contents/MacOS" "$APP/Contents/Resources/app"

# Kode aplikasi (tanpa venv, tanpa cache)
cp app.py converters.py md_converter.py requirements.txt "$APP/Contents/Resources/app/"
cp -R static "$APP/Contents/Resources/app/static"

cat > "$APP/Contents/Info.plist" <<'PLIST'
<?xml version="1.0" encoding="UTF-8"?>
<!DOCTYPE plist PUBLIC "-//Apple//DTD PLIST 1.0//EN" "http://www.apple.com/DTDs/PropertyList-1.0.dtd">
<plist version="1.0">
<dict>
  <key>CFBundleName</key><string>Toolkit Dokumen Offline</string>
  <key>CFBundleDisplayName</key><string>Toolkit Dokumen Offline</string>
  <key>CFBundleIdentifier</key><string>id.skaliska.toolkit-dokumen</string>
  <key>CFBundleVersion</key><string>1.1</string>
  <key>CFBundleShortVersionString</key><string>1.1</string>
  <key>CFBundlePackageType</key><string>APPL</string>
  <key>CFBundleExecutable</key><string>toolkit</string>
  <key>LSMinimumSystemVersion</key><string>12.0</string>
  <key>NSHighResolutionCapable</key><true/>
</dict>
</plist>
PLIST

cp launcher.sh "$APP/Contents/MacOS/toolkit"
chmod +x "$APP/Contents/MacOS/toolkit"
ln -s /Applications "$STAGE/Applications"
cp README-INSTALL.txt "$STAGE/BACA DULU.txt"

hdiutil create -volname "$NAMA" -srcfolder "$STAGE" -ov -format UDZO "$DIST/$NAMA.dmg" >/dev/null
echo "DMG dibuat: $(pwd)/$DIST/$NAMA.dmg"
