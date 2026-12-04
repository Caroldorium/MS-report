#!/bin/bash
# Rebuild "MS Report.app" and "MS Report for Mac.zip" from the files in Script/.
# Run after changing make_ms_report.py, building_blocks.csv or anything in app_source/:
#   bash app_source/build_app.sh     (from the Script folder)
set -euo pipefail
SRC="$(cd "$(dirname "$0")" && pwd)"
OUT="$(dirname "$SRC")"
APP="$OUT/MS Report.app"
rm -rf "$APP"
osacompile -o "$APP" "$SRC/main.applescript"
R="$APP/Contents/Resources"
cp "$SRC/msreport.sh" "$SRC/MS Report manual.html" "$SRC/MS Report.icns" \
   "$OUT/make_ms_report.py" "$OUT/dashboard.py" "$OUT/dashboard.html" "$OUT/building_blocks.csv" "$R/"
ICON="$(/usr/libexec/PlistBuddy -c "Print :CFBundleIconFile" "$APP/Contents/Info.plist")"   # applet, or droplet once the script has "on open"
rm -f "$R/applet.icns" "$R/droplet.icns"
cp "$SRC/MS Report.icns" "$R/$ICON.icns"            # the app's own icon instead of the script icon
rm -f "$R/Assets.car"                                # its icon would win over applet.icns
/usr/libexec/PlistBuddy -c "Delete :CFBundleIconName" "$APP/Contents/Info.plist" 2>/dev/null || true
# file types for Finder's "Open With" (.sld, .raw, .mzML, folders) instead of the script's "any file"
/usr/libexec/PlistBuddy -c "Delete :CFBundleDocumentTypes" "$APP/Contents/Info.plist" 2>/dev/null || true
/usr/libexec/PlistBuddy -c "Delete :CFBundleIdentifier" "$APP/Contents/Info.plist" 2>/dev/null || true
/usr/libexec/PlistBuddy -c "Merge '$SRC/document_types.plist'" "$APP/Contents/Info.plist"
chmod +x "$R/msreport.sh"
codesign --force --deep -s - "$APP"
rm -f "$OUT/MS Report for Mac.zip"
STAGE="$(mktemp -d)"
ditto "$APP" "$STAGE/MS Report for Mac/MS Report.app"
xattr -dr com.apple.FinderInfo "$STAGE/MS Report for Mac/MS Report.app" 2>/dev/null || true   # a synced folder adds it; it fails the strict signature check
cp "$SRC/MS Report manual.html" "$STAGE/MS Report for Mac/"
(cd "$STAGE" && ditto -c -k --keepParent "MS Report for Mac" "$OUT/MS Report for Mac.zip")
rm -rf "$STAGE"
/System/Library/Frameworks/CoreServices.framework/Frameworks/LaunchServices.framework/Support/lsregister -f "$APP" 2>/dev/null || true   # tell Finder about the file types now
echo "Built: $APP"
echo "       $OUT/MS Report for Mac.zip"
