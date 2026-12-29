#!/usr/bin/env bash
# Build TempleAccounts.app — run on macOS from the repo root.
set -euo pipefail
cd "$(dirname "$0")"

if command -v python3 >/dev/null 2>&1; then
  PY=python3
elif command -v python >/dev/null 2>&1; then
  PY=python
else
  echo "Python is not installed." >&2
  exit 1
fi

if [ ! -d .venv ]; then
  "$PY" -m venv .venv
fi
# shellcheck disable=SC1091
source .venv/bin/activate
pip install -r requirements.txt

# onedir .app is reliable on macOS; onefile+windowed often exits immediately.
python scripts/version.py stamp   # version comes from the release/X.Y.Z branch name
pyinstaller --noconfirm --clean TempleAccounts.spec

APP="dist/TempleAccounts.app"
if [ ! -d "$APP" ]; then
  echo "PyInstaller did not produce TempleAccounts.app" >&2
  ls -la dist || true
  exit 1
fi

# Windowless server apps get quit by macOS unless these are false.
PLIST="$APP/Contents/Info.plist"
VER="$(python scripts/version.py)"
/usr/libexec/PlistBuddy -c "Delete :NSSupportsAutomaticTermination" "$PLIST" 2>/dev/null || true
/usr/libexec/PlistBuddy -c "Add :NSSupportsAutomaticTermination bool false" "$PLIST"
/usr/libexec/PlistBuddy -c "Delete :NSSupportsSuddenTermination" "$PLIST" 2>/dev/null || true
/usr/libexec/PlistBuddy -c "Add :NSSupportsSuddenTermination bool false" "$PLIST"
/usr/libexec/PlistBuddy -c "Delete :CFBundleShortVersionString" "$PLIST" 2>/dev/null || true
/usr/libexec/PlistBuddy -c "Add :CFBundleShortVersionString string $VER" "$PLIST"
/usr/libexec/PlistBuddy -c "Delete :CFBundleVersion" "$PLIST" 2>/dev/null || true
/usr/libexec/PlistBuddy -c "Add :CFBundleVersion string $VER" "$PLIST"

# Ad-hoc sign (no Apple Developer ID).
codesign --force --deep --sign - "$APP"
xattr -cr "$APP" || true

echo "Built $APP"
echo "Double-click TempleAccounts.app. First time: right-click → Open if macOS blocks it."
