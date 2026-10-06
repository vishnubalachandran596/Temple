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
pyinstaller --noconfirm --clean --onedir --windowed --name TempleAccounts \
  --osx-bundle-identifier com.chittalloor.templeaccounts \
  --hidden-import openpyxl.cell._writer \
  --add-data "web:web" app.py

APP="dist/TempleAccounts.app"
if [ ! -d "$APP" ]; then
  echo "PyInstaller did not produce TempleAccounts.app" >&2
  ls -la dist || true
  exit 1
fi

# Ad-hoc sign (no Apple Developer ID). Trusted Developer ID + notarization
# needs a paid Apple account; until then this plus the Open helper is the path.
codesign --force --deep --sign - "$APP"
xattr -cr "$APP" || true

STAGE="dist/TempleAccounts-mac"
rm -rf "$STAGE"
mkdir -p "$STAGE"
cp -R "$APP" "$STAGE/"
cp "packaging/Open Temple Accounts.command" "$STAGE/"
chmod +x "$STAGE/Open Temple Accounts.command"

ditto -c -k --keepParent "$STAGE" dist/TempleAccounts-macos.zip
echo "Built $APP and dist/TempleAccounts-macos.zip"
echo "After unzip: double-click 'Open Temple Accounts.command' (or right-click the .app → Open)."
