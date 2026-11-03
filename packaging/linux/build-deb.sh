#!/usr/bin/env bash
# Build temple-accounts_<version>_all.deb from the source tree (no PyInstaller: it uses the distro's Python).
# Usage: packaging/linux/build-deb.sh [output dir]   Needs dpkg-deb; Pillow only for the icon (optional).
set -euo pipefail
cd "$(dirname "$0")/../.."
python3 scripts/version.py stamp >/dev/null
VER="$(python3 scripts/version.py)"
OUT="${1:-dist}"
ROOT="$(mktemp -d)"
PKG="$ROOT/temple-accounts"
mkdir -p "$PKG/DEBIAN" "$PKG/usr/lib/temple-accounts" "$PKG/usr/bin" "$PKG/usr/share/applications" \
         "$PKG/usr/share/icons/hicolor/256x256/apps" "$OUT"

cp app.py app_version.py "$PKG/usr/lib/temple-accounts/"
cp -r web config "$PKG/usr/lib/temple-accounts/"
# Bundle a modern pywebview (pure Python) so old distros with an ancient python3-webview still work.
# It only needs the system GTK3 + WebKit2GTK libraries (python3-gi), which every supported distro has.
python3 -m venv "$ROOT/venv"
"$ROOT/venv/bin/pip" install --quiet --no-compile --target "$PKG/usr/lib/temple-accounts/vendor" "pywebview>=5.3,<7"
find "$PKG" -name __pycache__ -prune -exec rm -rf {} +

cat > "$PKG/usr/bin/temple-accounts" <<'SH'
#!/bin/sh
# Data lives in ~/Documents/Temple Accounts (the install folder is read-only).
exec python3 /usr/lib/temple-accounts/app.py "$@"
SH
chmod 755 "$PKG/usr/bin/temple-accounts"

cat > "$PKG/usr/share/applications/temple-accounts.desktop" <<'EOF2'
[Desktop Entry]
Type=Application
Name=Temple Accounts
Comment=Temple accounts: poojas, expenses, day book and pivots
Exec=temple-accounts
Icon=temple-accounts
Terminal=false
Categories=Office;Finance;
EOF2

python3 - "$PKG/usr/share/icons/hicolor/256x256/apps/temple-accounts.png" <<'PY' || true
import sys
from PIL import Image, ImageDraw
s = 256
im = Image.new("RGBA", (s, s), (138, 75, 18, 255))
d = ImageDraw.Draw(im)
d.ellipse([s*.18, s*.5, s*.82, s*.84], fill=(255, 196, 77, 255))
d.polygon([(s*.5, s*.14), (s*.62, s*.42), (s*.38, s*.42)], fill=(255, 240, 200, 255))
im.save(sys.argv[1])
PY

cat > "$PKG/DEBIAN/control" <<EOF2
Package: temple-accounts
Version: $VER
Section: misc
Priority: optional
Architecture: all
Depends: python3 (>= 3.9), python3-openpyxl, python3-cryptography, python3-gi, gir1.2-gtk-3.0, gir1.2-webkit2-4.1 | gir1.2-webkit2-4.0
Maintainer: Vishnu Balachandran <vishnubalachandran596@gmail.com>
Description: Temple accounts: poojas, expenses, day book and pivots
 Offline accounts app for temples. Opens in its own window;
 closing the window quits the app. Needs a licence key from
 vishnubalachandran.com. Data is stored in ~/Documents/Temple Accounts.
EOF2

dpkg-deb --root-owner-group --build "$PKG" "$OUT/temple-accounts_${VER}_all.deb" >/dev/null
echo "Built $OUT/temple-accounts_${VER}_all.deb"
