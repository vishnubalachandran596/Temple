#!/usr/bin/env bash
# One build script for Windows (Git Bash), Linux and macOS. It detects the OS, installs what is
# missing and builds that OS's files into dist/. It cannot build another OS's files.
# Usage (from the repo root): ./release.sh X.Y.Z
set -euo pipefail
cd "$(dirname "$0")"
VER="${1:-}"
[[ "$VER" =~ ^[0-9]+\.[0-9]+\.[0-9]+$ ]] || { echo "Usage: $0 X.Y.Z" >&2; exit 1; }

build_linux() {
need=()
command -v python3 >/dev/null || need+=(python3)
python3 -c 'import venv, ensurepip' 2>/dev/null || need+=(python3-venv)
command -v dpkg-deb >/dev/null || need+=(dpkg)
python3 -c 'import PIL' 2>/dev/null || need+=(python3-pil)   # app icon

if [ ${#need[@]} -gt 0 ]; then
  echo "Installing: ${need[*]}"
  SUDO=""; [ "$(id -u)" -eq 0 ] || SUDO=sudo
  if command -v apt-get >/dev/null; then
    $SUDO apt-get update && $SUDO apt-get install -y "${need[@]}"
  elif command -v dnf >/dev/null; then
    $SUDO dnf install -y python3 dpkg python3-pillow
  else
    echo "No apt-get or dnf. Install these yourself: ${need[*]}" >&2; exit 1
  fi
fi

export GITHUB_REF_NAME="release/$VER"   # scripts/version.py reads the version from this
packaging/linux/build-deb.sh dist
mv "dist/temple-accounts_${VER}_all.deb" "dist/TempleAccounts-${VER}-linux.deb"
echo "Done: dist/TempleAccounts-${VER}-linux.deb"
}

build_mac() {
if ! xcode-select -p >/dev/null 2>&1; then
  xcode-select --install || true
  echo "Finish the Command Line Tools install window, then run this again." >&2
  exit 1
fi

find_brew() {
  command -v brew || ls /opt/homebrew/bin/brew /usr/local/bin/brew 2>/dev/null | head -1
}
if ! command -v python3.12 >/dev/null; then
  BREW="$(find_brew || true)"
  if [ -z "$BREW" ]; then
    echo "Installing Homebrew (it asks for your password)"
    /bin/bash -c "$(curl -fsSL https://raw.githubusercontent.com/Homebrew/install/HEAD/install.sh)"
    BREW="$(find_brew)"
  fi
  "$BREW" install python@3.12
  PYPREFIX="$("$BREW" --prefix python@3.12)"
  export PATH="$PYPREFIX/libexec/bin:$PATH"
else
  # make `python3` mean 3.12 for build-mac.sh
  SHIM="$(mktemp -d)"; ln -s "$(command -v python3.12)" "$SHIM/python3"; export PATH="$SHIM:$PATH"
fi

export GITHUB_REF_NAME="release/$VER"
bash build-mac.sh
NAME="TempleAccounts-$VER"
rm -rf "dist/$NAME.app"
mv dist/TempleAccounts.app "dist/$NAME.app"
codesign --force --deep --sign - "dist/$NAME.app"
xattr -cr "dist/$NAME.app" || true
ditto -c -k --keepParent "dist/$NAME.app" "dist/$NAME.app.zip"
echo "Done: dist/$NAME.app.zip"
}

build_windows() {
winstall() {
  command -v winget.exe >/dev/null || { echo "winget not found. Install 'App Installer' from the Microsoft Store, then run again." >&2; exit 1; }
  echo "Installing $1"
  MSYS2_ARG_CONV_EXCL='*' winget.exe install --id "$1" -e --source winget \
    --accept-package-agreements --accept-source-agreements
}

LOCAL="$(cygpath -u "$LOCALAPPDATA")"
PF="$(cygpath -u "${PROGRAMFILES:-C:\\Program Files}")"
PF86="$(cygpath -u 'C:\Program Files (x86)')"

# 1. Python 3.12 (the version GitHub Actions uses)
find_python() {
  for d in "$LOCAL/Programs/Python/Python312" "$PF/Python312"; do
    [ -x "$d/python.exe" ] && { echo "$d"; return; }
  done
}
PYDIR="$(find_python)"
[ -n "$PYDIR" ] || { winstall Python.Python.3.12; PYDIR="$(find_python)"; }
[ -n "$PYDIR" ] || { echo "Python 3.12 installed but not found. Open a new Git Bash and run again." >&2; exit 1; }
export PATH="$PYDIR:$PYDIR/Scripts:$PATH"

# 2. Inno Setup (Setup.exe) and 3. Windows SDK (makeappx, for .msix)
find_iscc() { ls "$PF86"/Inno\ Setup\ */ISCC.exe "$PF"/Inno\ Setup\ */ISCC.exe "$LOCAL"/Programs/Inno\ Setup\ */ISCC.exe 2>/dev/null | head -1 || true; }
[ -n "$(find_iscc)" ] || winstall JRSoftware.InnoSetup
ISCC="$(find_iscc)"
[ -n "$ISCC" ] || { echo "Inno Setup installed but ISCC.exe not found." >&2; exit 1; }
ls "$PF86"/Windows\ Kits/10/bin/*/x64/makeappx.exe >/dev/null 2>&1 || winstall Microsoft.WindowsSDK.10.0.22621

export GITHUB_REF_NAME="release/$VER"
rm -rf .venv dist/TempleAccounts
bash build.sh
PY=.venv/Scripts/python
NAME="TempleAccounts-$VER"
rm -rf "dist/$NAME"
mv dist/TempleAccounts "dist/$NAME"
"$PY" -c 'import shutil,sys; n=sys.argv[1]; shutil.make_archive(f"dist/{n}-windows","zip","dist",n)' "$NAME"
"$PY" -m pip install pillow
"$PY" scripts/make_msix.py "dist/$NAME" "dist/TempleAccounts.msix"
MSYS2_ARG_CONV_EXCL='*' "$ISCC" "/DAppVersion=$VER" "/DSourceDir=$(cygpath -w "$PWD/dist/$NAME")" \
  "/DOutName=$NAME-Setup" 'packaging\windows\TempleAccounts.iss'
echo "Done:"; ls -1 dist/"$NAME"-windows.zip dist/"$NAME"-Setup.exe dist/TempleAccounts.msix
}

case "$(uname -s)" in
  Linux)       build_linux ;;
  Darwin)      build_mac ;;
  MINGW*|MSYS*) build_windows ;;
  *) echo "Unsupported OS: $(uname -s)" >&2; exit 1 ;;
esac
