#!/usr/bin/env bash
# Build TempleAccounts.exe — run on Windows (Git Bash) from the repo root.
set -euo pipefail
cd "$(dirname "$0")"

if command -v python >/dev/null 2>&1; then
  PY=python
elif command -v python3 >/dev/null 2>&1; then
  PY=python3
else
  echo "Python is not installed." >&2
  exit 1
fi

if [ ! -d .venv ]; then
  "$PY" -m venv .venv
fi

if [ -f .venv/Scripts/activate ]; then
  # Git Bash on Windows
  source .venv/Scripts/activate
  ADD_DATA="web;web"
  ADD_CONFIG="config;config"
else
  source .venv/bin/activate
  ADD_DATA="web:web"
  ADD_CONFIG="config:config"
fi

pip install -r requirements.txt
python scripts/version.py stamp   # version comes from the release/X.Y.Z branch name
python scripts/make_version_info.py version_info.txt
# onedir (not onefile): onefile unpacks itself to a temp folder at every start, which antivirus engines flag.
pyinstaller --noconfirm --clean --onedir --noconsole --name TempleAccounts \
  --version-file version_info.txt \
  --hidden-import openpyxl.cell._writer \
  --add-data "$ADD_DATA" --add-data "$ADD_CONFIG" app.py
echo "Built dist/TempleAccounts/ (TempleAccounts.exe plus its _internal folder)."
echo "Keep the whole folder together; double-click TempleAccounts.exe inside it. data/ is created beside the exe."
