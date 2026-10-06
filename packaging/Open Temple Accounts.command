#!/bin/bash
# Clears macOS download quarantine, then opens the app (no Apple Developer ID required).
set -euo pipefail
DIR="$(cd "$(dirname "$0")" && pwd)"
APP="$DIR/TempleAccounts.app"
if [ ! -d "$APP" ]; then
  osascript -e 'display alert "TempleAccounts.app was not found next to this file."'
  exit 1
fi
xattr -cr "$APP" 2>/dev/null || true
open "$APP"
