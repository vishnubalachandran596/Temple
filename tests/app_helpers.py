"""Shared helper: import app.py with a throwaway data folder."""
from __future__ import annotations

import os
import sys
import tempfile
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))


def load_app():
    tmp = Path(tempfile.mkdtemp(prefix="temple-test-"))
    os.environ["TEMPLE_DATA_DIR"] = str(tmp / "data")
    import app
    app._data_root = None
    return app, tmp
