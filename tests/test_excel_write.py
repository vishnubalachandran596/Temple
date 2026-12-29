"""Excel is a one-way reference copy: writes are debounced, serialised and never read back."""
import time

from app_helpers import load_app

load_app()  # points the app at a temp data dir
import app


def test_saves_coalesce_into_one_debounced_write(monkeypatch):
    monkeypatch.setattr(app, "EXCEL_INTERVAL", 0.3)
    app.STATE = app.seed_state()
    for _ in range(20):
        app.save_state()
    assert app._excel_busy is True
    assert not hasattr(app, "maybe_reload_excel")  # 1.2.0: no live Excel read-back
    deadline = time.time() + 10
    while app._excel_busy and time.time() < deadline:
        time.sleep(0.1)
    time.sleep(0.5)
    assert app.operating_path().exists()
    assert app._excel_error == ""
