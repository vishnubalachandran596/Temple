"""Excel writes are debounced, serialised and never mistaken for an outside edit."""
import time

import licence_helpers  # noqa: F401  (points the app at a temp data dir)
import app


def test_saves_coalesce_and_reload_is_guarded():
    app.STATE = app.seed_state()
    for _ in range(20):
        app.save_state()
    assert app._excel_busy is True
    assert app.maybe_reload_excel() is False  # our own write is pending
    deadline = time.time() + 10
    while app._excel_busy and time.time() < deadline:
        time.sleep(0.1)
    time.sleep(0.5)
    assert app.operating_path().exists()
    assert app._excel_error == ""
    assert app.maybe_reload_excel() is False  # our own file is not an outside edit
