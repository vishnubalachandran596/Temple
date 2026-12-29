"""Transaction tracking (last txn / excel / export markers) and the background Excel + export cache."""
from __future__ import annotations

import json
import time

from test_migration import seeded


def _wait(cond, secs=6):
    end = time.time() + secs
    while time.time() < end:
        if cond():
            return True
        time.sleep(0.05)
    return False


def test_every_commit_bumps_last_txn_and_stores_time(store_env, monkeypatch):
    app = store_env.app
    monkeypatch.setattr(app, "EXCEL_INTERVAL", 3600)
    seeded(store_env, 5, excel=False)
    st = store_env.store(); st.start(background=False)
    t0 = st.txn_id
    st.apply_ops([{"op": "settings", "fields": {"templeName": "A"}}])
    st.apply_ops([{"op": "settings", "fields": {"templeName": "B"}}])
    assert st.txn_id == t0 + 2
    assert st._meta_get(st.conn, "last_txn_id") == t0 + 2 and st._meta_get(st.conn, "last_txn_time")
    try:
        st.apply_ops([{"op": "delete", "kind": "orders", "id": "999999"}, {"op": "bogus"}])
    except Exception:
        pass
    assert st.txn_id == t0 + 2          # a rejected batch is not a transaction


def test_excel_written_in_background_within_interval_and_marked(store_env, monkeypatch):
    app = store_env.app
    monkeypatch.setattr(app, "EXCEL_INTERVAL", 0.3)
    seeded(store_env, 8, excel=False)
    st = store_env.store(); st.start(background=False)
    app.STORE = st
    monkeypatch.setattr(app, "schedule_excel_write", app._real_schedule_excel_write)
    assert st.excel_stale()
    st.apply_ops([{"op": "settings", "fields": {"templeName": "Fresh"}}])
    ok = _wait(lambda: not st.excel_stale())
    assert ok, (app._excel_error, st.txn_id, st.excel_txn_id)
    assert st._meta_get(st.conn, "last_excel_txn_id") == st.txn_id
    # edit again: stale until the next background write
    st.apply_ops([{"op": "settings", "fields": {"templeName": "Fresher"}}])
    assert st.excel_stale()
    assert _wait(lambda: not st.excel_stale())


def test_excel_markers_survive_restart(store_env, monkeypatch):
    app = store_env.app
    monkeypatch.setattr(app, "EXCEL_INTERVAL", 0.2)
    seeded(store_env, 6, excel=False)
    st = store_env.store(); st.start(background=False); app.STORE = st
    monkeypatch.setattr(app, "schedule_excel_write", app._real_schedule_excel_write)
    st.apply_ops([{"op": "settings", "fields": {"templeName": "X"}}])
    assert _wait(lambda: not st.excel_stale())
    st.close(); app.STATE = None
    st2 = store_env.store(); st2.start(background=False); app.STORE = st2
    assert not st2.excel_stale()
