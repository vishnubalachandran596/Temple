"""First launch after the update: temple.db is built from operating.xlsx (first) or state.json, verified, installed."""
import json
import sqlite3
import threading
import time

import pytest

from store_helpers import Client, legacy_books, serve, sums, write_legacy_files


def snapshot_of(root):
    return {n: (root / n).read_bytes() for n in ("operating.xlsx", "state.json") if (root / n).exists()}


def seeded(env, n=40, excel=True, json_file=True, excel_state=None):
    app = env.app
    books = legacy_books(app, n)
    write_legacy_files(app, env.root, books, excel=False, json_file=json_file)
    if excel:
        (env.root / "operating.xlsx").write_bytes(
            app.save_xlsx_bytes(app.build_workbook(excel_state or books), app.lang_of(books)))
    return books


def db_state(env):
    st = env.app.STORE
    return env.app.STATE, st


def test_fresh_install_goes_to_setup_and_db_is_created_on_first_create(store_env):
    app = store_env.app
    st = store_env.store()
    st.start(background=False)
    assert app.STATE is None and not st.path.exists() and app.upgrade_status()["upgrading"] is False
    st.replace_all(app.seed_state())
    assert st.path.exists() and app.STATE is not None
    c = sqlite3.connect(st.path)
    assert json.loads(c.execute("select value from settings where key='schema'").fetchone()[0]) == 1


def test_excel_first_with_counts_sums_receipts_identical(store_env):
    app = store_env.app
    books = seeded(store_env, 300)
    st = store_env.store()
    before = snapshot_of(store_env.root)
    st.start(background=False)
    assert sums(app.STATE) == sums(books)
    assert json.loads(sqlite3.connect(st.path).execute("select value from settings where key='migrated_from'").fetchone()[0]) == "excel"
    assert snapshot_of(store_env.root) == {k: v for k, v in before.items() if k != "state.json"}   # state.json is removed after a verified migration (its copy is in backups/pre-sqlite_*)
    pre = list((store_env.root / "backups").glob("pre-sqlite_*"))
    assert len(pre) == 1 and {p.name for p in pre[0].iterdir()} == {"operating.xlsx", "state.json"}
    assert {p.name: p.read_bytes() for p in pre[0].iterdir()} == before
    s = app.STATE
    assert [o["id"] for o in s["orders"]] == [str(i) for i in range(1, 301)]    # sequential ids in sheet order
    assert [p["id"] for p in s["poojas"]] and all(p["id"].isdigit() for p in s["poojas"])
    ids = {p["id"] for p in s["poojas"]}
    assert all(o["poojaId"] in ids for o in s["orders"])
    assert all(o["poojaName"] for o in s["orders"])                      # snapshots filled from the masters
    assert not (store_env.root / "temple.db.migrating").exists()
    assert app.upgrade_status()["upgrading"] is False


def test_excel_wins_over_json_when_both_exist(store_env):
    app = store_env.app
    books = legacy_books(app, 10)
    newer = legacy_books(app, 14)
    write_legacy_files(app, store_env.root, books, excel=False)           # json: 10 orders
    (store_env.root / "operating.xlsx").write_bytes(app.save_xlsx_bytes(app.build_workbook(newer), "en"))  # excel: 14
    store_env.store().start(background=False)
    assert len(app.STATE["orders"]) == 14


def test_json_fallback_when_there_is_no_excel(store_env):
    app = store_env.app
    books = seeded(store_env, 25, excel=False)
    store_env.store().start(background=False)
    assert sums(app.STATE) == sums(books)
    assert json.loads(sqlite3.connect(app.STORE.path).execute("select value from settings where key='migrated_from'").fetchone()[0]) == "json"


def test_json_fallback_when_excel_is_corrupt(store_env):
    app = store_env.app
    books = seeded(store_env, 25, excel=False)
    (store_env.root / "operating.xlsx").write_bytes(b"this is not a workbook")
    before = snapshot_of(store_env.root)
    store_env.store().start(background=False)
    assert sums(app.STATE) == sums(books)
    assert snapshot_of(store_env.root) == {k: v for k, v in before.items() if k != "state.json"}   # state.json is removed after a verified migration (its copy is in backups/pre-sqlite_*)


def test_failure_mid_way_cleans_up_and_falls_back(store_env):
    app = store_env.app
    books = seeded(store_env, 30)
    st = store_env.store()
    seen = []

    def hook(stage):
        seen.append(stage)
        if stage == "mid:orders" and len([s for s in seen if s == "mid:orders"]) == 1:   # only the excel attempt dies
            assert (store_env.root / "temple.db.migrating").exists()                       # partial rows are there
            raise RuntimeError("killed half way")
    st._hook = hook
    before = snapshot_of(store_env.root)
    st.start(background=False)
    assert sums(app.STATE) == sums(books)                                 # the json attempt succeeded
    assert json.loads(sqlite3.connect(st.path).execute("select value from settings where key='migrated_from'").fetchone()[0]) == "json"
    assert not (store_env.root / "temple.db.migrating").exists()
    assert snapshot_of(store_env.root) == {k: v for k, v in before.items() if k != "state.json"}   # state.json is removed after a verified migration (its copy is in backups/pre-sqlite_*)


def test_both_sources_fail_is_fatal_and_leaves_everything_alone(store_env):
    app = store_env.app
    seeded(store_env, 20)
    st = store_env.store()

    def boom(stage):
        if stage == "mid:orders":
            raise RuntimeError("disk full")
    st._hook = boom
    before = snapshot_of(store_env.root)
    st.start(background=False)
    status = app.upgrade_status()
    assert status["upgrading"] is False and status["phase"] == "failed"
    assert "excel" in status["error"] and "json" in status["error"] and "untouched" in status["error"]
    assert app.STATE is None and not st.path.exists()
    assert not (store_env.root / "temple.db.migrating").exists()
    assert snapshot_of(store_env.root) == before
    # next launch retries (and works once the problem is gone)
    st2 = app.Store()
    app.STORE = st2
    st2.start(background=False)
    assert app.STATE is not None and len(app.STATE["orders"]) == 20


def test_verification_catches_a_bad_conversion(store_env, monkeypatch):
    app = store_env.app
    seeded(store_env, 20)
    real = app.Store._insert_row

    def lossy(self, c, kind, row, draft, pos, rid=None):
        if kind == "orders" and rid == 3:
            row = dict(row, amount=row["amount"] + 1)
        return real(self, c, kind, row, draft, pos, rid)
    monkeypatch.setattr(app.Store, "_insert_row", lossy)
    st = store_env.store()
    st.start(background=False)
    assert app.STATE is None and "verification failed" in app.upgrade_status()["error"]
    assert not st.path.exists()


def test_leftover_temp_db_from_a_killed_run_is_discarded(store_env):
    app = store_env.app
    books = seeded(store_env, 15)
    (store_env.root / "temple.db.migrating").write_bytes(b"SQLite format 3\x00 half written garbage")
    store_env.store().start(background=False)
    assert sums(app.STATE) == sums(books) and not (store_env.root / "temple.db.migrating").exists()


def test_empty_and_corrupt_db_files_are_replaced_from_old_files(store_env):
    app = store_env.app
    books = seeded(store_env, 12, excel=False)
    (store_env.root / "temple.db").write_bytes(b"")
    store_env.store().start(background=False)
    assert sums(app.STATE) == sums(books)
    app.STORE.close()
    # corrupt file: moved aside (kept), then migrated again (state.json was removed by the first migration,
    # so put the old file back as a user restoring from backups/pre-sqlite_* would)
    (store_env.root / "state.json").write_text(json.dumps(books, ensure_ascii=False), encoding="utf-8")
    (store_env.root / "temple.db").write_bytes(b"garbage garbage garbage garbage" * 10)
    app.STATE = None
    st = store_env.store()
    st.start(background=False)
    assert sums(app.STATE) == sums(books)
    assert list(store_env.root.glob("temple.db.corrupt_*"))


def test_restart_is_idempotent_and_never_remigrates(store_env):
    app = store_env.app
    books = seeded(store_env, 30)
    st = store_env.store()
    st.start(background=False)
    st.apply_ops([{"op": "settings", "fields": {"templeName": "Changed after upgrade"}}])
    migrated_at = sqlite3.connect(st.path).execute("select value from settings where key='migrated_at'").fetchone()[0]
    st.close()
    app.STATE = None
    st2 = store_env.store()
    st2.start(background=False)
    assert app.STATE["settings"]["templeName"] == "Changed after upgrade"
    assert len(app.STATE["orders"]) == len(books["orders"])
    assert sqlite3.connect(st2.path).execute("select value from settings where key='migrated_at'").fetchone()[0] == migrated_at
    assert len(list((store_env.root / "backups").glob("pre-sqlite_*"))) == 1
    assert st2.migrate_if_needed() is False


def test_migrated_receipts_continue_and_snapshots_independent(store_env):
    app = store_env.app
    books = seeded(store_env, 20)
    st = store_env.store()
    st.start(background=False)
    nxt = books["settings"]["nextReceipt"]
    pid = next(p["id"] for p in app.STATE["poojas"] if p["name"] == "Archana")
    r = st.apply_ops([{"op": "insert", "kind": "orders", "tmp": "t",
                       "row": {"date": "2026-08-01", "poojaId": pid, "paymentMode": "Cash"}}])
    assert r["rows"]["orders"][r["ids"]["t"]]["receiptNo"] == nxt
    st.apply_ops([{"op": "update", "kind": "poojas", "id": pid, "fields": {"price": 500}}])
    assert all(o["amount"] != 500 for o in app.STATE["orders"])


def test_background_migration_reports_progress_and_gates_the_api(store_env):
    app = store_env.app
    books = seeded(store_env, 250)
    app.save_license(store_env.signer.key(app.device_hash()))
    st = store_env.store()
    gate, entered = threading.Event(), threading.Event()

    def hook(stage):
        if stage == "mid:orders":
            entered.set()
            assert gate.wait(20)
    st._hook = hook
    httpd = serve(app)
    try:
        c = Client()
        st.start(background=True)
        assert app.upgrade_status()["upgrading"] is True       # set before start() returns: the page sees it at once
        assert entered.wait(20)
        code, boot = c.get("/api/bootstrap")
        assert code == 200 and boot["upgrading"] is True and boot["state"] is None and boot["setup"] is False
        assert boot["upgrade"]["phase"] in ("writing", "converting")
        code, status = c.get("/api/upgrade-status")
        assert status["upgrading"] is True and status["total"] > 250 and 0 < status["done"] < status["total"]
        assert status["source"] == "excel"
        for method, path in (("GET", "/api/state"), ("POST", "/api/ops"), ("PUT", "/api/state"),
                             ("POST", "/api/apply"), ("GET", "/api/export"), ("POST", "/api/combine")):
            code, body = c.call(method, path, {})
            assert (code, body) == (503, {"upgrading": True}), path
        assert c.post("/api/focus")[0] == 200                     # focus / quit / activate stay available
        gate.set()
        st.thread.join(30)
        status = c.get("/api/upgrade-status")[1]
        assert status["upgrading"] is False and status["phase"] == "done" and status["done"] == status["total"]
        code, boot = c.get("/api/bootstrap")
        assert boot["upgrading"] is False and len(boot["state"]["orders"]) == 250 and boot["setup"] is False
        assert c.get("/api/state")[0] == 200
    finally:
        gate.set()
        httpd.shutdown()
        httpd.server_close()


def test_failed_upgrade_is_shown_by_bootstrap(store_env):
    app = store_env.app
    seeded(store_env, 10)
    app.save_license(store_env.signer.key(app.device_hash()))
    st = store_env.store()
    st._hook = lambda stage: (_ for _ in ()).throw(RuntimeError("nope")) if stage == "before:orders" else None
    httpd = serve(app)
    try:
        st.start(background=True)
        st.thread.join(30)
        boot = Client().get("/api/bootstrap")[1]
        assert boot["upgrading"] is False and boot["state"] is None and boot["setup"] is False
        assert boot["upgrade"]["error"] and boot["upgrade"]["phase"] == "failed"
    finally:
        httpd.shutdown()
        httpd.server_close()


def test_slow_migration_is_logged(store_env, monkeypatch):
    app = store_env.app
    seeded(store_env, 10, excel=False)
    monkeypatch.setattr(app, "SLOW_MS", -1)     # everything counts as slow
    store_env.store().start(background=False)
    assert "slow migration" in (store_env.tmp / "temple.log").read_text()


def test_state_json_removed_only_after_verified_migration_and_kept_in_backup(store_env):
    app = store_env.app
    books = seeded(store_env, 20, excel=False)
    store_env.store().start(background=False)
    assert not (store_env.root / "state.json").exists()
    pre = list((store_env.root / "backups").glob("pre-sqlite_*"))
    assert len(pre) == 1 and (pre[0] / "state.json").exists()
    assert sums(app.STATE) == sums(books)


def test_excel_is_the_only_source_when_both_exist_no_merge(store_env):
    app = store_env.app
    books = seeded(store_env, 12)                       # excel and json both written, same content
    js = json.loads((store_env.root / "state.json").read_text(encoding="utf-8"))
    js["orders"] = js["orders"][:3]                     # json "older": must not matter, nor add rows
    (store_env.root / "state.json").write_text(json.dumps(js), encoding="utf-8")
    store_env.store().start(background=False)
    assert len(app.STATE["orders"]) == len(books["orders"])
