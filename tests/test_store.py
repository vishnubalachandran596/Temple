"""SQLite store: CRUD and ops atomicity, drafts and receipts, ordering, apply, backups, HTTP wiring, one-way Excel."""
import json
import os
import sqlite3
import time

import pytest

from store_helpers import Client, legacy_books, serve, sums, write_legacy_files


def opened(env, orders=12):
    app = env.app
    st = env.store()
    st.replace_all(legacy_books(app, orders))
    return app, st


def pooja_id(app, name):
    return next(p["id"] for p in app.STATE["poojas"] if p["name"] == name)


def full_order(app, **kw):
    row = {"date": "2026-07-01", "poojaId": pooja_id(app, "Archana"), "paymentMode": "Cash", "name": "Ravi"}
    row.update(kw)
    return row


# ---- replace_all -------------------------------------------------------------

def test_replace_all_roundtrip_and_id_remap(store_env):
    app = store_env.app
    src = legacy_books(app, 20)
    want = sums(src)
    st = store_env.store()
    idmap = st.replace_all(src)
    got = app.STATE
    assert sums(got) == want
    assert all(r["id"].isdigit() for k in ("poojas", "orders", "donations", "expenses") for r in got[k])
    assert "a1b2c3d4e5f6" in idmap["poojas"]
    pooja_ids = {p["id"] for p in got["poojas"]}
    assert all(o["poojaId"] in pooja_ids for o in got["orders"])
    assert [o["date"] for o in got["orders"]] == [o["date"] for o in src["orders"]]  # sheet order kept
    # the DB itself holds the same numbers
    c = sqlite3.connect(st.path)
    assert c.execute("select count(*) from orders").fetchone()[0] == 20
    assert c.execute("pragma user_version").fetchone()[0] == 1
    assert c.execute("pragma journal_mode").fetchone()[0] == "wal"


def test_replace_all_keeps_small_numeric_ids_and_drafts(store_env):
    app = store_env.app
    st = store_env.store()
    state = app.seed_state()
    state["poojas"] = [{"id": "7", "name": "Archana", "price": 30, "frequency": "day"}]
    state["orders"] = [
        {"id": "5", "date": "2026-07-01", "poojaId": "7", "paymentMode": "Cash", "amount": 30, "receiptNo": 4},
        {"id": "t9", "date": "2026-07-02", "poojaId": "", "paymentMode": "Cash", "draft": True},
    ]
    state["settings"]["nextReceipt"] = 5
    state = app.normalize_state(state)
    st.replace_all(state)
    assert [o["id"] for o in app.STATE["orders"]] == ["5"]
    assert list(app.DRAFTS["orders"]) != [] and len(app.DRAFTS["orders"]) == 1
    page = st.page_state()
    assert [o.get("draft") for o in page["orders"]] == [None, True]
    assert app.STATE["settings"]["nextReceipt"] == 5


def test_replace_all_failure_rolls_back(store_env):
    app, st = opened(store_env)
    before = sums(app.STATE)
    st._hook = lambda stage: (_ for _ in ()).throw(RuntimeError("boom")) if stage == "mid:orders" else None
    with pytest.raises(RuntimeError):
        st.replace_all(legacy_books(app, 40))
    st._hook = None
    assert sums(app.STATE) == before
    st.load_state()
    assert sums(app.STATE) == before


# ---- ops ----------------------------------------------------------------------

def test_ops_insert_masters_and_rows_with_tmp_ids(store_env):
    app, st = opened(store_env, 0)
    r = st.apply_ops([
        {"op": "insert", "kind": "poojas", "tmp": "t1", "row": {"name": "Pushpanjali", "price": 15, "frequency": "day"}},
        {"op": "insert", "kind": "orders", "tmp": "t2", "after": None,
         "row": {"date": "2026-07-01", "poojaId": "t1", "paymentMode": "Cash", "amount": 15}},
    ])
    assert r["ok"] and set(r["ids"]) == {"t1", "t2"}
    pid, oid = r["ids"]["t1"], r["ids"]["t2"]
    assert pid.isdigit() and oid.isdigit()
    # a tmp id used as a reference inside the same batch is resolved to the real id
    assert "Pushpanjali" in [m["name"] for m in r["masters"]["poojas"]]
    assert r["rows"]["orders"][oid]["poojaId"] == pid and r["rows"]["orders"][oid]["poojaName"] == "Pushpanjali"
    assert r["settings"]["nextReceipt"] >= 1
    row = r["rows"]["orders"][oid]
    assert row["draft"] is False or row["draft"] is True  # shape check
    assert "clashes" in r and "meta" in r


def test_ops_row_gets_snapshot_and_amount_from_master(store_env):
    app, st = opened(store_env, 0)
    pid = pooja_id(app, "Archana")
    r = st.apply_ops([{"op": "insert", "kind": "orders", "tmp": "t1",
                       "row": {"date": "2026-07-01", "poojaId": pid, "paymentMode": "Cash"}}])
    row = r["rows"]["orders"][r["ids"]["t1"]]
    assert row["poojaName"] == "Archana" and row["frequency"] == "day"
    assert row["amount"] == 30 and row["amountOverridden"] is False
    assert row["draft"] is False and row["receiptNo"] == app.STATE["settings"]["nextReceipt"] - 1


def test_amount_overridden_and_repick(store_env):
    app, st = opened(store_env, 0)
    pid = pooja_id(app, "Archana")
    oid = st.apply_ops([{"op": "insert", "kind": "orders", "tmp": "t",
                         "row": {"date": "2026-07-01", "poojaId": pid, "paymentMode": "Cash"}}])["ids"]["t"]
    r = st.apply_ops([{"op": "update", "kind": "orders", "id": oid, "fields": {"amount": 45}}])
    assert r["rows"]["orders"][oid]["amountOverridden"] is True
    r = st.apply_ops([{"op": "update", "kind": "orders", "id": oid, "fields": {"amount": 30}}])
    assert r["rows"]["orders"][oid]["amountOverridden"] is False
    st.apply_ops([{"op": "update", "kind": "orders", "id": oid, "fields": {"amount": 45}}])
    other = pooja_id(app, "Monthly Pooja")
    r = st.apply_ops([{"op": "update", "kind": "orders", "id": oid, "fields": {"poojaId": other}}])
    row = r["rows"]["orders"][oid]
    assert row["amount"] == 120 and row["amountOverridden"] is False and row["poojaName"] == "Monthly Pooja"


def test_snapshot_independence_master_edit_does_not_touch_rows(store_env):
    app, st = opened(store_env, 6)
    first = app.STATE["orders"][0]
    pid = first["poojaId"]
    before = dict(first)
    st.apply_ops([{"op": "update", "kind": "poojas", "id": pid, "fields": {"name": "Renamed", "price": 999}}])
    after = next(o for o in app.STATE["orders"] if o["id"] == first["id"])
    assert after["poojaName"] == before["poojaName"] and after["amount"] == before["amount"]
    assert next(p for p in app.STATE["poojas"] if p["id"] == pid)["name"] == "Renamed"


def test_drafts_never_burn_receipts(store_env):
    app, st = opened(store_env, 0)
    start = app.STATE["settings"]["nextReceipt"]
    r = st.apply_ops([{"op": "insert", "kind": "orders", "tmp": "a", "row": {"date": "2026-07-01"}},
                      {"op": "insert", "kind": "orders", "tmp": "b", "row": {"date": "2026-07-01"}},
                      {"op": "insert", "kind": "donations", "tmp": "c", "row": {"date": "2026-07-01"}}])
    a, b, c = (r["ids"][k] for k in "abc")
    assert all(r["rows"][k][i]["draft"] and r["rows"][k][i]["receiptNo"] == 0
               for k, i in (("orders", a), ("orders", b), ("donations", c)))
    assert app.STATE["orders"] == [] and set(app.DRAFTS["orders"]) == {a, b}
    assert app.STATE["settings"]["nextReceipt"] == start
    page = st.page_state()
    assert [o["draft"] for o in page["orders"]] == [True, True]
    # completing b first gives it the first number; a stays a draft
    pid = pooja_id(app, "Archana")
    r = st.apply_ops([{"op": "update", "kind": "orders", "id": b, "fields": {"poojaId": pid, "paymentMode": "Cash"}}])
    assert r["rows"]["orders"][b]["receiptNo"] == start and r["rows"]["orders"][b]["draft"] is False
    assert r["settings"]["nextReceipt"] == start + 1
    # a donation completes with date + type + payment mode, shares the series
    r = st.apply_ops([{"op": "update", "kind": "donations", "id": c, "fields": {"paymentMode": "UPI", "amount": 10}}])
    assert r["rows"]["donations"][c]["draft"] is True and r["rows"]["donations"][c]["receiptNo"] == 0   # no type yet
    tid = str(app.STATE["donationTypes"][0]["id"])
    r = st.apply_ops([{"op": "update", "kind": "donations", "id": c, "fields": {"typeId": tid}}])
    assert r["rows"]["donations"][c]["receiptNo"] == start + 1
    # editing a finished row never takes a new number; deleting a draft burns nothing
    st.apply_ops([{"op": "update", "kind": "orders", "id": b, "fields": {"name": "X"}}, {"op": "delete", "kind": "orders", "id": a}])
    assert app.STATE["settings"]["nextReceipt"] == start + 2
    assert app.DRAFTS["orders"] == {}


def test_row_back_to_incomplete_becomes_draft_and_keeps_its_receipt(store_env):
    app, st = opened(store_env, 0)
    start = app.STATE["settings"]["nextReceipt"]
    oid = st.apply_ops([{"op": "insert", "kind": "orders", "tmp": "t", "row": full_order(app)}])["ids"]["t"]
    r = st.apply_ops([{"op": "update", "kind": "orders", "id": oid, "fields": {"poojaId": ""}}])
    assert r["rows"]["orders"][oid]["draft"] is True and r["rows"]["orders"][oid]["receiptNo"] == start
    r = st.apply_ops([{"op": "update", "kind": "orders", "id": oid, "fields": {"poojaId": pooja_id(app, "Archana")}}])
    assert r["rows"]["orders"][oid]["receiptNo"] == start and app.STATE["settings"]["nextReceipt"] == start + 1


def test_failing_op_rolls_back_the_whole_batch(store_env):
    app, st = opened(store_env, 3)
    snap = json.dumps(app.STATE, sort_keys=True, default=str)
    c = sqlite3.connect(st.path)
    n_orders = c.execute("select count(*) from orders").fetchone()[0]
    with pytest.raises(app.StoreError) as err:
        st.apply_ops([
            {"op": "insert", "kind": "orders", "tmp": "a", "row": full_order(app)},
            {"op": "insert", "kind": "poojas", "tmp": "b", "row": {"name": "archana"}},   # duplicate name
        ])
    assert err.value.op == 1 and "unique" in str(err.value)
    assert json.dumps(app.STATE, sort_keys=True, default=str) == snap
    assert sqlite3.connect(st.path).execute("select count(*) from orders").fetchone()[0] == n_orders
    for bad, idx in (([{"op": "nope"}], 0), ([{"op": "insert", "kind": "zzz", "row": {}}], 0),
                     ([{"op": "update", "kind": "orders", "id": "99999", "fields": {}}], 0),
                     ([{"op": "update", "kind": "orders", "fields": {}}], 0),
                     ([{"op": "settings", "fields": {"language": "ml"}}, {"op": "delete", "kind": "orders"}], 1)):
        with pytest.raises(app.StoreError) as err:
            st.apply_ops(bad)
        assert err.value.op == idx
    assert json.dumps(app.STATE, sort_keys=True, default=str) == snap  # settings op above rolled back too


def test_ops_update_delete_settings_and_masters_resorted(store_env):
    app, st = opened(store_env, 4)
    r = st.apply_ops([{"op": "settings", "fields": {"templeName": "New Temple", "language": "ml", "openingCash": "250"}}])
    assert r["settings"]["templeName"] == "New Temple" and r["settings"]["openingCash"] == 250.0
    assert r["settings"]["language"] == "ml"
    r = st.apply_ops([{"op": "insert", "kind": "expenseItems", "tmp": "t", "row": {"name": "Aaa item", "price": 1}}])
    assert [e["name"] for e in r["masters"]["expenseItems"]][0] == "Aaa item"
    oid = app.STATE["orders"][0]["id"]
    st.apply_ops([{"op": "delete", "kind": "orders", "id": oid}])
    assert all(o["id"] != oid for o in app.STATE["orders"])
    st.load_state()  # persisted
    assert all(o["id"] != oid for o in app.STATE["orders"])
    assert app.STATE["settings"]["templeName"] == "New Temple"
    assert [e["name"] for e in app.STATE["expenseItems"]][0] == "Aaa item"


def test_clashes_are_reported_not_errors(store_env):
    app, st = opened(store_env, 0)
    mp = pooja_id(app, "Monthly Pooja")   # duplicatesAllowed False, monthly
    a = st.apply_ops([{"op": "insert", "kind": "orders", "tmp": "a", "row": full_order(app, poojaId=mp, date="2026-07-05")}])
    r = st.apply_ops([{"op": "insert", "kind": "orders", "tmp": "b", "row": full_order(app, poojaId=mp, date="2026-07-20")}])
    ida, idb = a["ids"]["a"], r["ids"]["b"]
    assert r["clashes"] == {ida: idb, idb: ida}
    r = st.apply_ops([{"op": "delete", "kind": "orders", "id": idb}])
    assert r["clashes"] == {}


def test_after_positioning_and_renumber(store_env):
    app, st = opened(store_env, 3)
    ids = [o["id"] for o in app.STATE["orders"]]
    pid = pooja_id(app, "Archana")
    new = []
    for i in range(45):   # 45 inserts below the same row exhausts the gap and forces a renumber
        r = st.apply_ops([{"op": "insert", "kind": "orders", "tmp": "t", "after": ids[0],
                           "row": full_order(app, poojaId=pid, name=f"n{i}")}])
        new.append(r["ids"]["t"])
    order = [o["id"] for o in app.STATE["orders"]]
    assert order == [ids[0]] + new[::-1] + ids[1:]
    st.load_state()
    assert [o["id"] for o in app.STATE["orders"]] == order            # same after a reload from SQLite
    # tmp id as `after` inside one batch, unknown `after` = append at the end
    r = st.apply_ops([{"op": "insert", "kind": "orders", "tmp": "x", "after": ids[2], "row": full_order(app)},
                      {"op": "insert", "kind": "orders", "tmp": "y", "after": "x", "row": full_order(app)},
                      {"op": "insert", "kind": "orders", "tmp": "z", "after": "424242", "row": full_order(app)}])
    order = [o["id"] for o in app.STATE["orders"]]
    x, y, z = (r["ids"][k] for k in "xyz")
    assert order[order.index(ids[2]) + 1:order.index(ids[2]) + 3] == [x, y] and order[-1] == z


def test_unknown_fields_survive_in_extra(store_env):
    app, st = opened(store_env, 0)
    oid = st.apply_ops([{"op": "insert", "kind": "orders", "tmp": "t", "row": full_order(app, futureField="keep me")}])["ids"]["t"]
    st.load_state()
    assert next(o for o in app.STATE["orders"] if o["id"] == oid)["futureField"] == "keep me"


def test_ids_are_never_reused(store_env):
    app, st = opened(store_env, 0)
    a = st.apply_ops([{"op": "insert", "kind": "orders", "tmp": "t", "row": full_order(app)}])["ids"]["t"]
    st.apply_ops([{"op": "delete", "kind": "orders", "id": a}])
    b = st.apply_ops([{"op": "insert", "kind": "orders", "tmp": "t", "row": full_order(app)}])["ids"]["t"]
    assert int(b) > int(a)


def test_empty_drafts_are_deleted_at_startup(store_env):
    app, st = opened(store_env, 0)
    r = st.apply_ops([{"op": "insert", "kind": "orders", "tmp": "e", "row": {"date": "2026-07-01"}},
                      {"op": "insert", "kind": "orders", "tmp": "k", "row": {"date": "2026-07-01", "name": "typed something"}},
                      {"op": "insert", "kind": "expenses", "tmp": "x", "row": {"date": "2026-07-01"}}])
    st.load_state()
    assert len(app.DRAFTS["orders"]) == 2          # a plain reload keeps placeholders
    st.load_state(purge_empty_drafts=True)         # startup deletes the untouched ones
    assert set(app.DRAFTS["orders"]) == {r["ids"]["k"]} and app.DRAFTS["expenses"] == {}


def test_expense_counts_with_date_and_item_and_old_drafts_are_promoted(store_env):
    app, st = opened(store_env, 0)
    r = st.apply_ops([{"op": "insert", "kind": "expenses", "tmp": "x", "row": {"date": "2026-07-01", "itemId": "7", "amount": 5}}])
    xid = r["ids"]["x"]
    assert xid not in app.DRAFTS["expenses"], "date + item is enough, person/remarks come by updates"
    st.conn.execute("UPDATE expenses SET draft=1 WHERE id=?", (int(xid),))      # a row held back by the old rule
    st.conn.commit()
    st.load_state(purge_empty_drafts=True)
    assert xid not in app.DRAFTS["expenses"] and any(e["id"] == xid for e in app.STATE["expenses"])


# ---- apply to existing --------------------------------------------------------

def test_apply_dry_run_range_overridden_and_commit(store_env):
    app, st = opened(store_env, 9)
    pid = pooja_id(app, "Archana")
    mine = [o for o in app.STATE["orders"] if o["poojaId"] == pid]
    assert len(mine) >= 4
    st.apply_ops([{"op": "update", "kind": "orders", "id": mine[0]["id"], "fields": {"amount": 99}}])  # hand edited
    st.apply_ops([{"op": "update", "kind": "poojas", "id": pid, "fields": {"price": 60, "name": "Archana New"}}])
    before = json.dumps(app.STATE["orders"], sort_keys=True)
    dry = st.apply_master("pooja", pid, "2026-05-01", "2026-05-31", False, True)
    assert dry["ok"] and dry["dryRun"] and dry["skipped"] == 1 and dry["count"] == len(mine)   # the hand-edited row still gets the new name
    assert json.dumps(app.STATE["orders"], sort_keys=True) == before        # dry run changes nothing
    assert not list(st.backups.glob("before-apply_*"))
    out = st.apply_master("pooja", pid, "2026-05-01", "2026-05-31", False, False)
    assert out["count"] == len(mine) and list(st.backups.glob("before-apply_*.db"))
    rows = {o["id"]: o for o in app.STATE["orders"]}
    assert rows[mine[0]["id"]]["amount"] == 99                              # amount kept
    assert rows[mine[0]["id"]]["poojaName"] == "Archana New"                # name still updated
    changed = [rows[o["id"]] for o in mine[1:]]
    assert all(o["amount"] == 60 and o["poojaName"] == "Archana New" for o in changed)
    st.load_state()                                                         # persisted
    assert all(o["amount"] == 60 for o in app.STATE["orders"] if o["id"] in {c["id"] for c in changed})
    # overwrite the hand edit too
    out = st.apply_master("pooja", pid, "2026-05-01", "2026-05-31", True, False)
    assert next(o for o in app.STATE["orders"] if o["id"] == mine[0]["id"])["amount"] == 60
    # range outside any entry
    assert st.apply_master("pooja", pid, "2030-01-01", "2030-01-31", True, True)["count"] == 0
    with pytest.raises(app.StoreError):
        st.apply_master("pooja", "99999", "2026-05-01", "2026-05-31", False, True)


# ---- backups, logs, excel -----------------------------------------------------

def test_rolling_backups_keep_five_and_tagged_are_kept(store_env):
    app, st = opened(store_env, 5)
    names = [st.backup_now() for _ in range(8)]
    assert all(names)
    files = sorted(p.name for p in st.backups.glob("temple_*.db"))
    assert len(files) == 5 and files == sorted(names)[-5:]
    tag = st.backup_now("before-combine")
    assert tag.startswith("before-combine_") and len(list(st.backups.glob("temple_*.db"))) == 5
    c = sqlite3.connect(st.backups / tag)
    assert c.execute("select count(*) from orders").fetchone()[0] == len(app.STATE["orders"])
    assert c.execute("pragma integrity_check").fetchone()[0] == "ok"
    assert app.take_backup("before-open") and list(st.backups.glob("before-open_*.db"))


def test_maybe_backup_is_rate_limited(store_env, monkeypatch):
    app, st = opened(store_env, 2)
    monkeypatch.setattr(app, "BACKUP_INTERVAL", 3600)
    st.apply_ops([{"op": "settings", "fields": {"templeName": "A"}}])
    st._backup_thread.join(5)
    st.apply_ops([{"op": "settings", "fields": {"templeName": "B"}}])
    assert len(list(st.backups.glob("temple_*.db"))) == 1


def test_slow_log(store_env):
    app = store_env.app
    app.slow_log("quick", 0.01)
    app.slow_log("bigjob", 0.75)
    text = (store_env.tmp / "temple.log").read_text()
    assert "slow bigjob 750" in text and "quick" not in text


def test_excel_is_one_way_debounced_and_daily_copy(store_env, monkeypatch):
    app, st = opened(store_env, 6)
    monkeypatch.undo()   # real schedule_excel_write again
    monkeypatch.setattr(app, "EXCEL_INTERVAL", 0.4)
    app.STORE = st
    app.STATE = st.state
    op = app.operating_path()
    assert not op.exists()
    st.apply_ops([{"op": "settings", "fields": {"templeName": "Edit 1"}}])
    time.sleep(0.15)
    st.apply_ops([{"op": "settings", "fields": {"templeName": "Edit 2"}}])   # debounce: restarts the wait
    assert app._excel_busy and not op.exists()
    deadline = time.time() + 20
    while not op.exists() and time.time() < deadline:
        time.sleep(0.1)
    assert op.exists()
    time.sleep(0.5)
    assert app.parse_workbook(op)["settings"]["templeName"] == "Edit 2"
    daily = list((store_env.root / "backups").glob("operating_*.xlsx"))
    assert len(daily) == 1
    # never read back: a trashed / edited workbook has no effect on the live data
    op.write_bytes(b"not an excel file at all")
    st.load_state()
    assert app.STATE["settings"]["templeName"] == "Edit 2"
    st.apply_ops([{"op": "settings", "fields": {"templeName": "Edit 3"}}])
    assert app.STATE["settings"]["templeName"] == "Edit 3"
    assert not hasattr(app, "maybe_reload_excel")
    # old daily copies are pruned after 30 days, current ones kept
    old = store_env.root / "backups" / "operating_20200101.xlsx"
    old.write_bytes(b"x")
    app._daily_excel_copy(op)
    assert not old.exists() and daily[0].exists()


def test_final_flush_writes_excel_and_backs_up(store_env, monkeypatch):
    app, st = opened(store_env, 4)
    monkeypatch.undo()
    monkeypatch.setattr(app, "EXCEL_INTERVAL", 3600)
    app.STORE, app.STATE = st, st.state
    st.apply_ops([{"op": "settings", "fields": {"templeName": "Closing"}}])
    assert not app.operating_path().exists()
    app._final_flush()
    assert app.parse_workbook(app.operating_path())["settings"]["templeName"] == "Closing"
    assert st.conn is None and list(st.backups.glob("temple_*.db"))


# ---- HTTP -----------------------------------------------------------------------

def test_http_routes(store_env):
    app = store_env.app
    app.save_license(store_env.signer.key(app.device_hash()))
    httpd = serve(app)
    try:
        c = Client()
        code, boot = c.get("/api/bootstrap")
        assert code == 200 and boot["setup"] is True and boot["state"] is None and boot["upgrading"] is False
        assert boot["upgrade"]["phase"] == "idle"
        assert c.get("/api/upgrade-status")[1]["upgrading"] is False
        assert c.post("/api/ops", {"ops": []})[0] == 400              # not set up yet
        app.STORE = app.Store()
        code, out = c.post("/api/create")
        assert code == 200 and out["state"]["poojas"] == []
        assert c.post("/api/create")[0] == 400
        code, r = c.post("/api/ops", {"ops": [{"op": "insert", "kind": "poojas", "tmp": "t1",
                                               "row": {"name": "Archana", "price": 30, "frequency": "day"}}]})
        pid = r["ids"]["t1"]
        code, r = c.post("/api/ops", {"ops": [{"op": "insert", "kind": "orders", "tmp": "o1",
                                               "row": {"date": "2026-07-01", "poojaId": pid, "paymentMode": "Cash"}},
                                              {"op": "insert", "kind": "orders", "tmp": "o2", "after": "o1", "row": {"date": "2026-07-01"}}]})
        assert code == 200 and r["rows"]["orders"][r["ids"]["o1"]]["receiptNo"] == 1
        code, err = c.post("/api/ops", {"ops": [{"op": "delete", "kind": "orders", "id": r["ids"]["o1"]},
                                                {"op": "insert", "kind": "poojas", "row": {"name": "ARCHANA"}}]})
        assert code == 400 and err["op"] == 1 and "unique" in err["error"]
        code, got = c.get("/api/state")
        assert code == 200 and len(got["state"]["orders"]) == 2 and got["state"]["orders"][1]["draft"] is True
        code, ap = c.post("/api/apply", {"kind": "pooja", "id": pid, "dateFrom": "2026-07-01", "dateTo": "2026-07-31", "dryRun": True})
        assert code == 200 and ap["ok"] and "count" in ap and "skipped" in ap
        assert c.post("/api/apply", {"kind": "bogus", "id": pid, "dateFrom": "2026-07-01", "dateTo": "2026-07-31"})[0] == 400
        assert c.post("/api/reload-excel")[0] == 404
        code, put = c.put("/api/state", {"state": got["state"]})
        assert code == 200 and put["ok"] and any(o.get("draft") for o in put["state"]["orders"])
        assert c.post("/api/save-excel")[1]["ok"] is True and app.operating_path().exists()
        import urllib.request
        with urllib.request.urlopen(c.base + "/api/export") as resp:
            assert resp.status == 200 and resp.read(2) == b"PK"   # an xlsx
        # licence rules unchanged
        os.remove(app.license_path())
        app._licence_ok_cache.clear()
        assert c.post("/api/ops", {"ops": []})[0] == 403 and c.get("/api/upgrade-status")[0] == 200
    finally:
        httpd.shutdown()
        httpd.server_close()


def test_http_export_refuses_while_clashes_exist(store_env):
    app = store_env.app
    app.save_license(store_env.signer.key(app.device_hash()))
    st = store_env.store()
    st.replace_all(legacy_books(app, 0))
    mp = pooja_id(app, "Monthly Pooja")
    st.apply_ops([{"op": "insert", "kind": "orders", "row": full_order(app, poojaId=mp, date="2026-07-05")},
                  {"op": "insert", "kind": "orders", "row": full_order(app, poojaId=mp, date="2026-07-20")}])
    httpd = serve(app)
    try:
        code, out = Client().get("/api/export")
        assert code == 400 and "already booked" in out["error"]
    finally:
        httpd.shutdown()
        httpd.server_close()


def test_combine_persists_in_one_transaction_and_rolls_back(store_env):
    app, st = opened(store_env, 6)
    st.apply_ops([{"op": "insert", "kind": "orders", "tmp": "d", "row": {"date": "2026-07-01", "name": "half typed"}}])
    draft_ids = set(app.DRAFTS["orders"])
    other = legacy_books(app, 5)
    for o in other["orders"]:
        o["receiptNo"] = 0
    merged, summary = app.merge_states(app.STATE, other)
    n = len(app.STATE["orders"])
    st._hook = lambda stage: (_ for _ in ()).throw(RuntimeError("disk full")) if stage == "after:orders" else None
    before = sums(app.STATE)
    with pytest.raises(RuntimeError):
        st.replace_all(merged, keep_drafts=True)
    st._hook = None
    assert sums(app.STATE) == before and set(app.DRAFTS["orders"]) == draft_ids
    st.replace_all(merged, keep_drafts=True)
    assert len(app.STATE["orders"]) == n + 5 and set(app.DRAFTS["orders"]) == draft_ids
    assert len({o["receiptNo"] for o in app.STATE["orders"] if o["receiptNo"]}) == len([o for o in app.STATE["orders"] if o["receiptNo"]])
