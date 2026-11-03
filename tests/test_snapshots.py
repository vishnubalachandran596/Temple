"""Row snapshots (1.2.0): rows keep the pooja / item / type they were entered against."""
import io
from copy import deepcopy

import pytest
from openpyxl import Workbook, load_workbook

import licence_helpers  # noqa: F401  (points the app at a temp data dir)
import app


def books():
    st = app.seed_state()
    st["settings"].update(dateFrom="2026-04-01", dateTo="2027-03-31", fyStart="2026-04-01", nextReceipt=1)
    st["poojas"] = [
        {"id": "p1", "name": "Archana", "price": 30, "frequency": "day", "variable": False, "duplicatesAllowed": True},
        {"id": "p2", "name": "Ganapathi Homam", "price": 100, "frequency": "month", "variable": False,
         "duplicatesAllowed": False},
        {"id": "p3", "name": "Unused", "price": 5, "frequency": "day", "variable": False, "duplicatesAllowed": True},
    ]
    st["expenseItems"] = [{"id": "e1", "name": "Oil", "price": 50, "variable": False}]
    st["donationTypes"] = [{"id": "t1", "name": "General"}]
    st["orders"] = [
        {"id": "o1", "date": "2026-10-01", "poojaId": "p1", "amount": 30, "paymentMode": "Cash", "name": "Ravi"},
        {"id": "o2", "date": "2026-10-05", "poojaId": "p1", "amount": 30, "paymentMode": "UPI", "name": "Sita"},
        {"id": "o3", "date": "2026-11-02", "poojaId": "p2", "amount": 100, "paymentMode": "Cash", "name": "Hari"},
    ]
    st["expenses"] = [
        {"id": "x1", "date": "2026-10-03", "itemId": "e1", "amount": 50, "person": "Shop", "remarks": "oil",
         "paymentMode": "Cash"},
        {"id": "x2", "date": "2026-10-20", "itemId": "e1", "amount": 50, "person": "Shop", "remarks": "oil",
         "paymentMode": "Cash"},
    ]
    st["donations"] = [
        {"id": "d1", "date": "2026-10-02", "typeId": "t1", "amount": 500, "paymentMode": "UPI"},
        {"id": "d2", "date": "2026-10-09", "typeId": "t1", "amount": 10, "paymentMode": "Cash"},
    ]
    st = app.normalize_state(st)
    app.snapshot_fill(st)
    app.assign_receipts(st)
    return st


def cells(bk_or_bytes, sheet, lang="en"):
    data = app.save_xlsx_bytes(bk_or_bytes, lang)
    ws = load_workbook(io.BytesIO(data), data_only=True)[sheet]
    rows = list(ws.iter_rows(values_only=True))
    hdr = next(i for i, r in enumerate(rows) if r and r[0] == "id") if sheet in ("Orders", "Expenses", "Donations") else 0
    return [dict(zip(rows[hdr], r)) for r in rows[hdr + 1:] if any(c is not None for c in r)]


def by_id(rows, i):
    return next(r for r in rows if r["id"] == i)


# --- normalize / fill ----------------------------------------------------------------------

def test_normalize_coerces_and_preserves_snapshots():
    st = app.normalize_state({"orders": [{"id": "a", "poojaName": " X ", "frequency": "bogus",
                                          "amountOverridden": "1"}],
                              "expenses": [{"id": "b", "itemName": "I", "itemNameMl": "ഐ"}],
                              "donations": [{"id": "c", "typeName": "T", "typeNameMl": "ടി"}]})
    o, e, d = st["orders"][0], st["expenses"][0], st["donations"][0]
    assert o["poojaName"] == "X" and o["frequency"] == "" and o["amountOverridden"] is True
    assert e["itemName"] == "I" and e["itemNameMl"] == "ഐ" and e["amountOverridden"] is False
    assert d["typeName"] == "T" and d["typeNameMl"] == "ടി" and "amountOverridden" not in d
    assert app.normalize_state(deepcopy(st))["orders"][0] == o


def test_snapshot_fill_only_fills_empty():
    st = books()
    st["orders"][0]["poojaName"] = "Old name"
    st["orders"][1]["poojaName"] = st["orders"][1]["poojaNameMl"] = ""
    st["orders"][1]["frequency"] = ""
    app.snapshot_fill(st)
    assert st["orders"][0]["poojaName"] == "Old name"
    assert st["orders"][1]["poojaName"] == "Archana" and st["orders"][1]["frequency"] == "day"
    assert st["orders"][2]["frequency"] == "month"
    assert st["expenses"][0]["itemName"] == "Oil" and st["donations"][0]["typeName"] == "General"


def test_row_complete():
    assert app.row_complete("orders", {"date": "d", "poojaId": "1", "paymentMode": "Cash"})
    assert not app.row_complete("orders", {"date": "d", "poojaId": "", "paymentMode": "Cash"})
    assert app.row_complete("donations", {"date": "d", "typeId": "1", "paymentMode": "Cash"})
    assert not app.row_complete("donations", {"date": "", "typeId": "1", "paymentMode": "Cash"})
    assert not app.row_complete("donations", {"date": "d", "typeId": "", "paymentMode": "Cash"})
    assert app.row_complete("expenses", {"date": "d", "itemId": "1", "person": "p", "remarks": "r"})
    assert app.row_complete("expenses", {"date": "d", "itemId": "1"}), "person and remarks are optional"
    assert not app.row_complete("expenses", {"date": "d", "itemId": ""})
    assert "needs date, pooja" in app.validate_orders(
        {**books(), "orders": [{"id": "z", "date": "2026-01-01", "poojaId": "", "paymentMode": "Cash"}]})


# --- independence --------------------------------------------------------------------------

def test_snapshot_independence_rename_and_reprice_master():
    st = books()
    p = st["poojas"][0]
    p["name"], p["nameMl"], p["price"] = "Archana Special", "അർച്ചന സ്പെഷ്യൽ", 99
    new = {"id": "o9", "date": "2026-10-10", "poojaId": "p1", "amount": 99, "paymentMode": "Cash",
           "poojaName": "Archana Special", "poojaNameMl": p["nameMl"], "frequency": "day"}
    st["orders"].append(new)
    st = app.normalize_state(st)
    assert app.row_pooja_label(by_id(st["orders"], "o1"), st, "en") == "Archana"
    assert app.row_pooja_label(by_id(st["orders"], "o9"), st, "en") == "Archana Special"
    assert by_id(st["orders"], "o1")["amount"] == 30
    rows = cells(app.build_workbook(st), "Orders")
    assert {r["poojaName"] for r in rows} == {"Archana", "Archana Special", "Ganapathi Homam"}
    assert by_id(rows, "o1")["poojaName"] == "Archana"


def test_label_falls_back_to_master_then_blank_and_is_language_aware():
    st = books()
    o = {"id": "q", "poojaId": "p1"}
    assert app.row_pooja_label(o, st, "en") == "Archana"
    assert app.row_pooja_label({"poojaId": "gone"}, st, "en") == ""
    snap = {"poojaId": "gone", "poojaName": "Gone", "poojaNameMl": "ഗോൺ"}
    assert app.row_pooja_label(snap, st, "en") == "Gone"
    assert app.row_pooja_label(snap, st, "ml") == "ഗോൺ"
    assert app.row_item_label({"itemId": "e1"}, st, "en") == "Oil"
    assert app.row_type_label({"typeId": "t1"}, st, "en") == "General"
    assert app.row_type_label({"typeName": "Own"}, st, "en") == "Own"


def test_malayalam_only_change_keeps_english_grouping():
    st = books()
    st["poojas"][0]["nameMl"] = "മറ്റൊരു പേര്"
    st["orders"].append({"id": "o9", "date": "2026-10-10", "poojaId": "p1", "amount": 30, "paymentMode": "Cash",
                         "poojaName": "Archana", "poojaNameMl": "മറ്റൊരു പേര്", "frequency": "day"})
    st = app.normalize_state(st)
    rows = cells(app.build_workbook(st), "Orders")
    assert {r["poojaName"] for r in rows if r["poojaId"] == "p1"} == {"Archana"}


def test_pivot_source_columns_use_snapshot_names():
    st = books()
    st["poojas"][0]["name"] = "Renamed"
    st["donationTypes"][0]["name"] = "Renamed type"
    st["expenseItems"][0]["name"] = "Renamed item"
    bk = app.build_workbook(st)
    for sheet, col, want in (("Orders", "poojaName", "Archana"), ("Expenses", "itemName", "Oil"),
                             ("Donations", "typeName", "General")):
        assert {r[col] for r in cells(bk, sheet)} >= {want}
        assert "Renamed" not in " ".join(str(r[col]) for r in cells(bk, sheet))
    tx = cells(bk, "Transactions")
    parts = {r["Particular"] for r in tx}
    assert {"Archana", "Oil", "Donation · General"} <= parts
    piv = {pv["name"]: pv for sh in bk.sheets if sh.title == "Pivots" for pv in sh.pivots}
    h = piv["OrdersPivot"]["headers"]
    assert h[piv["OrdersPivot"]["pages"][0]] == "poojaName"
    assert "amountOverridden" not in h and "amountOverridden" not in piv["ExpensesPivot"]["headers"]


# --- clash ---------------------------------------------------------------------------------

def test_clash_uses_master_or_snapshot_and_deleted_master_means_no_check():
    st = books()
    st["orders"].append({"id": "o4", "date": "2026-11-20", "poojaId": "p2", "amount": 100, "paymentMode": "Cash",
                         "name": "Other"})
    st = app.normalize_state(st)
    app.snapshot_fill(st)
    part = app.clash_partners(st)
    assert set(part) == {"o3", "o4"}
    assert "already booked" in app.validate_orders(st)
    # master deleted: duplicatesAllowed unknown -> no clash check
    st["poojas"] = [p for p in st["poojas"] if p["id"] != "p2"]
    assert app.clash_partners(st) == {}
    assert app.validate_orders(st) is None
    # period_bounds works from an order-only snapshot
    assert app.period_bounds(by_id(st["orders"], "o3")) == ("2026-11-01", "2026-11-30")
    assert app.period_bounds({"date": "2026-05-04", "frequency": "year"}, None) == ("2026-01-01", "2026-12-31")


def test_clash_master_frequency_wins_over_snapshot():
    st = books()
    st["poojas"][1]["frequency"] = "day"
    st["orders"].append({"id": "o4", "date": "2026-11-20", "poojaId": "p2", "amount": 1, "paymentMode": "Cash"})
    st = app.normalize_state(st)
    app.snapshot_fill(st)
    assert app.clash_partners(st) == {}  # master says day; 2 and 20 Nov do not overlap


# --- override flag -------------------------------------------------------------------------

def test_override_flag_rule():
    m = {"price": 30}
    assert app.override_flag_for("orders", {"amount": 30}, m) is False
    assert app.override_flag_for("orders", {"amount": 31}, m) is True
    assert app.override_flag_for("orders", {"amount": 30.001, "amountOverridden": True}, m) is False
    assert app.override_flag_for("expenses", {"amount": 5}, {"price": 50}) is True
    assert app.override_flag_for("donations", {"amount": 5, "amountOverridden": True}, m) is False
    # no master: keep what the row says
    assert app.override_flag_for("orders", {"amount": 5, "amountOverridden": True}, None) is True
    assert app.override_flag_for("orders", {"amount": 5}, None) is False
    # variable item: typed amount differs from its price -> overridden
    assert app.override_flag_for("orders", {"amount": 77}, {"price": 0, "variable": True}) is True


# --- apply to existing ---------------------------------------------------------------------

def test_apply_range_inclusive_and_dry_run_does_not_mutate():
    st = books()
    st["poojas"][0].update(name="Archana Plus", nameMl="അർച്ചന പ്ലസ്", price=40)
    before = deepcopy(st)
    changed, skipped = app.apply_to_existing(st, "pooja", "p1", "2026-10-01", "2026-10-05", False, commit=False)
    assert st == before
    assert [r["id"] for c, r in changed] == ["o1", "o2"] and skipped == 0
    assert all(c == "orders" and r["poojaName"] == "Archana Plus" and r["amount"] == 40 for c, r in changed)
    # boundary: single-day range
    ch, _ = app.apply_to_existing(st, "pooja", "p1", "2026-10-05", "2026-10-05", False, commit=False)
    assert [r["id"] for c, r in ch] == ["o2"]
    assert st == before
    changed, _ = app.apply_to_existing(st, "pooja", "p1", "2026-10-01", "2026-10-05", False, commit=True)
    o1 = by_id(st["orders"], "o1")
    assert o1["poojaName"] == "Archana Plus" and o1["poojaNameMl"] == "അർച്ചന പ്ലസ്" and o1["amount"] == 40
    assert changed[0][1] is o1
    assert by_id(st["orders"], "o3")["poojaName"] == "Ganapathi Homam"


def test_apply_overridden_skipped_or_overwritten():
    st = books()
    by_id(st["orders"], "o2").update(amount=25, amountOverridden=True)
    st["poojas"][0].update(name="Archana B", price=40)
    changed, skipped = app.apply_to_existing(st, "pooja", "p1", "2026-10-01", "2026-10-31", False, commit=True)
    o2 = by_id(st["orders"], "o2")
    assert skipped == 1 and len(changed) == 2
    assert o2["amount"] == 25 and o2["amountOverridden"] is True and o2["poojaName"] == "Archana B"  # name still updated
    assert by_id(st["orders"], "o1")["amount"] == 40
    changed, skipped = app.apply_to_existing(st, "pooja", "p1", "2026-10-01", "2026-10-31", True, commit=True)
    assert skipped == 0 and o2["amount"] == 40 and o2["amountOverridden"] is False


def test_apply_expense_and_donation_type():
    st = books()
    st["expenseItems"][0].update(name="Lamp oil", price=60)
    ch, sk = app.apply_to_existing(st, "expenseItem", "e1", "", "", False, commit=True)
    assert len(ch) == 2 and all(c == "expenses" for c, _ in ch)
    assert {e["amount"] for e in st["expenses"]} == {60} and st["expenses"][0]["itemName"] == "Lamp oil"
    st["donationTypes"][0].update(name="Special")
    ch, sk = app.apply_to_existing(st, "donationType", "t1", "2026-10-02", "2026-10-02", True, commit=True)
    assert [r["id"] for _, r in ch] == ["d1"] and st["donations"][0]["typeName"] == "Special"
    assert {d["amount"] for d in st["donations"]} == {500, 10}  # donations never touch the amount
    assert st["donations"][1]["typeName"] == "General"
    with pytest.raises(ValueError):
        app.apply_to_existing(st, "pooja", "nope", "", "", False, commit=False)


def test_apply_frequency_change_and_clash_report():
    st = books()
    st["orders"].append({"id": "o4", "date": "2026-11-20", "poojaId": "p2", "amount": 100, "paymentMode": "Cash"})
    st = app.normalize_state(st)
    app.snapshot_fill(st)
    st["poojas"][1].update(frequency="day")
    assert app.clash_partners(st) == {}
    st["poojas"][1].update(frequency="month")
    pv = app.apply_preview(st, "pooja", "p2", "", "", False)
    assert pv["count"] == 0  # snapshots already equal the master
    st["poojas"][1].update(frequency="year")
    pv = app.apply_preview(st, "pooja", "p2", "", "", False)
    assert pv["count"] == 2 and set(pv["clashes"]) == {"o3", "o4"}
    assert by_id(st["orders"], "o3")["frequency"] == "month"
    ch, _ = app.apply_to_existing(st, "pooja", "p2", "", "", False, commit=True)
    assert by_id(st["orders"], "o3")["frequency"] == "year"
    assert set(app.apply_clashes(st, ch)) == {"o3", "o4"}


# --- parse_workbook ------------------------------------------------------------------------

def make_legacy(path, with_donations=False, lang_ml=False):
    wb = Workbook()
    ws = wb.active
    ws.title = "Settings"
    ws.append(["Key", "Value"])
    for k, v in (("templeName", "T"), ("fyStart", "2026-04-01"), ("dateFrom", "2026-04-01"),
                 ("dateTo", "2027-03-31"), ("nextReceipt", 3), ("language", "en")):
        ws.append([k, v])
    ws = wb.create_sheet("Poojas")
    ws.append(["id", "name", "frequency", "price", "variable", "duplicatesAllowed"])
    ws.append(["p1", "Archana", "day", 30, 0, 1])
    ws.append(["p2", "Homam", "month", 100, 0, 0])
    ws = wb.create_sheet("ExpenseItems")
    ws.append(["id", "name", "price", "variable"])
    ws.append(["e1", "Oil", 50, 0])
    ws = wb.create_sheet("Orders")
    ws.append(["id", "date", "receiptNo", "poojaId", "poojaName", "periodStart", "periodEnd", "amount", "name",
               "nakshathra", "paymentMode", "refNumber"])
    ws.append(["o1", "2026-10-01", 1, "p1", "Archana", "2026-10-01", "2026-10-01", 30, "Ravi", "", "Cash", ""])
    ws.append(["o2", "2026-10-02", 2, "", "Homam", "2026-10-02", "2026-10-02", 90, "Sita", "", "Cash", ""])  # by name
    ws.append(["o3", "2026-10-03", 0, "", "Vanished", "2026-10-03", "2026-10-03", 7, "Hari", "", "Cash", ""])
    ws = wb.create_sheet("Expenses")
    ws.append(["id", "date", "itemId", "itemName", "amount", "person", "remarks", "paymentMode"])
    ws.append(["x1", "2026-10-04", "e1", "Oil", 50, "Shop", "oil", "Cash"])
    ws.append(["x2", "2026-10-05", "", "Oil", 45, "Shop", "oil", "Cash"])
    if with_donations:
        ws = wb.create_sheet("DonationTypes")
        ws.append(["id", "name"])
        ws.append(["t1", "General"])
        ws = wb.create_sheet("Donations")
        ws.append(["id", "date", "receiptNo", "typeId", "typeName", "amount", "paymentMode"])
        ws.append(["d1", "2026-10-06", 4, "t1", "General", 5, "Cash"])
        ws.append(["d2", "2026-10-07", 5, "", "General", 6, "Cash"])
    wb.save(path)


@pytest.mark.parametrize("donations", [False, True])
def test_parse_legacy_workbook_maps_by_id_then_name(tmp_path, donations):
    f = tmp_path / "old.xlsx"
    make_legacy(f, with_donations=donations)
    st = app.parse_workbook(f)
    o = {r["id"]: r for r in st["orders"]}
    assert o["o1"]["poojaId"] == "p1" and o["o1"]["poojaName"] == "Archana" and o["o1"]["frequency"] == "day"
    assert o["o1"]["amountOverridden"] is False
    assert o["o2"]["poojaId"] == "p2" and o["o2"]["poojaName"] == "Homam" and o["o2"]["frequency"] == "month"
    assert o["o2"]["amountOverridden"] is True  # 90 != master price 100
    assert o["o3"]["poojaId"] == "" and o["o3"]["poojaName"] == "Vanished" and o["o3"]["frequency"] == ""
    x = {r["id"]: r for r in st["expenses"]}
    assert x["x1"]["itemName"] == "Oil" and x["x2"]["itemId"] == "e1" and x["x2"]["amountOverridden"] is True
    assert st["settings"]["nextReceipt"] == 3
    if donations:
        d = {r["id"]: r for r in st["donations"]}
        assert d["d1"]["typeName"] == "General" and d["d2"]["typeId"] == "t1" and d["d2"]["typeName"] == "General"
    else:
        assert st["donations"] == [] and st["donationTypes"] == []


def test_parse_previous_build_workbook_without_snapshot_columns(tmp_path):
    """A 1.1.0-style file (no snapshot columns) still opens; snapshots come from the masters."""
    st = books()
    f = tmp_path / "x.xlsx"
    f.write_bytes(app.save_xlsx_bytes(app.build_workbook(st), "en"))
    wb = load_workbook(f)
    for name, drop in (("Orders", {"poojaNameEn", "poojaNameMl", "frequency"}),
                       ("Expenses", {"itemNameEn", "itemNameMl"}), ("Donations", {"typeNameEn", "typeNameMl"})):
        ws = wb[name]
        for c in range(ws.max_column, 0, -1):
            if ws.cell(1, c).value in drop:
                ws.delete_cols(c)
    wb.save(f)
    got = app.parse_workbook(f)
    assert [o["poojaName"] for o in got["orders"]] == ["Archana", "Archana", "Ganapathi Homam"]
    assert got["orders"][2]["frequency"] == "month" and got["donations"][0]["typeName"] == "General"


# --- Excel round trip ----------------------------------------------------------------------

SNAP = {"orders": ("poojaName", "poojaNameMl", "frequency"), "expenses": ("itemName", "itemNameMl"),
        "donations": ("typeName", "typeNameMl")}


@pytest.mark.parametrize("lang", ["en", "ml"])
def test_excel_round_trip_keeps_snapshots(tmp_path, lang):
    st = books()
    st["settings"]["language"] = lang
    # rename a pooja and delete another master: old rows keep their own snapshot
    st["poojas"][0].update(name="Archana Two", nameMl="അർച്ചന രണ്ട്")
    st["poojas"] = [p for p in st["poojas"] if p["id"] != "p2"]
    st["expenseItems"][0].update(name="Ghee")
    st = app.normalize_state(st)
    f = tmp_path / "rt.xlsx"
    f.write_bytes(app.save_xlsx_bytes(app.build_workbook(st), lang))
    got = app.parse_workbook(f)
    for kind, keys in SNAP.items():
        a = {r["id"]: r for r in st[kind]}
        b = {r["id"]: r for r in got[kind]}
        assert a.keys() == b.keys()
        for i in a:
            for k in keys:
                assert a[i][k] == b[i][k], (kind, i, k)
            assert a[i]["amount"] == b[i]["amount"]
    assert by_id(got["orders"], "o1")["poojaName"] == "Archana"
    assert by_id(got["orders"], "o3")["poojaName"] == "Ganapathi Homam" and by_id(got["orders"], "o3")["poojaId"] == "p2"
    assert by_id(got["orders"], "o3")["frequency"] == "month"
    assert app.clash_partners(got) == {}


def test_amount_overridden_not_exported(tmp_path):
    st = books()
    by_id(st["orders"], "o1")["amountOverridden"] = True
    bk = app.build_workbook(st)
    for sheet in ("Orders", "Expenses", "Donations"):
        assert "amountOverridden" not in cells(bk, sheet)[0]


# --- merge ---------------------------------------------------------------------------------

def test_merge_states_unions_masters_by_name_and_keeps_snapshots():
    cur = books()
    other = books()
    other["poojas"][0]["id"] = "z1"          # Archana, different id
    other["poojas"].append({"id": "z9", "name": "Newpooja", "price": 8, "frequency": "day", "variable": False,
                            "duplicatesAllowed": True})
    for o in other["orders"]:
        if o["poojaId"] == "p1":
            o["poojaId"] = "z1"
    other["orders"][0].update(poojaName="Old Archana Name", amountOverridden=True)
    other["orders"].append({"id": "o7", "date": "2026-10-11", "poojaId": "z9", "amount": 8,
                            "paymentMode": "Cash"})
    other["orders"].append({"id": "o8", "date": "2026-10-12", "poojaId": "99", "amount": 1, "paymentMode": "Cash",
                            "poojaName": "Deleted one", "frequency": "day"})
    other["settings"]["nextReceipt"] = 50
    other["orders"][-2]["receiptNo"] = 0
    other = app.normalize_state(other)
    n_cur = len(cur["orders"])
    merged, summary = app.merge_states(cur, other)
    assert len(merged["orders"]) == n_cur + len(other["orders"])  # no duplicate skipping
    assert [p["name"] for p in merged["poojas"]].count("Archana") == 1
    assert summary["newPoojas"] == 1
    m = {o["id"]: o for o in merged["orders"]}
    moved = [o for o in merged["orders"] if o.get("poojaName") == "Old Archana Name"][0]
    assert moved["poojaId"] == "p1" and moved["amountOverridden"] is True
    new7 = [o for o in merged["orders"] if o["date"] == "2026-10-11"][0]
    assert new7["poojaName"] == "Newpooja" and \
        new7["poojaId"] == [p["id"] for p in merged["poojas"] if p["name"] == "Newpooja"][0]
    gone = [o for o in merged["orders"] if o.get("poojaName") == "Deleted one"][0]
    assert gone["poojaId"] == "-99" and app.row_pooja_label(gone, merged, "en") == "Deleted one"
    assert gone["receiptNo"] >= 50 or gone["receiptNo"] > 0
    assert len({o["receiptNo"] for o in merged["orders"] + merged["donations"]}) == \
        len(merged["orders"]) + len(merged["donations"])
    assert merged["settings"]["nextReceipt"] > 50
    # identical monthly booking of a no-duplicates pooja in both books still clashes (as before)
    assert [p["check"] for p in app.combine_problems(cur, other)] == ["Booking clash"]


def test_merge_fills_snapshots_of_legacy_rows():
    cur = books()
    other = app.normalize_state({"poojas": [{"id": "q", "name": "Legacy", "price": 3, "frequency": "month",
                                               "duplicatesAllowed": True}],
                                 "orders": [{"id": "l1", "date": "2026-10-01", "poojaId": "q", "amount": 3,
                                             "paymentMode": "Cash"}]})
    merged, _ = app.merge_states(cur, other)
    row = [o for o in merged["orders"] if o["date"] == "2026-10-01" and o["amount"] == 3][0]
    assert row["poojaName"] == "Legacy" and row["frequency"] == "month"
