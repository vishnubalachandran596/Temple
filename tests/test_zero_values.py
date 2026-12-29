"""Items with a value of 0 are never listed (pivots, export, print); opening, closing and totals always stay.

Also the lean PUT /api/state reply that makes saving fast."""
from __future__ import annotations

from app_helpers import load_app
from store_helpers import Client, serve
from test_summary_sheets import _wb

SKIP = {"Total", "Opening", "Closing", "Cash", "Bank", "Income", "Expenses", "Donations", "Pooja", "Expense",
        "Item", "Count", "Amount", "Donation type"}


def book(app):
    """Oct: Archana paid cash and UPI, a pooja paid only by UPI, a free pooja (amount 0), unused masters.
    Nov: nothing at all. Dec: one donation (so Nov is a month with no entries inside the period)."""
    st = app.seed_state()
    st["settings"].update(dateFrom="2026-04-01", dateTo="2027-03-31", fyStart="2026-04-01",
                          openingCash=100, openingBank=1000)
    st["poojas"] = [
        {"id": "p1", "name": "Archana", "price": 30, "frequency": "day", "variable": False, "duplicatesAllowed": True},
        {"id": "p2", "name": "Unused", "price": 50, "frequency": "day", "variable": False, "duplicatesAllowed": True},
        {"id": "p3", "name": "Free", "price": 0, "frequency": "day", "variable": True, "duplicatesAllowed": True},
        {"id": "p4", "name": "Bankonly", "price": 70, "frequency": "day", "variable": False, "duplicatesAllowed": True},
    ]
    st["expenseItems"] = [
        {"id": "e1", "name": "Oil", "price": 40, "variable": False},
        {"id": "e2", "name": "Idle", "price": 9, "variable": False},
    ]
    st["donationTypes"] = [{"id": "t1", "name": "General", "nameMl": ""}]
    st["orders"] = [
        {"id": "o1", "date": "2026-10-01", "poojaId": "p1", "amount": 30, "paymentMode": "Cash"},
        {"id": "o2", "date": "2026-10-01", "poojaId": "p3", "amount": 0, "paymentMode": "Cash"},
        {"id": "o3", "date": "2026-10-02", "poojaId": "p1", "amount": 30, "paymentMode": "UPI"},
        {"id": "o4", "date": "2026-10-02", "poojaId": "p4", "amount": 70, "paymentMode": "UPI"},
    ]
    st["expenses"] = [{"id": "x1", "date": "2026-10-01", "itemId": "e1", "amount": 40, "paymentMode": "Cash"}]
    st["donations"] = [{"id": "d1", "date": "2026-12-02", "typeId": "t1", "amount": 10, "paymentMode": "Cash"}]
    return app.normalize_state(st)


def names(groups):
    return [it["name"] for g in groups for it in g["items"]]


# ---- the numbers behind the on-screen pivots -------------------------------------------

def test_pivot_block_leaves_out_zero_value_items_and_unused_masters():
    app, _ = load_app()
    block = app.pivot_block(book(app), "2026-10-01", "2026-10-31")
    assert sorted(names(block["incomePages"])) == ["Archana", "Bankonly"]      # not Free (0), not Unused
    assert names(block["expensePages"]) == ["Oil"]                              # not Idle
    assert block["income"] == 130 and block["expense"] == 40


def test_period_with_no_transactions_still_has_opening_and_closing_for_every_account():
    app, _ = load_app()
    block = app.pivot_block(book(app), "2026-11-01", "2026-11-30")
    assert block["incomePages"] == [] and block["expensePages"] == []
    assert {a["id"] for a in block["openingList"]} >= {"cash", "bank"}
    assert {a["id"] for a in block["closingList"]} >= {"cash", "bank"}
    assert block["openingList"] == [{**a} for a in block["openingList"]]
    assert [a["amount"] for a in block["openingList"]] == [a["amount"] for a in block["closingList"]]
    assert block["openingTotal"] == block["closingTotal"] == 100 + 1000 + 30 - 40 + 30 + 70   # all of October


def test_zero_check_ignores_float_residue_but_keeps_negative_values():
    app, _ = load_app()
    st = book(app)
    st["orders"] = [
        {"id": "r1", "date": "2026-10-03", "poojaId": "p1", "amount": 0.1, "paymentMode": "Cash"},
        {"id": "r2", "date": "2026-10-03", "poojaId": "p1", "amount": 0.2, "paymentMode": "Cash"},
        {"id": "r3", "date": "2026-10-03", "poojaId": "p1", "amount": -0.3, "paymentMode": "Cash"},   # sums to 5.5e-17
        {"id": "r4", "date": "2026-10-03", "poojaId": "p4", "amount": -20, "paymentMode": "Cash"},   # a real reversal
    ]
    block = app.pivot_block(st, "2026-10-03", "2026-10-03")
    assert names(block["incomePages"]) == ["Bankonly"]
    assert block["incomePages"][0]["items"][0]["amount"] == -20


def test_pivot_payload_has_no_zero_value_items_in_year_month_or_day_blocks():
    app, _ = load_app()
    pv = app.pivot_payload(book(app))
    blocks = [pv["yearBlock"]]
    for mb in pv["monthBlocks"].values():
        blocks.append(mb)
        blocks.extend(mb["days"].values())
    assert blocks
    for b in blocks:
        for it in [it for g in b["incomePages"] + b["expensePages"] for it in g["items"]]:
            assert round(it["amount"], 2) != 0, it


# ---- the Excel export (Period summary, month sheets) and Print ------------------------

# Columns: name, cash count, cash amount, bank count, bank amount, total count, total amount.
def item_lines(ws, base):
    """(name, count, amount) of the item rows that have a value under the account starting at column base."""
    return [(r[0], r[base], r[base + 1]) for r in ws.iter_rows(values_only=True)
            if len(r) > base + 1 and r[0] not in ("Total income", "Total expenses") and isinstance(r[base], (int, float))]


CASH, BANK = 1, 3


def test_export_never_lists_a_zero_value_item():
    app, _ = load_app()
    wb = _wb(app, book(app))
    for title in ("Period summary", "Oct-26", "Nov-26", "Dec-26"):
        ws = wb[title]
        for base in (CASH, BANK):
            for label, _count, amount in item_lines(ws, base):
                assert amount != 0, (title, label)
                assert label not in ("Unused", "Free", "Idle"), (title, label)


def test_export_each_account_column_has_only_its_own_values_and_keeps_totals():
    app, _ = load_app()
    ws = _wb(app, book(app))["Oct-26"]
    cash = [x[0] for x in item_lines(ws, CASH)]
    bank = [x[0] for x in item_lines(ws, BANK)]
    assert "Bankonly" in bank and "Bankonly" not in cash        # paid only by UPI: blank in the cash columns
    assert "Archana" in cash and "Archana" in bank
    rows = [tuple(r) for r in ws.iter_rows(values_only=True)]
    opening = next(r for r in rows if r[0] == "Opening")
    assert opening[2] == 100 and opening[4] == 1000
    assert any(r[0] == "Closing" for r in rows)
    assert any(r[0] == "Total income" for r in rows) and any(r[0] == "Total expenses" for r in rows)


def test_export_month_without_entries_keeps_opening_closing_and_totals():
    app, _ = load_app()
    st = book(app)
    cash, bank = app.opening_at(st, "2026-11-01")
    ws = _wb(app, st)["Nov-26"]
    rows = [tuple(r) for r in ws.iter_rows(values_only=True)]
    assert item_lines(ws, CASH) == [] and item_lines(ws, BANK) == []
    for title in ("Opening", "Closing"):
        line = next(r for r in rows if r[0] == title)
        assert line[2] == cash and line[4] == bank and line[6] == cash + bank
    assert sum(1 for r in rows if r[0] in ("Total income", "Total expenses")) == 2


def test_print_pivot_leaves_other_accounts_blank():
    import io

    import openpyxl
    app, _ = load_app()
    raw = app.account_pivot_workbook(book(app), {
        "sheet": "Pivots", "title": "Pivots", "layout": "accounts",
        "blocks": [{"caption": "Oct-26", "from": "2026-10-01", "to": "2026-10-31"},
                   {"caption": "Nov-26", "from": "2026-11-01", "to": "2026-11-30"}],
    })
    ws = openpyxl.load_workbook(io.BytesIO(raw)).active
    cash = [x[0] for x in item_lines(ws, CASH)]
    bank = [x[0] for x in item_lines(ws, BANK)]
    assert "Bankonly" in bank and "Bankonly" not in cash
    assert not {"Unused", "Free", "Idle"} & set(cash + bank)
    rows = [tuple(r) for r in ws.iter_rows(values_only=True)]
    assert sum(1 for r in rows if r[0] == "Opening") == 2 and sum(1 for r in rows if r[0] == "Closing") == 2


# ---- the save reply stays lean ----------------------------------------------------------

def test_put_state_reply_is_lean_and_the_save_is_complete(store_env):
    app = store_env.app
    store_env.store().replace_all(book(app))
    httpd = serve(app)
    try:
        c = Client()
        code, got = c.get("/api/state")
        assert code == 200 and "pivots" in got                      # the GET still carries the pivots
        st = got["state"]
        st["orders"].append({"id": "tnew1", "date": "2026-10-05", "poojaId": "p1", "amount": 30,
                             "paymentMode": "Cash", "name": "New devotee"})
        code, reply = c.put("/api/state", {"state": st})
        assert code == 200 and reply["ok"]
        assert "pivots" not in reply                                  # computing them on every save was the slow part
        assert reply["ids"] and reply["receipts"] and reply["state"]["orders"]
        saved = next(o for o in c.get("/api/state")[1]["state"]["orders"] if o.get("name") == "New devotee")
        assert saved["receiptNo"] and saved["amount"] == 30
        assert reply["ids"]["tnew1"] == saved["id"]                    # the page remaps the temporary id from this
    finally:
        httpd.shutdown()
        httpd.server_close()
