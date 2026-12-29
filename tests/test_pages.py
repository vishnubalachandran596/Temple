"""Dynamic pages / accounts / payment methods / quantity: persistence through the SQLite store,
account-aware pivots, and the HTTP bootstrap/state payloads."""
from store_helpers import Client, serve


def _priced_state(app):
    """A minimal, fully-controlled book: one order (priced, with quantity, paid to a custom
    account) plus one custom income page with its own item and entry."""
    st = app.seed_state()
    st["settings"].update(templeName="Sree Temple", dateFrom="2026-04-01", dateTo="2027-03-31",
                          fyStart="2026-04-01", openingCash=0, openingBank=0)
    st["poojas"] = [{"id": "p1", "name": "Archana", "nameMl": "", "price": 30, "frequency": "day",
                     "variable": False, "duplicatesAllowed": True}]
    # Custom income page: items + entries.
    st["pages"] = st["pages"] + [
        {"id": "vazhipaduItems", "name": "Vazhipadu items", "kind": "incomeItems", "sheet": "VazhiItems"},
        {"id": "vazhipadu", "name": "Vazhipadu", "kind": "incomeEntries", "sheet": "Vazhi",
         "sourcePageId": "vazhipaduItems"},
    ]
    st["rows"] = {
        "vazhipaduItems": [{"id": "vi1", "name": "Thali", "price": 10}],
        "vazhipadu": [{"id": "ve1", "date": "2026-05-02", "itemId": "vi1", "amount": 30, "paymentMode": "Cash"}],
    }
    st["accounts"] = st["accounts"] + [{"id": "savings", "name": "Savings"}]
    st["paymentMethods"] = st["paymentMethods"] + [{"id": "NEFT", "name": "NEFT", "accountId": "savings"}]
    st["orders"] = [{"id": "o1", "date": "2026-05-01", "poojaId": "p1", "amount": 60, "quantity": 2,
                     "paymentMode": "NEFT", "receiptNo": 1}]
    return app.normalize_state(st)


# ---- normalize_state attaches the layer ------------------------------------

def test_normalize_attaches_pages_accounts_methods_and_quantity(store_env):
    app = store_env.app
    s = _priced_state(app)
    assert [p["id"] for p in s["pages"]][:4] == [
        "poojas", "expenseItems", "orders", "expenses"]
    assert "donationTypes" not in [p["id"] for p in s["pages"]]
    items = next(p for p in s["pages"] if p["name"] == "Vazhipadu items")
    entry = next(p for p in s["pages"] if p["name"] == "Vazhipadu")
    assert items["id"] == "vazhipaduItems" and entry["id"] == "vazhipadu"
    assert entry["sourcePageId"] == "vazhipaduItems"
    assert s["rows"][items["id"]][0]["id"] == "1"
    assert s["rows"][entry["id"]][0]["itemId"] == "1"
    assert {a["id"] for a in s["accounts"]} == {"cash", "bank", "savings"}
    assert next(m for m in s["paymentMethods"] if m["id"] == "NEFT")["accountId"] == "savings"
    assert s["orders"][0]["quantity"] == 2.0
    # custom entry quantity filled from amount / price (30 / 10 = 3)
    assert s["rows"][entry["id"]][0]["quantity"] == 3.0


# ---- round-trips through SQLite --------------------------------------------

def test_pages_accounts_quantity_persist_through_store(store_env):
    app = store_env.app
    st = store_env.store()
    st.replace_all(_priced_state(app))      # replace_all reloads STATE from the DB
    S = app.STATE
    entry = next(p for p in S["pages"] if p["name"] == "Vazhipadu")
    items = next(p for p in S["pages"] if p["name"] == "Vazhipadu items")
    assert entry["id"] == "vazhipadu" and items["id"] == "vazhipaduItems"
    assert {a["id"] for a in S["accounts"]} == {"cash", "bank", "savings"}
    assert next(m for m in S["paymentMethods"] if m["id"] == "NEFT")["accountId"] == "savings"
    assert S["orders"][0]["quantity"] == 2.0            # stored in the row "extra" blob
    assert S["rows"][entry["id"]][0]["amount"] == 30
    assert S["rows"][items["id"]][0]["name"] == "Thali"


def test_account_aware_pivot_posts_by_payment_method(store_env):
    app = store_env.app
    st = store_env.store()
    st.replace_all(_priced_state(app))
    year = app.pivot_payload(app.STATE)["yearBlock"]
    closing = {a["name"]: a["amount"] for a in year["closingList"]}
    # NEFT -> Savings: the 60 order lands in Savings, the 30 Vazhipadu entry in Cash.
    assert closing["Savings"] == 60
    assert closing["Cash"] == 30
    assert closing["Bank"] == 0
    names = {g["name"] for g in year["incomePages"]}
    assert {"Orders", "Vazhipadu"} <= names
    vazhi = next(g for g in year["incomePages"] if g["name"] == "Vazhipadu")
    assert vazhi["amount"] == 30 and vazhi["items"][0]["name"] == "Thali"


def test_custom_account_opening_survives_and_stays_off_bank(store_env):
    app = store_env.app
    s = _priced_state(app)
    s["settings"]["periodOpenings"] = {"2026-04-01": {"cash": 10, "bank": 20, "savings": 500}}
    entry = next(p for p in s["pages"] if p["name"] == "Vazhipadu")
    s["rows"][entry["id"]][0]["paymentMode"] = "NEFT"
    s = app.normalize_state(s)
    assert s["settings"]["periodOpenings"]["2026-04-01"]["savings"] == 500.0
    # Name or id both resolve onto the account; an unknown mode still defaults to Bank.
    assert app.resolve_account_id("Savings", s["accounts"]) == "savings"
    assert app.account_id_for_payment(s, "NEFT") == "savings"
    box = app.period_boxes(s)
    assert box["closingCash"] == 10
    assert box["closingBank"] == 20
    assert app.opening_at(s, "2026-05-03") == (10, 20)
    year = app.pivot_block(s, "2026-04-01", "2027-03-31")
    closing = {a["id"]: a["amount"] for a in year["closingList"]}
    assert closing["savings"] == 500 + 60 + 30
    assert closing["bank"] == 20
    assert closing["cash"] == 10


def test_quantity_blank_when_price_zero(store_env):
    app = store_env.app
    st = app.seed_state()
    st["poojas"] = [{"id": "p0", "name": "Special", "nameMl": "", "price": 0, "frequency": "one",
                     "variable": True, "duplicatesAllowed": True}]
    st["orders"] = [{"id": "o1", "date": "2026-05-01", "poojaId": "p0", "amount": 50, "paymentMode": "Cash"}]
    s = app.normalize_state(st)
    assert s["orders"][0]["quantity"] == ""             # no price -> no derivable quantity


# ---- HTTP payloads ----------------------------------------------------------

def test_bootstrap_and_state_expose_pages_and_pivots(store_env):
    app = store_env.app
    st = store_env.store()
    st.replace_all(_priced_state(app))
    httpd = serve(app)
    try:
        c = Client()
        code, boot = c.get("/api/bootstrap")
        assert code == 200 and boot["state"] is not None
        assert "vazhipadu" in [p["id"] for p in boot["state"]["pages"]]
        assert boot["pivots"] is not None and "yearBlock" in boot["pivots"]
        assert {a["id"] for a in boot["meta"]["accounts"]} >= {"cash", "bank", "savings"}
        code, got = c.get("/api/state")
        assert code == 200 and got["state"]["orders"][0]["quantity"] == 2.0
        assert "pivots" in got
    finally:
        httpd.shutdown()
        httpd.server_close()


def test_workbook_sheets_follow_pages_and_accounts(store_env, tmp_path):
    import io
    import openpyxl
    app = store_env.app
    st = _priced_state(app)
    bk = app.build_workbook(st, for_export=True)
    titles = [sh.title for sh in bk.sheets]
    assert "Transactions" not in titles
    assert "Vazhi" in titles and "VazhiItems" in titles
    assert "Accounts" in titles and "PaymentMethods" in titles and "Pages" in titles
    # Settings, accounts, payment methods, items, entries, the total pivot, then the month sheets.
    assert titles.index("Settings") < titles.index("Accounts") < titles.index("PaymentMethods")
    assert titles.index("PaymentMethods") < titles.index("Poojas") < titles.index("VazhiItems")
    assert titles.index("VazhiItems") < titles.index("Orders") < titles.index("Vazhi")
    assert titles.index("Vazhi") < titles.index("Pivots") < titles.index("Period summary")
    months = [t for t in titles if titles.index(t) > titles.index("Period summary")]
    assert months and titles.index("Period summary") < titles.index(months[0])
    piv = {pv["name"]: pv for sh in bk.sheets if sh.title == "Pivots" for pv in sh.pivots}
    assert "DayBookPivot" not in piv
    order_filters = [piv["OrdersPivot"]["headers"][i] for i in piv["OrdersPivot"]["pages"]]
    assert order_filters[0] == "poojaName" and "Account" in order_filters and "Payment" in order_filters
    assert any(pv["source"].startswith("Page") for pv in piv.values())
    raw = app.save_xlsx_bytes(bk, "en")
    wb = openpyxl.load_workbook(io.BytesIO(raw))
    orders = list(wb["Orders"].iter_rows(values_only=True))
    ohead = list(orders[0])
    orow = dict(zip(ohead, orders[1]))
    assert orow["Account"] == "Savings" and orow["Payment"] == "NEFT"
    vazhi = list(wb["Vazhi"].iter_rows(values_only=True))
    vrow = dict(zip(list(vazhi[0]), vazhi[1]))
    assert vrow["AccountName"] == "Cash" and vrow["ItemName"] == "Thali"
    accounts = {r[0]: r[1] for r in wb["Accounts"].iter_rows(values_only=True) if r[0] and r[0] != "id"}
    assert accounts["savings"] == "Savings"
    path = tmp_path / "book.xlsx"
    path.write_bytes(raw)
    back = app.parse_workbook(path)
    entry = next(p for p in back["pages"] if p["name"] == "Vazhipadu")
    items = next(p for p in back["pages"] if p["name"] == "Vazhipadu items")
    vhead = [c.value for c in wb["Vazhi"][1]]
    ihead = [c.value for c in wb["VazhiItems"][1]]
    assert "Sl" in vhead and "nameMl" in vhead and "ItemNameMl" in vhead
    assert "nameMl" in ihead and ihead[0] == "Sl"
    assert "nameMl" in [c.value for c in wb["DonationTypes"][1]]
    assert back["rows"][entry["id"]][0]["amount"] == 30
    assert back["rows"][items["id"]][0]["name"] == "Thali"
    assert next(m for m in back["paymentMethods"] if m["id"] == "NEFT")["accountId"] == "savings"
    assert back["orders"][0]["paymentMode"] == "NEFT"


def test_pages_sheet_names_the_real_tabs_and_survives_a_bad_catalogue(store_env, tmp_path):
    """Pages is what import uses to find each sheet. A blank, wrong, or colliding sheet name
    must still point at the tab that was written, and a broken columns cell must not drop the page."""
    import io
    import json
    import openpyxl
    app = store_env.app
    st = _priced_state(app)
    st["pages"] = st["pages"] + [
        {"id": "donationTypes", "name": "Donation types", "kind": "incomeItems", "sheet": "not-a-tab",
         "columns": [{"key": "name", "label": "Name"}]},
        {"id": "donations", "name": "Donations", "kind": "incomeEntries", "sheet": "",
         "sourcePageId": "donationTypes"},
        {"id": "northOrders", "name": "Orders", "kind": "incomeItems", "sheet": "Orders",
         "columns": [{"key": "name", "label": "Name"},
                     {"key": "note", "label": "Note", "locked": False}]},
    ]
    st["rows"]["northOrders"] = [{"id": "1", "name": "Side item", "note": "kept"}]
    st["donationTypes"] = [{"id": "t1", "name": "General"}]
    st["donations"] = [{"id": "d1", "date": "2026-05-03", "typeId": "t1", "amount": 15, "paymentMode": "Cash"}]
    st = app.normalize_state(st)
    raw = app.save_xlsx_bytes(app.build_workbook(st, for_export=True), "en")
    wb = openpyxl.load_workbook(io.BytesIO(raw))
    pages = []
    for row in wb["Pages"].iter_rows(min_row=2, values_only=True):
        if not row or not row[0]:
            continue
        pages.append({"id": row[0], "sheet": row[3], "builtin": row[5], "columns": row[6]})
    by_id = {p["id"]: p for p in pages}
    assert by_id["donationTypes"]["sheet"] == "DonationTypes"
    assert by_id["donations"]["sheet"] == "Donations"
    assert by_id["poojas"]["sheet"] == "Poojas"
    assert by_id["orders"]["sheet"] == "Orders"
    assert int(by_id["donationTypes"]["builtin"]) == 1
    custom = by_id["northOrders"]
    assert custom["sheet"] in wb.sheetnames
    assert custom["sheet"] != "Orders"
    assert len(custom["sheet"]) <= 31
    assert json.loads(custom["columns"])
    # A columns cell Excel could not keep as JSON must not drop the page or its rows' sheet.
    for cell in wb["Pages"][1]:
        if cell.value == "columns":
            col = cell.column
            break
    else:
        col = 7
    for row in wb["Pages"].iter_rows(min_row=2):
        if row[0].value == "northOrders":
            row[col - 1].value = "{not json"
    path = tmp_path / "pages.xlsx"
    wb.save(path)
    back = app.parse_workbook(path)
    again = next(p for p in back["pages"] if p["id"] == "northOrders")
    assert again["sheet"] != "Orders"
    assert back["rows"][again["id"]][0]["name"] == "Side item"
    assert next(p for p in back["pages"] if p["id"] == "donations")["sheet"] == "Donations"
    assert back["donations"][0]["amount"] == 15
