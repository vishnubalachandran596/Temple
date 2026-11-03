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
    assert [p["id"] for p in s["pages"]][:6] == [
        "poojas", "expenseItems", "donationTypes", "orders", "donations", "expenses"]
    assert "vazhipadu" in [p["id"] for p in s["pages"]]
    assert {a["id"] for a in s["accounts"]} == {"cash", "bank", "savings"}
    assert next(m for m in s["paymentMethods"] if m["id"] == "NEFT")["accountId"] == "savings"
    assert s["orders"][0]["quantity"] == 2.0
    # custom entry quantity filled from amount / price (30 / 10 = 3)
    assert s["rows"]["vazhipadu"][0]["quantity"] == 3.0


# ---- round-trips through SQLite --------------------------------------------

def test_pages_accounts_quantity_persist_through_store(store_env):
    app = store_env.app
    st = store_env.store()
    st.replace_all(_priced_state(app))      # replace_all reloads STATE from the DB
    S = app.STATE
    assert "vazhipadu" in [p["id"] for p in S["pages"]]
    assert {a["id"] for a in S["accounts"]} == {"cash", "bank", "savings"}
    assert next(m for m in S["paymentMethods"] if m["id"] == "NEFT")["accountId"] == "savings"
    assert S["orders"][0]["quantity"] == 2.0            # stored in the row "extra" blob
    assert S["rows"]["vazhipadu"][0]["amount"] == 30
    assert S["rows"]["vazhipaduItems"][0]["name"] == "Thali"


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
    assert {"Orders", "Donations", "Vazhipadu"} <= names
    vazhi = next(g for g in year["incomePages"] if g["name"] == "Vazhipadu")
    assert vazhi["amount"] == 30 and vazhi["items"][0]["name"] == "Thali"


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
    app.save_license(store_env.signer.key(app.device_hash()))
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
