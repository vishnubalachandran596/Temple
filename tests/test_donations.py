"""Donations: any amount, name / nakshathra optional, counted in balances, receipts and Excel."""
import io
import zipfile

from licence_helpers import Signer, load_app


def books(app):
    st = app.seed_state()
    st["poojas"] = [{"id": "p1", "name": "Archana", "price": 30, "frequency": "day",
                     "variable": False, "duplicatesAllowed": True}]
    st["settings"].update(dateFrom="2026-04-01", dateTo="2027-03-31", fyStart="2026-04-01",
                          openingCash=100, openingBank=1000)
    st["orders"] = [{"id": "o1", "date": "2026-10-01", "poojaId": "p1", "amount": 30, "paymentMode": "Cash"}]
    st["donationTypes"] = [{"id": "t1", "name": "General", "nameMl": "ജനറൽ"}]
    st["donations"] = [
        {"id": "d1", "date": "2026-10-02", "amount": 500, "paymentMode": "UPI", "typeId": "t1"},
        {"id": "d2", "date": "2026-10-03", "amount": 75.5, "paymentMode": "Cash", "typeId": "t1", "name": "Meera",
         "nakshathra": "Rohini", "remarks": "lamp"},
    ]
    return app.normalize_state(st)


def test_name_and_nakshathra_are_optional():
    app, _ = load_app(Signer())
    st = books(app)
    assert app.validate_orders(st) is None
    assert st["donations"][0]["name"] == "" and st["donations"][0]["nakshathra"] == ""


def test_donation_needs_a_date():
    app, _ = load_app(Signer())
    st = books(app)
    st["donations"][0]["date"] = ""
    assert "donation" in app.validate_orders(st).lower()


def test_balances_include_donations_by_channel():
    app, _ = load_app(Signer())
    st = books(app)
    box = app.period_boxes(st)
    assert box["income"] == 30 + 500 + 75.5
    assert box["closingCash"] == 100 + 30 + 75.5      # cash orders + cash donation
    assert box["closingBank"] == 1000 + 500            # UPI donation is a bank channel
    cash, bank = app.opening_at(st, "2026-10-04")
    assert (cash, bank) == (205.5, 1500)


def test_receipts_share_one_series():
    app, _ = load_app(Signer())
    st = books(app)
    app.assign_receipts(st)
    nos = [st["orders"][0]["receiptNo"]] + [d["receiptNo"] for d in st["donations"]]
    assert sorted(nos) == [1, 2, 3] and st["settings"]["nextReceipt"] == 4


def test_excel_roundtrip_and_pivot_source(tmp_path):
    app, _ = load_app(Signer())
    st = books(app)
    app.assign_receipts(st)
    data = app.save_xlsx_bytes(app.build_workbook(st), "en")
    names = zipfile.ZipFile(io.BytesIO(data)).namelist()
    assert any(n.startswith("xl/pivotTables/") for n in names)
    f = tmp_path / "b.xlsx"
    f.write_bytes(data)
    back = app.parse_workbook(f)
    assert [(d["amount"], d["paymentMode"], d["name"]) for d in back["donations"]] == [(500.0, "UPI", ""), (75.5, "Cash", "Meera")]
    assert app.period_boxes(back)["income"] == app.period_boxes(st)["income"]


def test_combine_adds_donations_with_new_ids():
    app, _ = load_app(Signer())
    st = books(app)
    merged, summary = app.merge_states(st, books(app))
    assert summary["donations"] == 2 and len(merged["donations"]) == 4
    assert len({d["id"] for d in merged["donations"]}) == 4


def typed_books(app):
    st = books(app)
    st["donationTypes"] = [
        {"id": "t2", "name": "Temple renovation"},
        {"id": "t1", "name": "Annadanam"},
        {"id": "t3", "name": "General"},
    ]
    st["donations"][0]["typeId"] = "t1"
    st["donations"][1]["typeId"] = "t2"
    return app.normalize_state(st)


def test_donation_types_sorted_alphabetically_and_unique():
    app, _ = load_app(Signer())
    st = typed_books(app)
    assert [t["name"] for t in st["donationTypes"]] == ["Annadanam", "General", "Temple renovation"]
    st["donationTypes"].append({"id": "t9", "name": "annadanam"})
    assert "unique" in app.validate_orders(st)


def test_old_books_without_types_still_load():
    app, _ = load_app(Signer())
    st = app.normalize_state({"settings": {}, "donations": [{"id": "d", "date": "2026-10-01", "amount": 5}]})
    assert st["donationTypes"] == [] and st["donations"][0]["typeId"] == ""


def test_type_survives_excel_roundtrip_and_combine(tmp_path):
    app, _ = load_app(Signer())
    st = typed_books(app)
    app.assign_receipts(st)
    f = tmp_path / "t.xlsx"
    f.write_bytes(app.save_xlsx_bytes(app.build_workbook(st), "en"))
    back = app.parse_workbook(f)
    assert [t["name"] for t in back["donationTypes"]] == ["Annadanam", "General", "Temple renovation"]
    by_id = {t["id"]: t["name"] for t in back["donationTypes"]}
    assert [by_id.get(d["typeId"]) for d in back["donations"]] == ["Annadanam", "Temple renovation"]
    other = typed_books(app)
    other["donationTypes"].append({"id": "t7", "name": "Gold plating"})
    other["donations"][0]["typeId"] = "t7"
    merged, summary = app.merge_states(st, other)
    assert summary["newDonationTypes"] == 1
    names = {t["id"]: t["name"] for t in merged["donationTypes"]}
    assert sorted(names[d["typeId"]] for d in merged["donations"]) == [
        "Annadanam", "Gold plating", "Temple renovation", "Temple renovation"]


def test_donation_needs_a_type():
    app, _ = load_app(Signer())
    st = books(app)
    st["donations"][0]["typeId"] = ""
    assert "type" in app.validate_orders(st).lower()


def test_donations_without_a_type_get_general():
    app, _ = load_app(Signer())
    st = app.seed_state()
    st["donations"] = [{"id": "d1", "date": "2026-10-02", "amount": 5, "paymentMode": "Cash"},
                       {"id": "d2", "date": "2026-10-03", "amount": 6, "paymentMode": "Cash", "typeName": "Temple fund"}]
    st = app.normalize_state(st)
    assert app.ensure_donation_types(st) is True
    gen = [t for t in st["donationTypes"] if t["name"] == "General"]
    assert len(gen) == 1 and gen[0]["nameMl"]
    assert st["donations"][0]["typeId"] == gen[0]["id"] and st["donations"][0]["typeName"] == "General"
    assert st["donations"][1]["typeId"] == "" and st["donations"][1]["typeName"] == "Temple fund"   # has its own name
    assert app.ensure_donation_types(st) is False


def test_print_workbook_bytes_roundtrip():
    import io as _io
    from openpyxl import load_workbook
    app, _ = load_app(Signer())
    raw = app.print_workbook_bytes({"title": "Orders · 5 Oct 2026", "subtitle": "Temple", "sheet": "Orders",
                                    "tables": [{"headers": ["Date", "Name", "Amount"],
                                                "rows": [["2026-10-05", "രവി", "150"], ["2026-10-05", "Devi", 75.5]],
                                                "numCols": [2], "totals": ["", "Total", 225.5]}]})
    ws = load_workbook(_io.BytesIO(raw)).active
    vals = [[c.value for c in row] for row in ws.iter_rows()]
    assert vals[0][0] == "Orders · 5 Oct 2026"
    assert ["2026-10-05", "രവി", 150.0] in vals
    assert vals[-1][1:] == ["Total", 225.5]
