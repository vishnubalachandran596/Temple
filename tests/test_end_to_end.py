"""One walk through the live API: books, every sheet, close and reopen, export and print.

This is the check that used to be missing. A download that sends Content-Disposition,
a cached export that keeps yesterday's file name, a Transactions sheet, or a row
that disappears after the app closes fails here.
"""
from __future__ import annotations

import io
import json
import re
import time
import urllib.request
from datetime import datetime
from pathlib import Path

import openpyxl

from store_helpers import Client, serve

PORT = 8811


def _raw(method, path, body=None, content_type="application/json"):
    data = body if isinstance(body, bytes) else (None if body is None else json.dumps(body).encode())
    headers = {}
    if data is not None and content_type:
        headers["Content-Type"] = content_type
    req = urllib.request.Request(f"http://127.0.0.1:{PORT}" + path, data=data, method=method, headers=headers)
    with urllib.request.urlopen(req, timeout=60) as resp:
        return resp.status, dict(resp.headers), resp.read()


def _post_file(path, filename, payload: bytes):
    boundary = "----temple-e2e"
    head = (
        f"--{boundary}\r\n"
        f'Content-Disposition: form-data; name="file"; filename="{filename}"\r\n'
        "Content-Type: application/vnd.openxmlformats-officedocument.spreadsheetml.sheet\r\n\r\n"
    ).encode()
    body = head + payload + f"\r\n--{boundary}--\r\n".encode()
    return _raw("POST", path, body, f"multipart/form-data; boundary={boundary}")


def _stamp_ok(name: str, prefix: str) -> None:
    m = re.fullmatch(re.escape(prefix) + r"(\d{8})_(\d{6})\.xlsx", name or "")
    assert m, name
    stamp = datetime.strptime(m.group(1) + m.group(2), "%Y%m%d%H%M%S")
    assert abs((datetime.now() - stamp).total_seconds()) < 20, name


def _no_download_header(headers: dict) -> None:
    joined = " ".join(f"{k}: {v}" for k, v in headers.items())
    assert "Content-Disposition" not in joined, joined
    assert headers.get("X-Filename") or headers.get("x-filename")


def _filename(headers: dict) -> str:
    return headers.get("X-Filename") or headers.get("x-filename") or ""


def _grid(ws):
    return [list(r) for r in ws.iter_rows(values_only=True)]


def _table(ws):
    rows = _grid(ws)
    head = list(rows[0])
    return [dict(zip(head, r)) for r in rows[1:] if any(c is not None for c in r)]


def _assert_tabs(names, export: bool) -> None:
    assert "Transactions" not in names, names

    def before(a, b):
        assert names.index(a) < names.index(b), names

    before("Settings", "Accounts")
    before("Accounts", "PaymentMethods")
    before("PaymentMethods", "Pages")
    before("Pages", "Poojas")
    before("Poojas", "ExpenseItems")
    before("ExpenseItems", "DonationTypes")
    before("DonationTypes", "VazhiItems")
    before("VazhiItems", "Orders")
    before("Orders", "Donations")
    before("Donations", "Expenses")
    before("Expenses", "Vazhi")
    before("Vazhi", "Pivots")
    if export:
        before("Pivots", "Period summary")
        months = names[names.index("Period summary") + 1:]
        assert months == ["Apr-26", "May-26", "Jun-26", "Jul-26"], months
    else:
        assert "Period summary" not in names


def test_books_survive_close_and_export_and_print_keep_their_contract(store_env):
    app = store_env.app
    js = (app.web_dir() / "app.js").read_text(encoding="utf-8")
    html = (app.web_dir() / "index.html").read_text(encoding="utf-8")
    assert "X-Filename" in js and "save_copy" in js and "rebuildFocused: true" in js
    assert "app.js?v=" in html

    app.STORE = app.Store()
    httpd = serve(app, PORT)
    c = Client(PORT)
    try:
        code, boot = c.get("/api/bootstrap")
        assert code == 200 and boot["setup"] is True

        code, created = c.post("/api/create")
        assert code == 200 and created["state"]["orders"] == []

        code, _ = c.post("/api/ops", {"ops": [
            {"op": "settings", "fields": {
                "templeName": "Chittaloor Temple",
                "dateFrom": "2026-04-01", "dateTo": "2027-03-31", "fyStart": "2026-04-01",
                "openingCash": 100, "openingBank": 50,
            }},
            {"op": "insert", "kind": "poojas", "tmp": "arch",
             "row": {"name": "Archana", "price": 30, "frequency": "day", "duplicatesAllowed": True}},
            {"op": "insert", "kind": "poojas", "tmp": "month",
             "row": {"name": "Monthly Pooja", "price": 100, "frequency": "month", "duplicatesAllowed": False}},
            {"op": "insert", "kind": "expenseItems", "tmp": "oil",
             "row": {"name": "Oil", "price": 20, "variable": False}},
            {"op": "insert", "kind": "donationTypes", "tmp": "gen", "row": {"name": "General"}},
            {"op": "insert", "kind": "orders", "tmp": "ravi",
             "row": {"date": "2026-05-01", "poojaId": "arch", "paymentMode": "Cash", "name": "Ravi"}},
            {"op": "insert", "kind": "orders", "tmp": "m1",
             "row": {"date": "2026-07-01", "poojaId": "month", "paymentMode": "Cash", "name": "One"}},
            {"op": "insert", "kind": "orders", "tmp": "m2",
             "row": {"date": "2026-07-15", "poojaId": "month", "paymentMode": "Cash", "name": "Two"}},
            {"op": "insert", "kind": "orders", "tmp": "old",
             "row": {"date": "2025-12-01", "poojaId": "arch", "paymentMode": "Cash", "name": "Old"}},
            {"op": "insert", "kind": "orders", "tmp": "half",
             "row": {"date": "2026-05-03", "name": "Half"}},
            {"op": "insert", "kind": "donations", "tmp": "donor",
             "row": {"date": "2026-06-02", "typeId": "gen", "paymentMode": "Cash", "amount": 75, "name": "Donor"}},
            {"op": "insert", "kind": "expenses", "tmp": "vendor",
             "row": {"date": "2026-06-03", "itemId": "oil", "paymentMode": "Cash", "person": "Vendor", "remarks": "stock"}},
        ]})
        assert code == 200, _
        assert c.post("/api/ops", {"ops": [
            {"op": "insert", "kind": "poojas", "row": {"name": "Archana", "price": 1, "frequency": "day"}},
        ]})[0] == 400

        clash_code, clash = c.get("/api/export")
        assert clash_code == 400 and "already booked" in clash["error"]

        code, state = c.get("/api/state")
        assert code == 200
        st = state["state"]
        ids = {o["name"]: o["id"] for o in st["orders"]}
        assert c.post("/api/ops", {"ops": [{"op": "delete", "kind": "orders", "id": ids["Two"]}]})[0] == 200

        arch = next(p["id"] for p in st["poojas"] if p["name"] == "Archana")
        assert c.post("/api/ops", {"ops": [
            {"op": "update", "kind": "poojas", "id": arch, "fields": {"price": 60}},
        ]})[0] == 200
        dry = c.post("/api/apply", {"kind": "pooja", "id": arch, "dateFrom": "2026-04-01",
                                    "dateTo": "2027-03-31", "dryRun": True})
        assert dry[0] == 200 and dry[1]["dryRun"] and dry[1]["count"] >= 1
        applied = c.post("/api/apply", {"kind": "pooja", "id": arch, "dateFrom": "2026-04-01",
                                        "dateTo": "2027-03-31", "dryRun": False, "overwriteOverridden": False})
        assert applied[0] == 200 and not applied[1]["dryRun"]

        code, state = c.get("/api/state")
        st = state["state"]
        st["accounts"] = list(st["accounts"]) + [{"id": "savings", "name": "Savings"}]
        st["paymentMethods"] = list(st["paymentMethods"]) + [
            {"id": "NEFT", "name": "NEFT", "accountId": "savings"}]
        st["pages"] = list(st["pages"]) + [
            {"id": "donationTypes", "name": "Donation types", "kind": "incomeItems", "sheet": "DonationTypes"},
            {"id": "donations", "name": "Donations", "kind": "incomeEntries", "sheet": "Donations",
             "sourcePageId": "donationTypes"},
            {"id": "vazhiItems", "name": "Vazhipadu items", "kind": "incomeItems", "sheet": "VazhiItems"},
            {"id": "vazhi", "name": "Vazhipadu", "kind": "incomeEntries", "sheet": "Vazhi",
             "sourcePageId": "vazhiItems"},
        ]
        st["rows"] = {
            "vazhiItems": [{"id": "vi1", "name": "Thali", "price": 10}],
            "vazhi": [{"id": "ve1", "date": "2026-05-02", "itemId": "vi1", "amount": 30,
                       "paymentMode": "Cash", "name": "VazhiSeen"}],
        }
        code, put = c.put("/api/state", {"state": st})
        assert code == 200 and put["ok"], put
        ravi = next(o["id"] for o in put["state"]["orders"] if o.get("name") == "Ravi")
        assert c.post("/api/ops", {"ops": [
            {"op": "update", "kind": "orders", "id": ravi, "fields": {"paymentMode": "NEFT"}},
        ]})[0] == 200

        code, state = c.get("/api/state")
        st = state["state"]
        assert st["settings"]["templeName"] == "Chittaloor Temple"
        assert any(o.get("name") == "Donor" and o.get("amount") == 75 for o in st["donations"])
        assert any(e.get("person") == "Vendor" for e in st["expenses"])
        assert any(o.get("name") == "Half" and o.get("draft") for o in st["orders"])
        assert any(o.get("name") == "Old" for o in st["orders"])
        assert any(p.get("name") == "Vazhipadu" for p in st["pages"])
        vazhi_id = next(p["id"] for p in st["pages"] if p["name"] == "Vazhipadu")
        assert any(r.get("name") == "VazhiSeen" for r in st["rows"][vazhi_id])
        year = state["pivots"]["yearBlock"]
        closing = {a["id"]: a["amount"] for a in year["closingList"]}
        assert closing["cash"] == 285
        assert closing["bank"] == 50
        assert closing["savings"] == 60
        assert "Donations" in {g["name"] for g in year["incomePages"]}

        # Close writes the reference workbook and the database, the same path as Quit.
        app._final_flush()
        op = app.operating_path()
        assert op.is_file()
        op_book = openpyxl.load_workbook(op, read_only=True)
        _assert_tabs(op_book.sheetnames, export=False)
        op_book.close()

        app.STATE = None
        app.STORE = app.Store()
        app.STORE.start(background=False)
        code, state = c.get("/api/state")
        assert code == 200, state
        st = state["state"]
        assert st["settings"]["templeName"] == "Chittaloor Temple"
        assert st["settings"]["openingCash"] == 100 and st["settings"]["openingBank"] == 50
        assert {o.get("name") for o in st["orders"]} >= {"Ravi", "One", "Old", "Half"}
        assert any(o.get("name") == "Donor" for o in st["donations"])
        assert any(e.get("person") == "Vendor" and e.get("amount") == 20 for e in st["expenses"])
        assert any(p.get("name") == "Vazhipadu items" for p in st["pages"])
        vazhi_id = next(p["id"] for p in st["pages"] if p["name"] == "Vazhipadu")
        assert any((r.get("name") == "VazhiSeen") for r in (st.get("rows") or {}).get(vazhi_id) or [])
        assert next(a["name"] for a in st["accounts"] if a["id"] == "savings") == "Savings"

        status, headers, raw = _raw("GET", "/api/export")
        assert status == 200 and raw[:2] == b"PK"
        _no_download_header(headers)
        name = _filename(headers)
        _stamp_ok(name, "Temple_Export_")
        assert b"TransactionsData" not in raw and b"DayBookPivot" not in raw
        latest = app.data_dir() / "exports" / "Temple_Export_latest.xlsx"
        assert latest.is_file() and latest.read_bytes() == raw
        assert not (app.data_dir() / "exports" / name).exists()
        wb = openpyxl.load_workbook(io.BytesIO(raw), read_only=True)
        _assert_tabs(wb.sheetnames, export=True)
        orders = _table(wb["Orders"])
        assert {r["name"] for r in orders} == {"Ravi", "One"}
        assert next(r for r in orders if r["name"] == "Ravi")["Account"] == "Savings"
        assert _table(wb["Donations"])[0]["name"] == "Donor"
        assert _table(wb["Expenses"])[0]["person"] == "Vendor"
        assert _table(wb["Vazhi"])[0]["name"] == "VazhiSeen"
        summary = _grid(wb["Period summary"])
        head = next(r for r in summary if r[0] == "Item name")
        close = next(r for r in summary if r[0] == "Closing")
        assert close[head.index("Cash amount")] == 285 and close[head.index("Bank amount")] == 50
        wb.close()

        # Replace the stored export with a different workbook. The next export must
        # build again from the books, not return that file.
        folder = app.data_dir() / "exports"
        junk = openpyxl.Workbook()
        junk.active.title = "Transactions"
        poison_buf = io.BytesIO()
        junk.save(poison_buf)
        junk.close()
        poison = poison_buf.getvalue()
        latest.write_bytes(poison)
        time.sleep(1.1)
        status, headers, again = _raw("GET", "/api/export")
        assert status == 200 and again != poison and b"Transactions" not in again[:200]
        name2 = _filename(headers)
        _stamp_ok(name2, "Temple_Export_")
        assert name2 != name
        assert latest.read_bytes() == again
        assert (folder / "Temple_Export_backup.xlsx").read_bytes() == poison
        wb = openpyxl.load_workbook(io.BytesIO(again), read_only=True)
        assert "Transactions" not in wb.sheetnames
        wb.close()

        # A real change keeps the previous workbook as a backup and replaces the current one.
        assert c.post("/api/ops", {"ops": [
            {"op": "settings", "fields": {"templeName": "Chittaloor Temple Backup"}},
        ]})[0] == 200
        time.sleep(1.1)
        status, headers, third = _raw("GET", "/api/export")
        assert status == 200 and third != again
        _stamp_ok(_filename(headers), "Temple_Export_")
        assert sorted(p.name for p in folder.glob("Temple_Export_*.xlsx")) == [
            "Temple_Export_backup.xlsx", "Temple_Export_backup_2.xlsx", "Temple_Export_latest.xlsx"]
        assert (folder / "Temple_Export_latest.xlsx").read_bytes() == third
        assert (folder / "Temple_Export_backup.xlsx").read_bytes() == again

        status, headers, printed = _raw("POST", "/api/print-excel", {
            "sheet": "Donations", "title": "Donations",
            "headers": ["Name", "Amount"],
            "rows": [["Donor", "75"]],
            "numCols": [1],
            "totals": ["Total", 75],
        })
        assert status == 200 and printed[:2] == b"PK"
        _no_download_header(headers)
        pname = _filename(headers)
        _stamp_ok(pname, "Temple_Donations_")
        assert (app.data_dir() / "exports" / pname).is_file()
        pws = openpyxl.load_workbook(io.BytesIO(printed)).active
        assert pws.title == "Donations"
        vals = [c.value for row in pws.iter_rows() for c in row]
        assert "Donor" in vals and 75 in vals and "Total" in vals
        # A print file already on disk must not be returned on the next print.
        (folder / pname).write_bytes(poison)
        time.sleep(1.1)
        status, headers, printed2 = _raw("POST", "/api/print-excel", {
            "sheet": "Donations", "title": "Donations",
            "headers": ["Name", "Amount"],
            "rows": [["Donor", "75"]],
            "numCols": [1],
            "totals": ["Total", 75],
        })
        assert status == 200 and printed2 != poison and printed2[:2] == b"PK"
        pname2 = _filename(headers)
        _stamp_ok(pname2, "Temple_Donations_")
        assert pname2 != pname
        assert (folder / pname2).read_bytes() == printed2
        vals2 = [c.value for row in openpyxl.load_workbook(io.BytesIO(printed2)).active.iter_rows() for c in row]
        assert "Donor" in vals2 and 75 in vals2 and "Total" in vals2

        other = json.loads(json.dumps(app.STATE))
        other["orders"] = []
        other["expenses"] = []
        other["rows"] = {}
        other["donationTypes"].append({"id": "ann", "name": "Annadanam", "nameMl": ""})
        other["donations"] = [{
            "id": "extra", "date": "2026-06-04", "typeId": "ann", "amount": 40,
            "name": "Guest", "paymentMode": "Cash",
        }]
        packed = app.save_xlsx_bytes(app.build_workbook(app.normalize_state(other)), "en")
        code, ch, merged = _post_file("/api/combine", "other.xlsx", packed)
        body = json.loads(merged.decode())
        assert code == 200 and body.get("ok"), body
        assert any(d.get("name") == "Guest" for d in body["state"]["donations"])
        assert any(d.get("name") == "Donor" for d in body["state"]["donations"])

        # Import the exported workbook back. Open uses the same path.
        code, ch, imported = _post_file("/api/import", "brought-back.xlsx", third)
        back = json.loads(imported.decode())
        assert code == 200 and back.get("ok"), back
        st = back["state"]
        assert st["settings"]["templeName"] == "Chittaloor Temple Backup"
        assert st["settings"]["openingCash"] == 100 and st["settings"]["openingBank"] == 50
        assert {o.get("name") for o in st["orders"]} >= {"Ravi", "One"}
        assert any(d.get("name") == "Donor" for d in st["donations"])
        assert not any(d.get("name") == "Guest" for d in st["donations"])
        assert any(e.get("person") == "Vendor" and e.get("amount") == 20 for e in st["expenses"])
        vazhi_id = next(p["id"] for p in st["pages"] if p["name"] == "Vazhipadu")
        assert any(r.get("name") == "VazhiSeen" for r in (st.get("rows") or {}).get(vazhi_id) or [])
        assert next(a["name"] for a in st["accounts"] if a["id"] == "savings") == "Savings"
    finally:
        httpd.shutdown()
        httpd.server_close()
