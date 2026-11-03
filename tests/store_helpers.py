"""Builders for the SQLite store tests: legacy-shaped books, a fresh app + data dir, a tiny HTTP client."""
from __future__ import annotations

import json
import threading
import urllib.error
import urllib.request
from pathlib import Path

from licence_helpers import Signer, load_app

PORT = 8801


class Env:
    def __init__(self, app, tmp, signer):
        self.app, self.tmp, self.signer = app, tmp, signer
        self.root = Path(app.data_dir())

    def store(self, start=False):
        st = self.app.Store()
        self.app.STORE = st
        if start:
            st.start(background=False)
        return st


def new_env(monkeypatch) -> Env:
    signer = Signer()
    app, tmp = load_app(signer)
    if not hasattr(app, "_real_schedule_excel_write"):
        app._real_schedule_excel_write = app.schedule_excel_write
    monkeypatch.setattr(app, "schedule_excel_write", lambda: None)
    monkeypatch.setattr(app, "STATE", None)
    monkeypatch.setattr(app, "STORE", None)
    monkeypatch.setattr(app, "_last_excel_write", 0.0)
    monkeypatch.setenv("TEMPLE_LOG_FILE", str(tmp / "temple.log"))
    app._upg(upgrading=False, phase="idle", done=0, total=0, message="", error="", source="none")
    return Env(app, tmp, signer)


def legacy_books(app, n_orders=12, receipts=True) -> dict:
    """Books as 1.1 wrote them: 12-hex string ids, no snapshots."""
    st = app.seed_state()
    st["settings"].update(templeName="Sree Temple", dateFrom="2026-04-01", dateTo="2027-03-31",
                          fyStart="2026-04-01", openingCash=100, openingBank=1000)
    st["poojas"] = [
        {"id": "a1b2c3d4e5f6", "name": "Archana", "nameMl": "", "price": 30, "frequency": "day",
         "variable": False, "duplicatesAllowed": True},
        {"id": "b1b2c3d4e5f6", "name": "Monthly Pooja", "nameMl": "", "price": 120, "frequency": "month",
         "variable": False, "duplicatesAllowed": False},
        {"id": "c1b2c3d4e5f6", "name": "Special", "nameMl": "", "price": 0, "frequency": "one",
         "variable": True, "duplicatesAllowed": True},
    ]
    st["expenseItems"] = [
        {"id": "e1b2c3d4e5f6", "name": "Oil", "nameMl": "", "price": 100, "variable": False},
        {"id": "e2b2c3d4e5f6", "name": "Flowers", "nameMl": "", "price": 50, "variable": True},
    ]
    st["donationTypes"] = [
        {"id": "d1b2c3d4e5f6", "name": "General", "nameMl": ""},
        {"id": "d2b2c3d4e5f6", "name": "Annadanam", "nameMl": ""},
    ]
    pids = [p["id"] for p in st["poojas"]]
    orders = []
    for i in range(n_orders):
        pid = pids[0] if i % 3 else pids[2]
        d = f"2026-05-{1 + i % 27:02d}"
        orders.append({"id": f"{i:012x}", "date": d, "poojaId": pid, "periodStart": d, "periodEnd": d,
                       "amount": 30 if pid == pids[0] else 77.5, "name": f"Devotee {i}", "nakshathra": "Rohini",
                       "paymentMode": "Cash" if i % 2 else "UPI"})
    st["orders"] = orders
    st["donations"] = [{"id": f"d{i:011x}", "date": f"2026-06-{1 + i:02d}", "typeId": "d1b2c3d4e5f6",
                        "amount": 100 + i, "paymentMode": "Cash", "name": f"Donor {i}"} for i in range(max(2, n_orders // 4))]
    st["expenses"] = [{"id": f"f{i:011x}", "date": f"2026-06-{1 + i:02d}", "itemId": "e1b2c3d4e5f6",
                       "amount": 100, "person": f"Vendor {i}", "remarks": "stock", "paymentMode": "Cash"}
                      for i in range(max(2, n_orders // 4))]
    st = app.normalize_state(st)
    if receipts:
        app.assign_receipts(st)
    return st


def write_legacy_files(app, root: Path, state: dict, excel=True, json_file=True) -> None:
    if json_file:
        (root / "state.json").write_text(json.dumps(state, ensure_ascii=False), encoding="utf-8")
    if excel:
        (root / "operating.xlsx").write_bytes(app.save_xlsx_bytes(app.build_workbook(state), app.lang_of(state)))


def sums(state: dict) -> dict:
    return {
        "counts": {k: len(state[k]) for k in ("poojas", "expenseItems", "donationTypes", "orders", "donations", "expenses")},
        "amounts": {k: round(sum(float(r.get("amount") or 0) for r in state[k]), 2) for k in ("orders", "donations", "expenses")},
        "receipts": sorted(int(r.get("receiptNo") or 0) for k in ("orders", "donations") for r in state[k] if r.get("receiptNo")),
        "nextReceipt": state["settings"]["nextReceipt"],
    }


class Client:
    def __init__(self, port=PORT):
        self.base = f"http://127.0.0.1:{port}"

    def call(self, method, path, body=None):
        data = json.dumps(body).encode() if body is not None else None
        req = urllib.request.Request(self.base + path, data=data, method=method,
                                     headers={"Content-Type": "application/json"})
        try:
            with urllib.request.urlopen(req, timeout=20) as r:
                return r.status, json.loads(r.read().decode() or "{}")
        except urllib.error.HTTPError as err:
            raw = err.read().decode() or "{}"
            try:
                return err.code, json.loads(raw)
            except ValueError:
                return err.code, {"raw": raw}

    get = lambda self, p: self.call("GET", p)            # noqa: E731
    post = lambda self, p, b=None: self.call("POST", p, b or {})  # noqa: E731
    put = lambda self, p, b=None: self.call("PUT", p, b or {})    # noqa: E731


def serve(app, port=PORT):
    app.TCPServer.allow_reuse_address = True
    httpd = app.ThreadingHTTPServer(("127.0.0.1", port), app.Handler)
    threading.Thread(target=httpd.serve_forever, daemon=True).start()
    return httpd
