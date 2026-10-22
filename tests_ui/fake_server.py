"""Tiny stand-in for the SQLite backend (contract docs/SQLITE_1_2.md) so the page can be driven
without app.py.  Run:  python3 tests_ui/fake_server.py [port]   (default 8802).

It implements /api/bootstrap, /api/state, /api/ops, /api/apply, /api/upgrade-status and serves
web/.  Test hooks (not part of the real API):
  POST /__test/reset            reset data and hooks
  GET  /__test/log              every /api/ops body received, in order
  POST /__test/fail  {n,status} make the next n /api/ops answer `status` (400 {"error"} or 500)
  POST /__test/delay {ms}       add latency to /api/ops
  POST /__test/upgrade {total}  start a fake upgrade (503 everywhere, progress advances per poll)
"""
from __future__ import annotations

import json
import sys
import threading
import time
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path

WEB = Path(__file__).resolve().parent.parent / "web"
LOCK = threading.RLock()
NAKSH = ["Aswathi", "Bharani", "Karthika", "Rohini"]
KIND_LIST = ("orders", "expenses", "donations", "poojas", "expenseItems", "donationTypes")
ROW_KINDS = ("orders", "expenses", "donations")
MASTER_KINDS = ("poojas", "expenseItems", "donationTypes")


def fresh():
    st = {
        "settings": {
            "templeName": "Test Temple", "language": "en", "dateFrom": "2026-04-01", "dateTo": "2027-03-31",
            "fyStart": "2026-04-01", "openingCash": 0, "openingBank": 0, "periodOpenings": {}, "nextReceipt": 1,
        },
        "poojas": [
            {"id": "1", "name": "Archana", "nameMl": "അർച്ചന", "frequency": "day", "price": 50, "variable": False, "duplicatesAllowed": True},
            {"id": "2", "name": "Rakthapushpanjali", "nameMl": "രക്തപുഷ്പാഞ്ജലി", "frequency": "month", "price": 200, "variable": False, "duplicatesAllowed": False},
            {"id": "3", "name": "Viseshal Pooja", "nameMl": "വിശേഷാൽപൂജ", "frequency": "day", "price": 100, "variable": True, "duplicatesAllowed": True},
        ],
        "expenseItems": [
            {"id": "1", "name": "Milk", "nameMl": "പാൽ", "price": 50, "variable": False},
            {"id": "2", "name": "Misc", "nameMl": "ഇതരം", "price": 0, "variable": True},
        ],
        "donationTypes": [{"id": "1", "name": "General", "nameMl": "General"}],
        "orders": [], "expenses": [], "donations": [],
    }
    return st


class Db:
    def __init__(self):
        self.reset()

    def reset(self):
        self.state = fresh()
        self.next_id = 100
        self.log = []
        self.fail = {"n": 0, "status": 400}
        self.delay = 0
        self.upgrade = {"on": False, "done": 0, "total": 0}
        self.pos = 0


DB = Db()


def master_of(kind, id_):
    k = {"orders": "poojas", "expenses": "expenseItems", "donations": "donationTypes"}[kind]
    return next((m for m in DB.state[k] if m["id"] == id_), None)


def is_draft(kind, r):
    if kind == "orders":
        return not (r.get("date") and r.get("poojaId") and r.get("paymentMode"))
    if kind == "donations":
        return not (r.get("date") and r.get("paymentMode"))
    return not (r.get("date") and r.get("itemId") and r.get("person") and r.get("remarks"))


def bounds(o, p):
    f = p.get("frequency")
    s = (o.get("periodStart") or o.get("date") or "")[:10]
    e = (o.get("periodEnd") or s)[:10]
    if f in ("one", "day"):
        return s, s
    if f == "month":
        return s[:7] + "-01", s[:7] + "-31"
    if f == "year":
        return s[:4] + "-01-01", s[:4] + "-12-31"
    return s, e


def clashes():
    out = {}
    groups = {}
    for o in DB.state["orders"]:
        if o.get("draft"):
            continue
        p = next((x for x in DB.state["poojas"] if x["id"] == o.get("poojaId")), None)
        if not p or p["frequency"] == "one" or p.get("duplicatesAllowed", True):
            continue
        groups.setdefault(p["id"], []).append((bounds(o, p), o))
    for rows in groups.values():
        for i, (a, o1) in enumerate(rows):
            for b, o2 in rows[i + 1:]:
                if a[0] <= b[1] and b[0] <= a[1]:
                    out[o1["id"]] = o2["id"]
                    out[o2["id"]] = o1["id"]
    return out


def sorted_masters(kind):
    DB.state[kind].sort(key=lambda m: m["name"].lower())
    return DB.state[kind]


def apply_ops(ops):
    """All or nothing, like one SQLite transaction."""
    import copy
    work = copy.deepcopy(DB.state)
    saved_state = DB.state
    DB.state = work
    ids, touched, changed = {}, set(), {}
    try:
        for i, op in enumerate(ops):
            kind = op.get("kind")
            if op["op"] == "settings":
                work["settings"].update(op["fields"])
                continue
            if kind not in KIND_LIST:
                raise ValueError(i, "bad kind")
            lst = work[kind]
            if op["op"] == "insert":
                DB.next_id += 1
                nid = str(DB.next_id)
                row = dict(op["row"])
                row["id"] = nid
                row.pop("receiptNo", None)
                if kind in MASTER_KINDS:
                    if any(m["name"].strip().lower() == str(row.get("name", "")).strip().lower() for m in lst):
                        raise ValueError(i, "Names must be unique.")
                    lst.append(row)
                    touched.add(kind)
                else:
                    DB.pos += 1
                    row["pos"] = DB.pos
                    after = op.get("after")
                    at = next((j for j, r in enumerate(lst) if r["id"] == after), None)
                    if after and at is None:
                        raise ValueError(i, "unknown after id " + str(after))
                    lst.insert(len(lst) if at is None and after else (0 if at is None else at + 1), row)
                    row["draft"] = is_draft(kind, row)
                    row.setdefault("receiptNo", 0)
                    if kind != "expenses" and not row["draft"]:
                        row["receiptNo"] = work["settings"]["nextReceipt"]
                        work["settings"]["nextReceipt"] += 1
                    changed[(kind, nid)] = row
                ids[op["tmp"]] = nid
            elif op["op"] == "update":
                row = next((r for r in lst if r["id"] == op["id"]), None)
                if row is None:
                    raise ValueError(i, "missing id")
                row.update(op["fields"])
                if kind in MASTER_KINDS:
                    if any(m is not row and m["name"].strip().lower() == str(row.get("name", "")).strip().lower() for m in lst):
                        raise ValueError(i, "Names must be unique.")
                    touched.add(kind)
                else:
                    was = row.get("draft")
                    row["draft"] = is_draft(kind, row)
                    if kind != "expenses" and was and not row["draft"] and not row.get("receiptNo"):
                        row["receiptNo"] = work["settings"]["nextReceipt"]
                        work["settings"]["nextReceipt"] += 1
                    changed[(kind, row["id"])] = row
            elif op["op"] == "delete":
                n = len(lst)
                work[kind] = [r for r in lst if r["id"] != op["id"]]
                if len(work[kind]) == n:
                    raise ValueError(i, "missing id")
                touched.add(kind) if kind in MASTER_KINDS else None
            else:
                raise ValueError(i, "bad op")
    except ValueError as e:
        DB.state = saved_state
        raise
    DB.state = work
    return ids, touched, changed


def state_json():
    return DB.state


class H(BaseHTTPRequestHandler):
    protocol_version = "HTTP/1.1"

    def log_message(self, *a):
        pass

    def _send(self, body: bytes, ctype="application/json", status=200):
        self.send_response(status)
        self.send_header("Content-Type", ctype)
        self.send_header("Content-Length", str(len(body)))
        self.send_header("Cache-Control", "no-store")
        self.end_headers()
        self.wfile.write(body)

    def _json(self, obj, status=200):
        self._send(json.dumps(obj).encode(), status=status)

    def _body(self):
        n = int(self.headers.get("Content-Length") or 0)
        return json.loads(self.rfile.read(n) or b"{}") if n else {}

    def _upgrading(self):
        return DB.upgrade["on"]

    def _status(self):
        u = DB.upgrade
        if u["on"]:
            u["done"] = min(u["total"], u["done"] + max(1, u["total"] // 5))
            if u["done"] >= u["total"]:
                u["on"] = False
        return {"upgrading": u["on"], "phase": "rows", "done": u["done"], "total": u["total"],
                "message": "Copying rows", "error": "", "source": "excel"}

    def do_GET(self):
        path = self.path.split("?")[0]
        with LOCK:
            if path in ("/", "/index.html"):
                return self._send((WEB / "index.html").read_bytes(), "text/html; charset=utf-8")
            if path == "/app.js":
                return self._send((WEB / "app.js").read_bytes(), "application/javascript; charset=utf-8")
            if path == "/styles.css":
                return self._send((WEB / "styles.css").read_bytes(), "text/css; charset=utf-8")
            if path == "/__test/log":
                return self._json(DB.log)
            if path == "/__test/state":
                return self._json(DB.state)
            if path == "/api/upgrade-status":
                return self._json(self._status())
            if path == "/api/bootstrap":
                up = DB.upgrade
                meta = {"nakshathras": NAKSH, "paymentModes": ["Cash", "Bank", "UPI", "Cheque"],
                        "frequencies": ["one", "day", "month", "year", "duration"], "version": "1.2.0"}
                return self._json({"activated": True, "deviceId": "x", "licence": {"activated": True}, "version": "1.2.0",
                                   "setup": False, "upgrading": up["on"],
                                   "upgrade": {"phase": "rows", "done": up["done"], "total": up["total"], "message": ""},
                                   "state": None if up["on"] else state_json(), "meta": meta})
            if self._upgrading():
                return self._json({"upgrading": True}, 503)
            if path == "/api/state":
                return self._json({"state": state_json(), "meta": {"nakshathras": NAKSH, "paymentModes": ["Cash", "Bank", "UPI", "Cheque"],
                                                                   "frequencies": ["one", "day", "month", "year", "duration"], "version": "1.2.0"}})
            if path == "/api/export":
                if clashes():
                    return self._json({"error": "Booking clash: fix it before exporting."}, 400)
                return self._send(b"xlsx", "application/octet-stream")
        self.send_error(404)

    def do_POST(self):
        path = self.path.split("?")[0]
        body = self._body()
        with LOCK:
            if path == "/__test/reset":
                DB.reset()
                return self._json({"ok": True})
            if path == "/__test/fail":
                DB.fail = {"n": body.get("n", 1), "status": body.get("status", 400)}
                return self._json({"ok": True})
            if path == "/__test/delay":
                DB.delay = body.get("ms", 0)
                return self._json({"ok": True})
            if path == "/__test/upgrade":
                DB.upgrade = {"on": True, "done": 0, "total": body.get("total", 10)}
                return self._json({"ok": True})
            if path == "/__test/seed":
                DB.state = body["state"]
                DB.next_id = max(DB.next_id, 1000)
                return self._json({"ok": True})
            if self._upgrading():
                return self._json({"upgrading": True}, 503)
        if path == "/api/ops":
            if DB.delay:
                time.sleep(DB.delay / 1000)
            with LOCK:
                DB.log.append(body)
                if DB.fail["n"] > 0:
                    DB.fail["n"] -= 1
                    if DB.fail["status"] >= 500:
                        return self._json({"error": "boom"}, DB.fail["status"])
                    return self._json({"error": "Rejected by test", "op": 0}, DB.fail["status"])
                try:
                    ids, touched, changed = apply_ops(body["ops"])
                except ValueError as e:
                    return self._json({"error": e.args[1], "op": e.args[0]}, 400)
                rows = {}
                for (kind, rid), r in changed.items():
                    rows.setdefault(kind, {})[rid] = dict(r)
                out = {"ok": True, "ids": ids, "rows": rows,
                       "masters": {k: sorted_masters(k) for k in touched},
                       "settings": {"nextReceipt": DB.state["settings"]["nextReceipt"]},
                       "clashes": clashes(), "meta": {"version": "1.2.0"}}
                return self._json(out)
        if path == "/api/apply":
            with LOCK:
                DB.log.append({"apply": body})
                kind = body["kind"]
                lk, idk, nk, mk = {
                    "pooja": ("orders", "poojaId", "poojaName", "poojas"),
                    "expenseItem": ("expenses", "itemId", "itemName", "expenseItems"),
                    "donationType": ("donations", "typeId", "typeName", "donationTypes"),
                }[kind]
                m = next((x for x in DB.state[mk] if x["id"] == body["id"]), None)
                if not m:
                    return self._json({"error": "unknown master"}, 400)
                count = skipped = 0
                for r in DB.state[lk]:
                    if r.get(idk) != m["id"]:
                        continue
                    d = (r.get("date") or "")[:10]
                    if (body.get("dateFrom") and d < body["dateFrom"]) or (body.get("dateTo") and d > body["dateTo"]):
                        continue
                    if r.get("amountOverridden") and not body.get("overwriteOverridden"):
                        skipped += 1
                        continue
                    count += 1
                    if not body.get("dryRun"):
                        r[nk] = m["name"]
                        r[nk + "Ml"] = m.get("nameMl", "")
                        if lk == "orders":
                            r["frequency"] = m["frequency"]
                        if lk != "donations":
                            r["amount"] = m["price"]
                            r["amountOverridden"] = False
                return self._json({"ok": True, "count": count, "skipped": skipped, "changes": [], "clashes": clashes()})
        self.send_error(404)


def main():
    port = int(sys.argv[1]) if len(sys.argv) > 1 else 8802
    ThreadingHTTPServer(("127.0.0.1", port), H).serve_forever()


if __name__ == "__main__":
    main()
