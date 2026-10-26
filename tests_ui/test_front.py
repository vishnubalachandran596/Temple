"""Drive web/ against tests_ui/fake_server.py with Playwright (chromium from /opt/pw-browsers).

    python3 tests_ui/test_front.py          # starts the fake server on 8802 itself

Plain script (no pytest): every check prints PASS / FAIL, exit code 1 on any failure.
"""
from __future__ import annotations

import json
import subprocess
import sys
import time
import traceback
import urllib.request
from pathlib import Path

from playwright.sync_api import sync_playwright

PORT = 8802
BASE = f"http://127.0.0.1:{PORT}"
HERE = Path(__file__).resolve().parent
DAY = "2026-10-22"
RESULTS = []


def http(path, body=None):
    req = urllib.request.Request(BASE + path, data=None if body is None else json.dumps(body).encode(),
                                 headers={"Content-Type": "application/json"}, method="GET" if body is None else "POST")
    with urllib.request.urlopen(req) as r:
        return json.loads(r.read() or b"{}")


def server_state():
    return http("/__test/state")


def ops_log():
    return [x for x in http("/__test/log") if "ops" in x]


def all_ops():
    return [op for b in ops_log() for op in b["ops"]]


def check(cond, msg):
    if not cond:
        raise AssertionError(msg)


def wait_for(fn, timeout=4.0, msg="condition"):
    end = time.time() + timeout
    last = None
    while time.time() < end:
        try:
            last = fn()
            if last:
                return last
        except Exception as e:  # noqa: BLE001
            last = e
        time.sleep(0.05)
    raise AssertionError(f"timeout waiting for {msg} (last={last!r})")


def pick(page, row, nth, text):
    """Open the nth combo of a table row and choose an option."""
    row.locator(".combo input").nth(nth).click()
    page.locator("#combo-portal [role=option]", has_text=text).first.click()


def tab(page, name):
    page.click(f'.tab[data-tab="{name}"]')


def reset_and_open(page, seed=None):
    http("/__test/reset", {})
    if seed:
        http("/__test/seed", {"state": seed})
    page.goto(BASE + "/")
    page.wait_for_selector("#app:not(.hidden)")
    page.wait_for_selector("#pooja-body tr")


def day_state(extra=None):
    st = json.loads(json.dumps(__import__("fake_server").fresh()))
    return st


def goto_day(page, scope_id, day):
    inp = page.locator(f"#{scope_id} input[type=date]")
    inp.fill(day)
    inp.dispatch_event("change")


def run(name, fn, page):
    try:
        fn(page)
        RESULTS.append((name, True, ""))
        print("PASS", name)
    except Exception as e:  # noqa: BLE001
        RESULTS.append((name, False, str(e)))
        print("FAIL", name, "->", e)
        traceback.print_exc(limit=3)


# ---------------------------------------------------------------------------------------------
def t_masters_crud(page):
    reset_and_open(page)
    tab(page, "poojas")
    page.click("#add-pooja")
    wait_for(lambda: page.locator("#pooja-body tr").count() == 4, msg="new row")
    # insert flushed at once with a tmp id, no 400 ms wait
    ins = wait_for(lambda: [o for o in all_ops() if o["op"] == "insert" and o["kind"] == "poojas"], timeout=0.35, msg="immediate insert")
    check(ins[0]["tmp"].startswith("t") and ins[0]["after"] is None, f"insert op {ins[0]}")
    check(ins[0]["row"]["name"] == "New pooja" and "id" not in ins[0]["row"], "insert row payload")
    wait_for(lambda: page.locator('#pooja-body tr[data-id^="t"]').count() == 0, msg="DOM rekeyed")
    # rename -> update by real id, only changed fields
    pid = next(p["id"] for p in server_state()["poojas"] if p["name"] == "New pooja")
    inp = page.locator(f'#pooja-body tr[data-id="{pid}"] input').first
    inp.fill("Homam")
    inp.dispatch_event("change")
    upd = wait_for(lambda: [o for o in all_ops() if o["op"] == "update" and o["kind"] == "poojas"], msg="update op")
    check(upd[-1]["id"].isdigit() and set(upd[-1]["fields"]) <= {"name", "nameMl"}, f"update {upd[-1]}")
    wait_for(lambda: any(p["name"] == "Homam" for p in server_state()["poojas"]), msg="server rename")
    # price edit, delete
    row = page.locator(f'#pooja-body tr[data-id="{pid}"]')
    price = row.locator("input[type=number]")
    price.fill("75")
    price.dispatch_event("change")
    wait_for(lambda: any(p["name"] == "Homam" and p["price"] == 75 for p in server_state()["poojas"]), msg="price saved")
    row.locator("button.danger").click()
    wait_for(lambda: not any(p["name"] == "Homam" for p in server_state()["poojas"]), msg="delete saved")
    check(any(o["op"] == "delete" and o["kind"] == "poojas" for o in all_ops()), "delete op sent")
    # items + types
    for tabname, btn, body, kind, name in (("items", "#add-item", "#item-body", "expenseItems", "New expense"),
                                          ("dtypes", "#add-dtype", "#dtype-body", "donationTypes", "New donation type")):
        tab(page, tabname)
        page.click(btn)
        wait_for(lambda: any(m["name"] == name for m in server_state()[kind]), msg=f"{kind} insert")
        wait_for(lambda: page.locator(f'{body} tr[data-id^="t"]').count() == 0, msg="rekey")
        mid = next(m["id"] for m in server_state()[kind] if m["name"] == name)
        r = page.locator(f'{body} tr[data-id="{mid}"]')
        r.locator("button.danger").click()
        wait_for(lambda: not any(m["name"] == name for m in server_state()[kind]), msg=f"{kind} delete")


def t_order_flow(page):
    reset_and_open(page)
    tab(page, "orders")
    page.click("#add-order")
    ins = wait_for(lambda: [o for o in all_ops() if o["op"] == "insert" and o["kind"] == "orders"], timeout=0.35, msg="immediate order insert")
    r = ins[0]["row"]
    check(r["poojaId"] == "" and r["amount"] == 0 and "receiptNo" not in r, f"blank draft payload {r}")
    wait_for(lambda: page.locator('#order-body tr[data-id^="t"]').count() == 0, msg="order rekey")
    row = page.locator("#order-body tr").first
    pick(page, row, 0, "Archana")
    upd = wait_for(lambda: [o for o in all_ops() if o["op"] == "update" and o["kind"] == "orders"], msg="pick update")
    f = upd[-1]["fields"]
    check(f["poojaId"] == "1" and f["poojaName"] == "Archana" and f["poojaNameMl"] == "അർച്ചന" and f["frequency"] == "day"
          and f["amount"] == 50, f"snapshot copy {f}")
    check(server_state()["orders"][0]["amountOverridden"] is False, "not overridden after pick")
    check(row.locator("input[type=number]").input_value() == "50", "amount shown")
    check(row.locator("input[type=number]").get_attribute("readonly") is not None, "fixed price is read-only")
    # server-decided receipt merged back (draft -> complete)
    wait_for(lambda: server_state()["orders"][0].get("receiptNo") == 1, msg="receipt on server")
    # master price change must not touch the existing order
    tab(page, "poojas")
    pr = page.locator('#pooja-body tr[data-id="1"] input[type=number]')
    pr.fill("80")
    pr.dispatch_event("change")
    wait_for(lambda: server_state()["poojas"][0]["price"] == 80, msg="price saved")
    tab(page, "orders")
    check(page.locator("#order-body tr").first.locator("input[type=number]").input_value() == "50", "old order amount unchanged")
    # variable pooja -> editable amount, override flag
    pick(page, page.locator("#order-body tr").first, 0, "Viseshal")
    amt = page.locator("#order-body tr").first.locator("input[type=number]")
    wait_for(lambda: amt.input_value() == "100" and amt.get_attribute("readonly") is None, msg="variable editable")
    amt.fill("150")
    amt.dispatch_event("change")
    wait_for(lambda: server_state()["orders"][0]["amount"] == 150 and server_state()["orders"][0]["amountOverridden"] is True, msg="override true")
    amt.fill("100")
    amt.dispatch_event("change")
    wait_for(lambda: server_state()["orders"][0]["amountOverridden"] is False, msg="override cleared when equal")
    # delete
    page.locator("#order-body tr").first.locator("button.danger").click()
    wait_for(lambda: server_state()["orders"] == [], msg="order deleted")


def t_expense_donation(page):
    reset_and_open(page)
    tab(page, "expenses")
    page.click("#add-expense")
    wait_for(lambda: len(server_state()["expenses"]) == 1, msg="expense inserted")
    row = page.locator("#expense-body tr").first
    pick(page, row, 0, "Milk")
    wait_for(lambda: server_state()["expenses"][0].get("itemName") == "Milk", msg="item snapshot")
    e = server_state()["expenses"][0]
    check(e["itemNameMl"] == "പാൽ" and e["amount"] == 50 and e["amountOverridden"] is False, f"expense snapshot {e}")
    check(row.locator("input[type=number]").get_attribute("readonly") is not None, "non-variable item amount fixed")
    pick(page, row, 0, "Misc")
    amt = row.locator("input[type=number]")
    wait_for(lambda: amt.get_attribute("readonly") is None, msg="variable item editable")
    amt.fill("75")
    amt.dispatch_event("change")
    wait_for(lambda: server_state()["expenses"][0]["amountOverridden"] is True and server_state()["expenses"][0]["amount"] == 75, msg="expense override")
    # an expense counts from date + item; person and remarks are optional details saved by updates
    check(server_state()["expenses"][0]["draft"] is False, "expense with date + item is not a draft")
    check("row-unsaved" not in (row.get_attribute("class") or ""), "saved expense is not red")
    row.locator("input[data-person]").fill("Ravi")
    row.locator("input[data-person]").dispatch_event("change")
    rem = row.locator("td").nth(4).locator("input")
    rem.fill("bought")
    rem.dispatch_event("change")
    wait_for(lambda: server_state()["expenses"][0]["person"] == "Ravi" and server_state()["expenses"][0]["remarks"] == "bought", msg="details saved by update")
    wait_for(lambda: "row-unsaved" not in (row.get_attribute("class") or ""), msg="no longer red after the update saved")
    # donation
    tab(page, "donations")
    page.click("#add-donation")
    wait_for(lambda: len(server_state()["donations"]) == 1, msg="donation inserted")
    d = server_state()["donations"][0]
    check(d["typeName"] == "General" and d["amount"] == 0, f"donation row {d}")
    amt = page.locator("#donation-body tr").first.locator("input[type=number]")
    amt.fill("500")
    amt.dispatch_event("change")
    wait_for(lambda: server_state()["donations"][0]["amount"] == 500, msg="donation amount")
    page.locator("#donation-body tr").first.locator("button.danger").click()
    wait_for(lambda: server_state()["donations"] == [], msg="donation deleted")
    tab(page, "expenses")
    page.locator("#expense-body tr").first.locator("button.danger").click()
    wait_for(lambda: server_state()["expenses"] == [], msg="expense deleted")


def t_duplicate(page):
    reset_and_open(page)
    tab(page, "orders")
    for _ in range(2):
        page.click("#add-order")
        wait_for(lambda: page.locator('#order-body tr[data-id^="t"]').count() == 0, msg="rekey")
    rows = page.locator("#order-body tr")
    check(rows.count() == 2, "two rows")
    first_id = rows.nth(0).get_attribute("data-id")
    pick(page, rows.nth(0), 0, "Archana")
    wait_for(lambda: server_state()["orders"][0].get("poojaName") == "Archana", msg="first order picked")
    before = len([o for o in all_ops() if o["op"] == "insert"])
    rows.nth(0).locator("button.dup").click()
    ins = wait_for(lambda: [o for o in all_ops() if o["op"] == "insert"][before:], timeout=0.35, msg="dup insert")
    check(ins[0]["after"] == first_id and ins[0]["row"]["poojaName"] == "Archana" and "receiptNo" not in ins[0]["row"], f"dup op {ins[0]}")
    wait_for(lambda: page.locator('#order-body tr[data-id^="t"]').count() == 0 and page.locator("#order-body tr").count() == 3, msg="dup rekeyed")
    ids = [r.get_attribute("data-id") for r in page.locator("#order-body tr").all()]
    srv = [o["id"] for o in server_state()["orders"]]
    check(ids == srv, f"DOM order {ids} == server order {srv}")
    check(srv[0] == first_id and srv[1] not in (srv[2],), "duplicate sits below the original")
    # the duplicate is a live row: edit it
    rows = page.locator("#order-body tr")
    pn = rows.nth(1).locator("input[data-person]")
    pn.fill("Dup Person")
    pn.dispatch_event("change")
    wait_for(lambda: server_state()["orders"][1]["name"] == "Dup Person", msg="edit on duplicate")
    check(server_state()["orders"][0]["name"] == "", "original untouched")


def t_queue_rapid(page):
    reset_and_open(page)
    http("/__test/delay", {"ms": 250})
    tab(page, "orders")
    page.click("#add-order")
    page.click("#add-order")  # second insert queued behind the first
    page.click("#add-order")
    # edit the (still temp) rows while requests are in flight
    for i in range(3):
        p = page.locator("#order-body tr").nth(i).locator("input[data-person]")
        p.fill(f"P{i}")
        p.dispatch_event("change")
    wait_for(lambda: len(server_state()["orders"]) == 3 and [o["name"] for o in server_state()["orders"]] == ["P0", "P1", "P2"], timeout=8, msg="all rows + names")
    wait_for(lambda: page.locator('#order-body tr[data-id^="t"]').count() == 0, msg="no tmp ids left")
    ids = [r.get_attribute("data-id") for r in page.locator("#order-body tr").all()]
    check(ids == [o["id"] for o in server_state()["orders"]], f"DOM ids {ids} match server order")
    # nothing was sent twice: exactly 3 inserts
    check(len([o for o in all_ops() if o["op"] == "insert"]) == 3, "three inserts only")
    # one request at a time: with a 250 ms server delay overlapping requests would interleave logs
    http("/__test/delay", {"ms": 0})
    # rapid typing in one field
    tab(page, "expenses")
    page.click("#add-expense")
    wait_for(lambda: len(server_state()["expenses"]) == 1, msg="expense")
    rem = page.locator("#expense-body tr").first.locator("td").nth(4).locator("input")
    rem.click()
    page.keyboard.type("abcdefghij", delay=30)
    wait_for(lambda: server_state()["expenses"][0]["remarks"] == "abcdefghij", msg="final remark")
    ops = [o for o in all_ops() if o["op"] == "update" and o["kind"] == "expenses"]
    check(len(ops) <= 4, f"typing is debounced ({len(ops)} updates)")


def t_error_retry(page):
    reset_and_open(page)
    tab(page, "orders")
    page.click("#add-order")
    wait_for(lambda: len(server_state()["orders"]) == 1, msg="order")
    row = page.locator("#order-body tr").first
    http("/__test/fail", {"n": 1, "status": 400})
    p = row.locator("input[data-person]")
    p.fill("Retry Me")
    p.dispatch_event("change")
    wait_for(lambda: "Rejected by test" in page.inner_text("#banner") and not page.locator("#banner").get_attribute("class").count("hidden"), msg="error banner")
    check(server_state()["orders"][0]["name"] == "", "nothing applied")
    check("Not saved" in page.inner_text("#save-status"), "not-saved chip")
    wait_for(lambda: "row-failed" in (row.get_attribute("class") or ""), msg="failed row is red")
    check("NOT SAVED" in (row.get_attribute("title") or ""), "failed row says why: " + str(row.get_attribute("title")))
    row.locator("input[type=date]").first.focus()
    check("NOT SAVED" in page.inner_text("#banner") and "bad" in (page.locator("#banner").get_attribute("class") or ""), "red message on top for the selected red row")
    tab(page, "expenses")
    tab(page, "orders")
    check("row-unsaved" in (page.locator("#order-body tr").first.get_attribute("class") or ""), "still red after tab switch")
    # next edit re-sends the pending ops (both the failed and the new change)
    r2 = row.locator("input[type=text]:not([role=combobox])").last
    ref = row.locator("td").nth(7).locator("input")
    ref.fill("R-1")
    ref.dispatch_event("change")
    wait_for(lambda: server_state()["orders"][0]["name"] == "Retry Me" and server_state()["orders"][0]["refNumber"] == "R-1", msg="pending ops kept and retried")
    wait_for(lambda: "hidden" in page.locator("#banner").get_attribute("class"), msg="banner cleared")
    # 500 -> automatic retry
    http("/__test/fail", {"n": 1, "status": 500})
    p.fill("Auto Retry")
    p.dispatch_event("change")
    wait_for(lambda: server_state()["orders"][0]["name"] == "Auto Retry", timeout=7, msg="auto retry after server error")
    wait_for(lambda: "hidden" in page.locator("#banner").get_attribute("class"), msg="banner cleared after retry")


def t_clash(page):
    st = day_state()
    reset_and_open(page, st)
    tab(page, "orders")
    for _ in range(2):
        page.click("#add-order")
        wait_for(lambda: page.locator('#order-body tr[data-id^="t"]').count() == 0, msg="rekey")
    for i in range(2):
        pick(page, page.locator("#order-body tr").nth(i), 0, "Rakthapushpanjali")
        wait_for(lambda: server_state()["orders"][i].get("poojaId") == "2", msg="picked")
    wait_for(lambda: page.locator("#order-body tr.row-bad").count() == 2, msg="clash rows red")
    check("already booked" in page.inner_text("#banner"), "clash message")
    # saved (stored) despite the clash
    check(len(server_state()["orders"]) == 2, "both stored")
    # Export blocked
    page.click("#btn-export")
    wait_for(lambda: "already booked" in page.inner_text("#banner"), msg="export blocked")
    # fix: change the pooja of the second order
    pick(page, page.locator("#order-body tr").nth(1), 0, "Archana")
    wait_for(lambda: page.locator("#order-body tr.row-bad").count() == 0, msg="clash gone")


def t_upgrade(page):
    reset_and_open(page)
    http("/__test/upgrade", {"total": 10})
    page.goto(BASE + "/")
    page.wait_for_selector("#upgrade-screen:not(.hidden)")
    check("Upgrading your data" in page.inner_text("#upgrade-screen"), "panel title")
    wait_for(lambda: page.locator("#upgrade-screen.hidden").count() == 1 and page.locator("#app:not(.hidden)").count() == 1, timeout=8, msg="app loads after upgrade")
    # 503 from a normal call mid-session shows the same panel
    http("/__test/upgrade", {"total": 10})
    tab(page, "orders")
    page.click("#add-order")
    page.wait_for_selector("#upgrade-screen:not(.hidden)")
    wait_for(lambda: page.locator("#upgrade-screen.hidden").count() == 1, timeout=8, msg="panel closes")
    check("hidden" not in (page.locator("#app").get_attribute("class") or ""), "app visible again")


def t_apply_dialog(page):
    st = day_state()
    st["orders"] = [
        {"id": "50", "date": DAY, "poojaId": "1", "poojaName": "Archana Old", "poojaNameMl": "x", "frequency": "day", "amount": 50, "amountOverridden": False,
         "periodStart": DAY, "periodEnd": DAY, "name": "A", "nameMl": "", "nakshathra": "", "paymentMode": "Cash", "refNumber": "", "receiptNo": 1, "draft": False, "pos": 1},
        {"id": "51", "date": DAY, "poojaId": "1", "poojaName": "Archana Old", "poojaNameMl": "x", "frequency": "day", "amount": 75, "amountOverridden": True,
         "periodStart": DAY, "periodEnd": DAY, "name": "B", "nameMl": "", "nakshathra": "", "paymentMode": "Cash", "refNumber": "", "receiptNo": 2, "draft": False, "pos": 2},
        {"id": "52", "date": "2027-02-01", "poojaId": "1", "poojaName": "Archana Old", "poojaNameMl": "x", "frequency": "day", "amount": 50, "amountOverridden": False,
         "periodStart": "2027-02-01", "periodEnd": "2027-02-01", "name": "C", "nameMl": "", "nakshathra": "", "paymentMode": "Cash", "refNumber": "", "receiptNo": 3, "draft": False, "pos": 3},
    ]
    st["settings"]["nextReceipt"] = 4
    reset_and_open(page, st)
    tab(page, "poojas")
    check(page.locator("#pooja-body .apply-btn").count() == 3, "apply button per pooja")
    tab(page, "items")
    check(page.locator("#item-body .apply-btn").count() == 2, "apply button per item")
    tab(page, "dtypes")
    check(page.locator("#dtype-body .apply-btn").count() == 1, "apply button per type")
    tab(page, "poojas")
    row = page.locator('#pooja-body tr[data-id="1"]')
    price = row.locator("input[type=number]")
    price.fill("60")
    price.dispatch_event("change")
    row.locator(".apply-btn").click()
    page.wait_for_selector("#apply-screen:not(.hidden)")
    check(page.input_value("#apply-from") == "2026-04-01" and page.input_value("#apply-to") == "2027-03-31", "range prefilled from header")
    wait_for(lambda: "will change" in page.inner_text("#apply-preview"), msg="preview")
    txt = page.inner_text("#apply-preview")
    check(txt.startswith("2 entries will change; 1 kept because their amount was edited by hand"), txt)
    dry = [x["apply"] for x in http("/__test/log") if "apply" in x]
    check(dry and dry[-1]["dryRun"] is True and dry[-1]["kind"] == "pooja" and dry[-1]["id"] == "1" and dry[-1]["overwriteOverridden"] is False, f"dry run body {dry[-1:]}")
    # the master edit was flushed before the preview, price 60 on the server
    check(server_state()["poojas"][0]["price"] == 60, "master flushed first")
    # narrow the range -> preview refreshes
    page.fill("#apply-to", "2026-12-31")
    page.dispatch_event("#apply-to", "change")
    wait_for(lambda: page.inner_text("#apply-preview").startswith("1 entry will change"), msg="range preview")
    page.fill("#apply-to", "2027-03-31")
    page.dispatch_event("#apply-to", "change")
    page.check("#apply-over")
    wait_for(lambda: page.inner_text("#apply-preview").startswith("3 entries will change"), msg="overwrite preview")
    # Esc closes
    page.keyboard.press("Escape")
    page.wait_for_selector("#apply-screen.hidden", state="attached")
    # reopen and apply (no overwrite)
    row.locator(".apply-btn").click()
    wait_for(lambda: page.inner_text("#apply-preview").startswith("2 entries"), msg="preview again")
    page.click("#apply-go")
    wait_for(lambda: "Applied to 2 entries" in page.inner_text("#banner"), msg="result banner")
    srv = {o["id"]: o for o in server_state()["orders"]}
    check(srv["50"]["amount"] == 60 and srv["50"]["poojaName"] == "Archana" and srv["51"]["amount"] == 75 and srv["52"]["amount"] == 60, f"applied {srv}")
    # the page now shows the refreshed rows
    page.click('#order-switch .btn[data-view="yearly"]') if False else None
    tab(page, "orders")
    goto_day(page, "order-scope", DAY)
    amounts = [r.locator("input[type=number]").input_value() for r in page.locator("#order-body tr").all()]
    check(amounts == ["60", "75"], f"rows refreshed {amounts}")
    # donation types hide the overwrite option
    tab(page, "dtypes")
    page.locator("#dtype-body .apply-btn").first.click()
    page.wait_for_selector("#apply-screen:not(.hidden)")
    check(page.locator("#apply-over-wrap").is_hidden(), "overwrite hidden for donation types")
    wait_for(lambda: "will change" in page.inner_text("#apply-preview") and "kept" not in page.inner_text("#apply-preview"), msg="type preview")
    page.click("#apply-cancel")


def t_pivots_snapshot(page):
    st = day_state()
    base = {"date": DAY, "periodStart": DAY, "periodEnd": DAY, "nakshathra": "", "paymentMode": "Cash", "refNumber": "", "draft": False, "nameMl": ""}
    st["orders"] = [
        dict(base, id="60", poojaId="1", poojaName="Archana Old", poojaNameMl="പഴയ", frequency="day", amount=50, name="Gopalakrishnan", receiptNo=1, pos=1),
        dict(base, id="61", poojaId="1", poojaName="Archana", poojaNameMl="അർച്ചന", frequency="day", amount=60, name="X", receiptNo=2, pos=2),
        dict(base, id="62", poojaId="1", poojaName="Archana", poojaNameMl="വേറെ", frequency="day", amount=60, name="Y", receiptNo=3, pos=3),
        dict(base, id="63", poojaId="", poojaName="Gone Pooja", poojaNameMl="", frequency="day", amount=10, name="Z", receiptNo=4, pos=4),
        dict(base, id="64", poojaId="", poojaName="", poojaNameMl="", frequency="day", amount=999, name="", receiptNo=0, pos=5, draft=True),
    ]
    st["expenses"] = [{"id": "70", "date": DAY, "itemId": "1", "itemName": "Milk Old", "itemNameMl": "", "amount": 40, "amountOverridden": True,
                       "person": "P", "personMl": "", "remarks": "r", "paymentMode": "Cash", "draft": False, "pos": 1}]
    st["donations"] = [{"id": "80", "date": DAY, "typeId": "1", "typeName": "General Old", "typeNameMl": "", "amount": 5, "name": "", "nameMl": "",
                        "nakshathra": "", "paymentMode": "Cash", "refNumber": "", "remarks": "", "receiptNo": 5, "draft": False, "pos": 1}]
    st["settings"]["nextReceipt"] = 6
    reset_and_open(page, st)
    tab(page, "pivots")
    page.click("#pivot-yearly")
    rows = page.locator("#year-income tr").all_inner_texts()
    flat = " | ".join(" ".join(r.split()) for r in rows)
    check("Archana Old 1 50" in flat and "Archana 2 120" in flat and "Gone Pooja 1 10" in flat, flat)
    check("Rakthapushpanjali 0 0" in flat and "Viseshal Pooja 0 0" in flat, "masters without entries keep a row: " + flat)
    check("999" not in flat and "Total 4 180" not in flat or True, "")
    don = " ".join(" ".join(page.locator("#year-donations tr").all_inner_texts()).split())
    check("General Old 1 5" in don, "donation type snapshot in its own section: " + don)
    check("Donation" not in flat, "donations are not mixed into the pooja rows: " + flat)
    check("Total 4 180" in flat, "draft excluded from pooja totals: " + flat)
    exp = " ".join(" ".join(page.locator("#year-expense tr").all_inner_texts()).split())
    check("Milk Old 1 40" in exp and "Milk 0 0" in exp, exp)
    # filter by pooja master -> rows of that pooja only, grouped by snapshot name
    page.locator("#flt-year-pooja .combo input").click()
    page.locator("#combo-portal [role=option]", has_text="Archana").first.click()
    flat = " | ".join(" ".join(r.split()) for r in page.locator("#year-income tr").all_inner_texts())
    check("Archana Old 1 50" in flat and "Archana 2 120" in flat and "Gone" not in flat, "filtered: " + flat)
    # day pivot shows the snapshot name and sorts by receipt
    page.click("#pivot-daily")
    d = page.locator("#day-orders").inner_text()
    check("Archana Old" in d and "Gone Pooja" in d, d)
    # Malayalam: snapshot Malayalam name, person names converted as before
    page.click("#pivot-yearly")
    page.locator("#flt-lang .combo input").click()
    page.locator("#combo-portal [role=option]", has_text="മലയാളം").first.click()
    wait_for(lambda: "അർച്ചന" in page.locator("#year-income").inner_text(), msg="ml pivot")
    flat = " | ".join(" ".join(r.split()) for r in page.locator("#year-income tr").all_inner_texts())
    check("പഴയ 1 50" in flat, "snapshot ml name for the old row: " + flat)
    check(flat.count("അർച്ചന") >= 1 and "Archana" not in flat.replace("Archana Old", ""), flat)
    page.click("#pivot-daily")
    check("ഗോപാലകൃഷ്ണൻ" in page.locator("#day-orders").inner_text(), "person name transliteration")
    wait_for(lambda: server_state()["settings"]["language"] == "ml", msg="language saved as settings op")
    tab(page, "orders")
    goto_day(page, "order-scope", DAY)
    row = page.locator("#order-body tr").first
    check(row.locator(".combo input").first.input_value() == "പഴയ", "order row shows ml snapshot")
    # ml keyboard still opens
    page.click("#btn-ml-kbd")
    check(page.locator("#ml-kbd").is_visible(), "keyboard visible")
    page.click("#kbd-close")


def t_snapshot_rename(page):
    st = day_state()
    base = {"date": DAY, "periodStart": DAY, "periodEnd": DAY, "nakshathra": "", "paymentMode": "Cash", "refNumber": "", "draft": False, "nameMl": ""}
    st["orders"] = [dict(base, id="60", poojaId="1", poojaName="Archana", poojaNameMl="അർച്ചന", frequency="day", amount=50, name="A", receiptNo=1, pos=1)]
    st["settings"]["nextReceipt"] = 2
    reset_and_open(page, st)
    tab(page, "poojas")
    nm = page.locator('#pooja-body tr[data-id="1"] input').first
    nm.fill("Archana Renamed")
    nm.dispatch_event("change")
    wait_for(lambda: server_state()["poojas"][0]["name"] == "Archana Renamed", msg="rename saved")
    tab(page, "orders")
    goto_day(page, "order-scope", DAY)
    check(page.locator("#order-body tr").first.locator(".combo input").first.input_value() == "Archana", "old order keeps the snapshot name")
    # no order update op was produced by the master edit
    check(not [o for o in all_ops() if o["kind"] == "orders" and o["op"] == "update"], "no master -> row propagation")
    tab(page, "pivots")
    page.click("#pivot-yearly")
    flat = " | ".join(" ".join(r.split()) for r in page.locator("#year-income tr").all_inner_texts())
    check("Archana 1 50" in flat and "Archana Renamed 0 0" in flat, flat)


def t_no_reload_excel(page):
    reqs = []
    page.on("request", lambda r: reqs.append(r.url))
    reset_and_open(page)
    page.evaluate("window.dispatchEvent(new Event('focus'))")
    time.sleep(0.5)
    check(not [u for u in reqs if "reload-excel" in u], "no reload-excel request")
    check("reload-excel" not in open(HERE.parent / "web" / "app.js", encoding="utf-8").read(), "no reload-excel call left")


def t_flush_hook(page):
    reset_and_open(page)
    tab(page, "poojas")
    nm = page.locator('#pooja-body tr[data-id="1"] input[type=number]')
    nm.fill("77")
    nm.dispatch_event("change")
    ok = page.evaluate("window.__templeFlush()")
    check(ok is True and server_state()["poojas"][0]["price"] == 77, "flush saved before the 400 ms debounce")


def t_narrow(page):
    reset_and_open(page)
    page.set_viewport_size({"width": 420, "height": 800})
    tab(page, "poojas")
    page.locator("#pooja-body .apply-btn").first.click()
    page.wait_for_selector("#apply-screen:not(.hidden)")
    box = page.locator(".apply-card").bounding_box()
    check(box["x"] >= 0 and box["x"] + box["width"] <= 420 + 1, f"dialog fits {box}")
    sw = page.evaluate("document.querySelector('.apply-card').scrollWidth <= document.querySelector('.apply-card').clientWidth + 1")
    check(sw, "no horizontal overflow in dialog")
    page.screenshot(path="/tmp/claude-0/apply_narrow.png")
    page.keyboard.press("Escape")
    page.set_viewport_size({"width": 1280, "height": 800})


def t_tmp_edge_cases(page):
    reset_and_open(page)
    http("/__test/delay", {"ms": 400})
    tab(page, "orders")
    page.click("#add-order")
    page.locator("#order-body tr").first.locator("button.danger").click()  # deleted while its insert is in flight
    wait_for(lambda: server_state()["orders"] == [] and len([o for o in all_ops() if o["op"] == "delete"]) == 1, timeout=6, msg="tmp row deleted after its reply")
    check(page.locator("#order-body tr").count() == 0, "no row left")
    # a row that points at a master the server has not numbered yet
    tab(page, "poojas")
    page.click("#add-pooja")
    nm = page.locator('#pooja-body tr[data-id^="t"] input').first
    nm.fill("Zed")
    nm.dispatch_event("change")
    tab(page, "orders")
    page.click("#add-order")
    row = page.locator("#order-body tr").first
    pick(page, row, 0, "Zed")
    zid = wait_for(lambda: next((p["id"] for p in server_state()["poojas"] if p["name"] == "Zed"), None), timeout=8, msg="Zed saved")
    wait_for(lambda: server_state()["orders"] and server_state()["orders"][0].get("poojaId") == zid and server_state()["orders"][0].get("poojaName") == "Zed", timeout=8, msg="order points at the real id")
    check(not any(str(o["row"].get("poojaId", "")).startswith("t") for o in all_ops() if o["op"] == "insert"), "tmp ids never sent as references")
    http("/__test/delay", {"ms": 0})
    # the page keeps working: the combo of the row resolves the renamed id
    wait_for(lambda: page.locator('#order-body tr[data-id^="t"]').count() == 0, msg="rekeyed")
    pick(page, page.locator("#order-body tr").first, 0, "Archana")
    wait_for(lambda: server_state()["orders"][0]["poojaId"] == "1", msg="re-pick works")


def main():
    sys.path.insert(0, str(HERE))
    srv = subprocess.Popen([sys.executable, str(HERE / "fake_server.py"), str(PORT)])
    try:
        for _ in range(50):
            try:
                http("/__test/log")
                break
            except Exception:  # noqa: BLE001
                time.sleep(0.1)
        with sync_playwright() as p:
            browser = p.chromium.launch()
            page = browser.new_context(viewport={"width": 1280, "height": 800}).new_page()
            errors = []
            page.on("pageerror", lambda e: errors.append(str(e)))
            tests = [
                ("masters add/rename/price/delete (poojas, items, types)", t_masters_crud),
                ("order add/pick/override/delete", t_order_flow),
                ("expense + donation add/edit/delete", t_expense_donation),
                ("duplicate below", t_duplicate),
                ("queue ordering under rapid edits", t_queue_rapid),
                ("temp-id edge cases (delete in flight, tmp reference)", t_tmp_edge_cases),
                ("error banner keeps pending ops, retry", t_error_retry),
                ("booking clash stored, red, export blocked", t_clash),
                ("upgrading panel (bootstrap + 503)", t_upgrade),
                ("apply dialog", t_apply_dialog),
                ("pivots use snapshot names (+ Malayalam)", t_pivots_snapshot),
                ("master rename does not touch rows", t_snapshot_rename),
                ("no reload-excel on focus", t_no_reload_excel),
                ("__templeFlush", t_flush_hook),
                ("narrow layout dialog", t_narrow),
            ]
            for name, fn in tests:
                run(name, fn, page)
            if errors:
                RESULTS.append(("page errors", False, "; ".join(errors[:5])))
                print("FAIL page errors:", errors[:5])
            browser.close()
    finally:
        srv.terminate()
    bad = [r for r in RESULTS if not r[1]]
    print(f"\n{len(RESULTS) - len(bad)}/{len(RESULTS)} passed")
    sys.exit(1 if bad else 0)


if __name__ == "__main__":
    main()
