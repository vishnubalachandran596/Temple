"""Drive the CURRENT page (web/) against the REAL server with Playwright.

Starts `python app.py` on a throwaway port with its own data folder 
(nothing from the repo or from the user's data is touched), seeds a small book, then clicks through the page.

    pip install playwright openpyxl pytest && python -m playwright install chromium
    python tests_ui/test_front.py

The page saves the whole book with `PUT /api/state` (400 ms after the last edit). Covered here:
rows added and deleted in the same session, a refused save is retried slowly, quick edits end up on the server,
pivots never list 0-value items but always keep opening/closing, Export waits for a save that is still on its way.
"""
from __future__ import annotations

import io
import json
import os
import subprocess
import sys
import tempfile
import time
import urllib.error
import urllib.request
from pathlib import Path

HERE = Path(__file__).resolve().parent
ROOT = HERE.parent
sys.path.insert(0, str(ROOT / "tests"))

import openpyxl  # noqa: E402
from playwright.sync_api import sync_playwright  # noqa: E402

from app_helpers import load_app  # noqa: E402
from test_zero_values import book  # noqa: E402

PORT = 8806
BASE = f"http://127.0.0.1:{PORT}"
RESULTS: list = []


# ---- plumbing ---------------------------------------------------------------------------------------

def http(path, method="GET", body=None):
    data = json.dumps(body).encode() if body is not None else None
    req = urllib.request.Request(BASE + path, data=data, method=method, headers={"Content-Type": "application/json"})
    try:
        with urllib.request.urlopen(req, timeout=60) as r:
            return json.loads(r.read() or b"{}")
    except urllib.error.HTTPError as err:
        raise AssertionError(f"{method} {path} -> {err.code} {err.read()[:300]!r}") from None


def server_state():
    return http("/api/state")["state"]


def wait_for(cond, timeout=8.0, msg="condition"):
    end = time.time() + timeout
    last = None
    while time.time() < end:
        try:
            last = cond()
            if last:
                return last
        except Exception as exc:  # noqa: BLE001
            last = exc
        time.sleep(0.1)
    raise AssertionError(f"timed out waiting for {msg} (last: {last!r})")


def check(cond, msg):
    if not cond:
        raise AssertionError(msg)


def run(name, fn, *args):
    try:
        fn(*args)
        RESULTS.append((name, True, ""))
        print("PASS", name)
    except Exception as exc:  # noqa: BLE001
        RESULTS.append((name, False, str(exc)))
        print("FAIL", name, "->", str(exc)[:600])


def start_server():
    app, tmp = load_app()                  # sets TEMPLE_DATA_DIR for the child too
    env = dict(os.environ, TEMPLE_PORT=str(PORT), TEMPLE_NO_BROWSER="1", PYTHONIOENCODING="utf-8")
    proc = subprocess.Popen([sys.executable, "app.py"], cwd=ROOT, env=env,
                            stdout=open(Path(tempfile.gettempdir()) / "temple-ui-test.out", "w"),
                            stderr=subprocess.STDOUT)
    try:
        wait_for(lambda: http("/api/bootstrap"), 20, "server up")
        # The first launch has no books yet ("Create new"), then PUT the seed (0-value items, an empty month).
        created = http("/api/create", "POST", {})
        check(created.get("ok", True) and "error" not in created, f"create failed: {created}")
        seed = json.loads(json.dumps(book(app)))
        seed["settings"]["templeName"] = "UI Test Temple"
        reply = http("/api/state", "PUT", {"state": seed})
        check(reply.get("ok"), f"seed PUT failed: {reply}")
    except BaseException:
        proc.terminate()
        raise
    return proc


def open_page(browser, delay_put_ms=0):
    ctx = browser.new_context(viewport={"width": 1280, "height": 900}, accept_downloads=True)
    page = ctx.new_page()
    page.errors = []
    page.puts = []
    page.on("pageerror", lambda e: page.errors.append(str(e)))
    page.on("request", lambda r: page.puts.append(time.time()) if r.method == "PUT" and r.url.endswith("/api/state") else None)
    if delay_put_ms:
        page.add_init_script(
            "(() => { const f = window.fetch.bind(window); window.fetch = (u, o) => "
            "(String(u).endsWith('/api/state') && o && o.method === 'PUT') "
            f"? new Promise((r) => setTimeout(r, {int(delay_put_ms)})).then(() => f(u, o)) : f(u, o); }})();")
    page.goto(BASE + "/")
    page.wait_for_selector("#app:not(.hidden)")
    page.wait_for_selector("#pooja-body tr")
    return page


def section(page, name):
    page.click(f'button[data-section="{name}"]')


def set_day(page, panel_id, day):
    """The Daily view's day picker is the date input that is not inside the table."""
    page.evaluate(
        """([panelId, day]) => {
            const inp = [...document.querySelectorAll('#' + panelId + ' input[type=date]')].find((i) => !i.closest('tbody'));
            inp.value = day;
            inp.dispatchEvent(new Event('input', { bubbles: true }));
            inp.dispatchEvent(new Event('change', { bubbles: true }));
        }""", [panel_id, day])


def rows(page, body_id):
    return page.locator(f"#{body_id} tr")


def delete_last(page, body_id):
    rows(page, body_id).last.locator("button", has_text="Delete").click()


# ---- scenarios --------------------------------------------------------------------------------------

def t_boot(page):
    check(page.locator("#pooja-body tr").count() == 4, "four seeded poojas on the Poojas tab")
    check(page.input_value("#set-from") == "2026-04-01", "From date shown")
    section(page, "income")
    page.click('.page-switch[data-tab="orders"]')
    set_day(page, "tab-orders", "2026-10-01")
    wait_for(lambda: rows(page, "order-body").count() == 2, msg="two orders on 1 Oct")
    check(page.locator("#order-body tr.row-bad, #order-body tr.row-failed").count() == 0, "no red rows")


def t_add_then_delete_order_same_session(page):
    section(page, "income")
    page.click('.page-switch[data-tab="orders"]')
    set_day(page, "tab-orders", "2026-10-06")
    wait_for(lambda: rows(page, "order-body").count() == 0, msg="empty day")
    before = len(server_state()["orders"])
    page.click("#add-order")
    wait_for(lambda: len(server_state()["orders"]) == before + 1, msg="new order saved")
    saved = [o for o in server_state()["orders"] if o["date"] == "2026-10-06"]
    check(len(saved) == 1 and saved[0].get("receiptNo") and not saved[0].get("draft"), "saved with receipt")
    delete_last(page, "order-body")          # no reload: the row got a new id from the server
    wait_for(lambda: len(server_state()["orders"]) == before, msg="order deleted on the server")
    check(rows(page, "order-body").count() == 0, "row gone from the page")


def t_add_then_delete_expense_same_session(page):
    section(page, "expense")
    page.click('.page-switch[data-tab="expenses"]')
    set_day(page, "tab-expenses", "2026-10-06")
    before = len(server_state()["expenses"])
    page.click("#add-expense")
    wait_for(lambda: len(server_state()["expenses"]) == before + 1, msg="new expense saved")
    delete_last(page, "expense-body")
    wait_for(lambda: len(server_state()["expenses"]) == before, msg="expense deleted on the server")
    check(rows(page, "expense-body").count() == 0, "row gone from the page")


def new_pooja_rows(page):
    return page.evaluate("""() => [...document.querySelectorAll('#pooja-body tr')]
        .map((tr, i) => (tr.querySelector('input') || {}).value === 'New pooja' ? i : -1).filter((i) => i >= 0)""")


def t_refused_save_retries_slowly(page):
    section(page, "income")
    page.click('.page-switch[data-tab="poojas"]')
    base_names = len(server_state()["poojas"])
    page.click("#add-pooja")
    wait_for(lambda: len(server_state()["poojas"]) == base_names + 1, msg="first New pooja saved")
    t0 = time.time()
    n0 = len(page.puts)
    page.click("#add-pooja")                  # same name twice: the server refuses "Pooja names must be unique."
    wait_for(lambda: len(page.puts) > n0, msg="the refused save was sent")
    wait_for(lambda: "unique" in (page.inner_text("#banner") or ""), msg="banner names the reason")
    check(not page.locator("#banner").evaluate("e => e.classList.contains('hidden')"), "banner visible")
    time.sleep(3.0)
    sent = len(page.puts) - n0
    check(sent <= 2, f"a refused save must not be re-sent every 0.4 s (sent {sent} in {time.time() - t0:.1f}s)")
    # fixing the reason saves at once and hides the banner
    idx = new_pooja_rows(page)
    check(len(idx) == 2, f"two New pooja rows on the page, got {len(idx)}")
    rows(page, "pooja-body").nth(idx[-1]).locator("button", has_text="Delete").click()
    wait_for(lambda: page.locator("#banner").evaluate("e => e.classList.contains('hidden')"), 6, "banner hidden again")
    check(len([p for p in server_state()["poojas"] if p["name"] == "New pooja"]) == 1, "one New pooja on the server")
    rows(page, "pooja-body").nth(new_pooja_rows(page)[0]).locator("button", has_text="Delete").click()
    wait_for(lambda: len(server_state()["poojas"]) == base_names, msg="back to the seeded poojas")


def t_quick_edits_end_on_the_server(page):
    section(page, "income")
    page.click('.page-switch[data-tab="poojas"]')
    row = page.locator("#pooja-body tr").first
    name = row.locator("input").first.input_value()
    box = row.locator("input[type=checkbox]").first
    for _ in range(3):
        box.click()
        time.sleep(0.1)
    want = box.is_checked()
    wait_for(lambda: next(p for p in server_state()["poojas"] if p["name"] == name)["variable"] == want, 8,
             "last quick edit on the server")


def t_pivots_hide_zero_items_but_keep_balances(page):
    section(page, "pivots")
    page.click("#pivot-yearly")
    page.wait_for_selector("#year-pivot-root .box")
    text = page.inner_text("#year-pivot-root")
    for hidden in ("Unused", "Idle", "Free"):
        check(hidden not in text, f"{hidden} (value 0) must not be listed")
    zero_rows = page.evaluate(
        """() => [...document.querySelectorAll('#year-pivot-root .pivot-group tbody tr, #month-pivot-root .pivot-group tbody tr')]
            .map((tr) => [...tr.querySelectorAll('td')].map((td) => td.textContent.trim()))
            .filter((c) => c.length === 3 && Number(c[2].replace(/,/g, '')) === 0)""")
    check(not zero_rows, f"zero-value item rows on screen: {zero_rows}")
    # A period with no transactions keeps opening and closing for both accounts; only the item lists are empty.
    for sel, val in (("#set-from", "2026-11-01"), ("#set-to", "2026-11-30")):
        page.fill(sel, val)
        page.dispatch_event(sel, "change")
    wait_for(lambda: server_state()["settings"]["dateFrom"].startswith("2026-11-01"), msg="range saved")
    page.wait_for_function("() => /Nov 2026/.test(document.getElementById('fy-line').textContent)")
    page.wait_for_function("() => document.querySelectorAll('#year-pivot-root .pivot-group').length === 0")
    boxes = page.inner_text("#year-pivot-root")
    check("Cash" in boxes and "Bank" in boxes, "opening/closing still show Cash and Bank")
    check(page.locator("#year-pivot-root .box").count() >= 4, "opening, income, expenses, closing boxes")
    for sel, val in (("#set-from", "2026-04-01"), ("#set-to", "2027-03-31")):
        page.fill(sel, val)
        page.dispatch_event(sel, "change")
    wait_for(lambda: server_state()["settings"]["dateTo"].startswith("2027-03-31"), msg="range restored")


def t_export_waits_for_a_save_in_flight(browser):
    page = open_page(browser, delay_put_ms=900)     # every save takes ~0.9 s, so one is always still on its way
    section(page, "income")
    page.click('.page-switch[data-tab="poojas"]')
    price = page.locator("#pooja-body tr").first.locator("input[type=number]").first
    name = page.locator("#pooja-body tr").first.locator("input").first.input_value()
    price.fill("77")
    time.sleep(0.7)                                   # past the 400 ms debounce: the first save is in flight
    price.fill("88")                                  # a second edit while it is still going
    with page.expect_download(timeout=30000) as dl:
        page.click("#btn-export")
    path = dl.value.path()
    wb = openpyxl.load_workbook(io.BytesIO(Path(path).read_bytes()), data_only=True)
    ws = wb["Poojas"]
    head = [str(c.value).lower() for c in ws[1]]
    pi, ni = head.index("price"), head.index("name")
    got = next(r[pi].value for r in ws.iter_rows(min_row=2) if r[ni].value == name)
    check(got == 88, f"the export must contain the last edit (price 88), got {got}")
    check(next(p for p in server_state()["poojas"] if p["name"] == name)["price"] == 88, "saved on the server too")
    check(not page.errors, f"page errors: {page.errors}")
    page.context.close()


def main():
    proc = start_server()
    try:
        with sync_playwright() as p:
            browser = p.chromium.launch()
            page = open_page(browser)
            page.set_default_timeout(15000)
            for name, fn in [
                ("boot shows the seeded books", t_boot),
                ("add an order, then delete it without reloading", t_add_then_delete_order_same_session),
                ("add an expense, then delete it without reloading", t_add_then_delete_expense_same_session),
                ("a refused save is retried slowly, fixing it saves at once", t_refused_save_retries_slowly),
                ("quick edits end on the server", t_quick_edits_end_on_the_server),
                ("pivots: no 0-value items, opening/closing always", t_pivots_hide_zero_items_but_keep_balances),
            ]:
                run(name, fn, page)
            if page.errors:
                RESULTS.append(("page errors", False, "; ".join(page.errors[:5])))
                print("FAIL page errors:", page.errors[:5])
            page.context.close()
            run("Export waits for a save that is still in flight", t_export_waits_for_a_save_in_flight, browser)
            browser.close()
    finally:
        proc.terminate()
    bad = [r for r in RESULTS if not r[1]]
    print(f"\n{len(RESULTS) - len(bad)}/{len(RESULTS)} passed")
    sys.exit(1 if bad else 0)


if __name__ == "__main__":
    main()
