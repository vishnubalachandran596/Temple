"""Donations (and any custom entry page) must show their rows on the first Yearly click.

The view switch sits inside the page. Redrawing while that button is focused used
to keep the empty daily table, so the rows appeared only after another tab was opened.
"""
from __future__ import annotations

import json
import sys
import threading
from pathlib import Path

from playwright.sync_api import sync_playwright

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))
import fake_server  # noqa: E402

PORT = 8804
BASE = f"http://127.0.0.1:{PORT}"


def seed():
    st = fake_server.fresh()
    st["pages"] = [
        {"id": "poojas", "name": "Poojas", "kind": "incomeItems", "sheet": "Poojas",
         "columns": [{"key": "name", "label": "Name", "role": "name"}]},
        {"id": "orders", "name": "Orders", "kind": "incomeEntries", "sheet": "Orders",
         "sourcePageId": "poojas",
         "columns": [{"key": "date", "label": "Date", "role": "date"},
                     {"key": "poojaId", "label": "Pooja", "role": "item", "combo": "items"},
                     {"key": "name", "label": "Name", "role": "person"}]},
        {"id": "donationTypes", "name": "Donation types", "kind": "incomeItems", "sheet": "DonationTypes",
         "columns": [{"key": "name", "label": "Name", "role": "name"}]},
        {"id": "donations", "name": "Donations", "kind": "incomeEntries", "sheet": "Donations",
         "sourcePageId": "donationTypes",
         "columns": [{"key": "date", "label": "Date", "role": "date"},
                     {"key": "typeId", "label": "Type", "role": "item", "combo": "items"},
                     {"key": "amount", "label": "Amount", "role": "amount"},
                     {"key": "name", "label": "Name", "role": "person"}]},
        {"id": "vazhiItems", "name": "Vazhipadu items", "kind": "incomeItems", "sheet": "VazhiItems",
         "columns": [{"key": "name", "label": "Name", "role": "name"},
                     {"key": "price", "label": "Price", "role": "price"}]},
        {"id": "vazhi", "name": "Vazhipadu", "kind": "incomeEntries", "sheet": "Vazhi",
         "sourcePageId": "vazhiItems",
         "columns": [{"key": "date", "label": "Date", "role": "date"},
                     {"key": "itemId", "label": "Item", "role": "item", "combo": "items"},
                     {"key": "name", "label": "Name", "role": "person"}]},
    ]
    st["rows"] = {
        "vazhiItems": [{"id": "1", "name": "Thali", "price": 10}],
        "vazhi": [{"id": "1", "date": "2026-05-02", "itemId": "1", "amount": 30,
                   "paymentMode": "Cash", "name": "VazhiSeen"}],
    }
    st["donations"] = [{
        "id": "9", "date": "2026-06-02", "typeId": "1", "amount": 75,
        "name": "DonorSeen", "paymentMode": "Cash",
    }]
    return st


def yearly_shows(page, group_name, panel_id, text):
    page.locator(".subtab", has_text=group_name).click()
    panel = page.locator(f"#{panel_id}")
    panel.wait_for(state="visible")
    page.locator(f"#{panel_id} button", has_text="Yearly").click()
    # The name is set on the input property, so match the live value.
    page.wait_for_function(
        """([panelId, text]) => [...document.querySelectorAll('#' + panelId + ' input')]
            .some((el) => el.value === text && el.offsetParent)""",
        arg=[panel_id, text],
        timeout=5000,
    )


def main():
    httpd = fake_server.ThreadingHTTPServer(("127.0.0.1", PORT), fake_server.H)
    threading.Thread(target=httpd.serve_forever, daemon=True).start()
    try:
        req = __import__("urllib.request").request.Request(
            BASE + "/__test/seed", data=json.dumps({"state": seed()}).encode(),
            headers={"Content-Type": "application/json"}, method="POST")
        __import__("urllib.request").request.urlopen(req).read()
        with sync_playwright() as p:
            browser = p.chromium.launch()
            page = browser.new_page()
            page.goto(BASE + "/")
            page.wait_for_selector("#app:not(.hidden)")
            page.wait_for_selector("#pooja-body tr")
            yearly_shows(page, "Donation types", "tab-donations", "DonorSeen")
            yearly_shows(page, "Vazhipadu items", "tab-vazhi", "VazhiSeen")
            # Leaving and coming back must still show the same rows.
            page.locator(".subtab", has_text="Poojas").click()
            yearly_shows(page, "Donation types", "tab-donations", "DonorSeen")
            browser.close()
    finally:
        httpd.shutdown()
    print("PASS donation and custom entry pages show on the first Yearly click")


if __name__ == "__main__":
    main()
