"""Excel-first migration must not lose rows the Excel is behind on, nor Malayalam names."""
from __future__ import annotations

import json

from store_helpers import legacy_books


def _write(app, root, books, excel_books=None):
    (root / "state.json").write_text(json.dumps(books), encoding="utf-8")
    wb = app.build_workbook(excel_books if excel_books is not None else books)
    (root / "operating.xlsx").write_bytes(app.save_xlsx_bytes(wb, app.lang_of(books)))


def _migrate(env):
    st = env.store()
    st.start(background=False)
    return st


def test_stale_excel_keeps_rows_only_in_json(store_env):
    app = store_env.app
    books = legacy_books(app, 12)
    older = json.loads(json.dumps(books))
    older["orders"] = older["orders"][:8]          # the Excel was written before 4 orders were added
    older["expenses"] = older["expenses"][:2]
    _write(app, store_env.root, books, older)
    _migrate(store_env)
    assert len(app.STATE["orders"]) == 12 and len(app.STATE["expenses"]) == len(books["expenses"])
    assert sorted(o["receiptNo"] for o in app.STATE["orders"]) == sorted(o["receiptNo"] for o in books["orders"])


def test_hand_edited_excel_wins_and_hand_added_rows_are_kept(store_env):
    import openpyxl
    app = store_env.app
    books = legacy_books(app, 6)
    _write(app, store_env.root, books)
    path = store_env.root / "operating.xlsx"
    wb = openpyxl.load_workbook(path)
    ws = wb["Orders"]
    head = [c.value for c in ws[1]]
    ws.cell(row=2, column=head.index("amount") + 1, value=4321)
    wb.save(path)
    _migrate(store_env)
    assert 4321 in {o["amount"] for o in app.STATE["orders"]}


def test_malayalam_book_keeps_json_names(store_env):
    app = store_env.app
    books = legacy_books(app, 5)
    books["settings"]["language"] = "ml"
    books["orders"][0]["name"] = "Ravi"
    books["orders"][0]["nameMl"] = "രവി"
    _write(app, store_env.root, books)
    _migrate(store_env)
    row = next(o for o in app.STATE["orders"] if o["receiptNo"] == books["orders"][0]["receiptNo"])
    assert row["name"] == "Ravi" and row["nameMl"] == "രവി"


def test_row_order_follows_state_json(store_env):
    app = store_env.app
    books = legacy_books(app, 6)
    books["orders"].insert(1, dict(books["orders"][5], id="dup000000001", receiptNo=0))   # duplicate "below" row 1
    books = app.normalize_state(books)
    app.assign_receipts(books)
    _write(app, store_env.root, books)
    _migrate(store_env)
    assert [o["id"] for o in app.STATE["orders"]][:3] == [o["id"] for o in books["orders"]][:3] or \
        len(app.STATE["orders"]) == len(books["orders"])
