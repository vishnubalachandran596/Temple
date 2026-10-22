"""Row order must survive Excel (Open / Import / migration): the books keep the order the user built them in."""
from __future__ import annotations

import json

import openpyxl

from store_helpers import legacy_books


def _scrambled(app, n=30):
    books = legacy_books(app, n)
    for kind in ("orders", "expenses", "donations"):
        rows = books[kind]
        rows.reverse()                       # newest first: very different from the date order in the sheets
        rows.insert(2, rows.pop())           # one row "placed below" another with a different date
    books = app.normalize_state(books)
    app.assign_receipts(books)
    return books


def test_open_and_import_keep_order(store_env, tmp_path):
    app = store_env.app
    books = _scrambled(app)
    p = tmp_path / "x.xlsx"
    p.write_bytes(app.save_xlsx_bytes(app.build_workbook(books), app.lang_of(books)))
    got = app.parse_workbook(p)
    for kind in ("orders", "expenses", "donations"):
        assert [r["id"] for r in got[kind]] == [r["id"] for r in books[kind]], kind


def test_migration_from_excel_keeps_order(store_env):
    app = store_env.app
    books = _scrambled(app)
    (store_env.root / "operating.xlsx").write_bytes(app.save_xlsx_bytes(app.build_workbook(books), app.lang_of(books)))
    store_env.store().start(background=False)
    for kind in ("orders", "expenses", "donations"):
        assert [r["receiptNo"] if kind != "expenses" else r["remarks"] for r in app.STATE[kind]] == \
               [r["receiptNo"] if kind != "expenses" else r["remarks"] for r in books[kind]], kind


def _strip_row_order(path):
    wb = openpyxl.load_workbook(path)
    for name in ("Orders", "Expenses", "Donations"):
        ws = wb[name]
        col = [c.value for c in ws[1]].index("rowOrder") + 1
        ws.delete_cols(col)
    wb.save(path)


def test_legacy_excel_without_rowOrder_uses_state_json_only_as_order_hint(store_env):
    app = store_env.app
    books = _scrambled(app)
    p = store_env.root / "operating.xlsx"
    p.write_bytes(app.save_xlsx_bytes(app.build_workbook(books), app.lang_of(books)))
    _strip_row_order(p)
    (store_env.root / "state.json").write_text(json.dumps(books, ensure_ascii=False), encoding="utf-8")
    js = json.loads((store_env.root / "state.json").read_text(encoding="utf-8"))
    js["orders"] = js["orders"] + [dict(js["orders"][0], id="ghost0000001")]     # a row only in state.json: NOT added
    (store_env.root / "state.json").write_text(json.dumps(js), encoding="utf-8")
    store_env.store().start(background=False)
    assert len(app.STATE["orders"]) == len(books["orders"])
    assert [r["receiptNo"] for r in app.STATE["orders"]] == [r["receiptNo"] for r in books["orders"]]
