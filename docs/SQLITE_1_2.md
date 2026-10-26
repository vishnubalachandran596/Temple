# Temple Accounts 1.2.0: SQLite storage contract

Binding contract for every agent working on 1.2.0. Plan: Temple project doc `claude/Temple_SQLite_Release_Plan.md`.
Stack rules still apply (AGENTS.md): one Python file `app.py` (stdlib + openpyxl + cryptography only, `sqlite3` is stdlib), vanilla `web/`. Keep `from __future__ import annotations` (py3.9 compatible). Put `global NAME` at the top of functions that assign module globals.

## 0. Principles
- `data/temple.db` (SQLite, WAL, `PRAGMA user_version = 1`) is the only live store. `state.json` and `operating.xlsx` are never written as a live store any more.
- The server keeps an in-memory `STATE` dict with EXACTLY the shape the app already uses (settings, poojas, expenseItems, orders, donationTypes, donations, expenses). Pivots, Excel export, clash checks, Combine all keep working on that dict. The DB is the durable copy; every change is applied to DB (one transaction) and STATE together under `_state_lock`.
- All ids in JSON (API, STATE, page) are STRINGS of the DB integer (`"123"`). DB ids are `INTEGER PRIMARY KEY AUTOINCREMENT` (never reused). Page-side temporary ids are `"t<number>"` until the insert reply maps them.
- Array order = sheet order (insert "below" a row). DB column `pos REAL`; STATE arrays are sorted by `pos`; masters (poojas/expenseItems/donationTypes) stay alphabetical by English name as today.
- No foreign keys, no cascades. Each row stores a SNAPSHOT of the item it was entered against, so editing a master never changes old entries.

## 1. Row shape additions (STATE and API)
- orders: existing fields + `poojaName`, `poojaNameMl`, `frequency` (snapshot of the pooja at entry), `amountOverridden` (bool). `poojaId` stays as a plain reference used ONLY for the booking-clash grouping (it may point at a deleted master). `amount` is the snapshot price (or hand-typed for variable poojas).
- expenses: existing + `itemName`, `itemNameMl`, `amountOverridden` (bool).
- donations: existing + `typeName`, `typeNameMl`. No default amount and no override flag for donations.
- `amountOverridden` is true when the saved amount differs from the item's master price AT THE MOMENT THE ROW IS EDITED; it is cleared when the item is re-picked (amount resets to the price) or the amount equals the price. Master price edits never set it.
- Display name of a row = snapshot name (language-aware via `item_label`-style helper), falling back to the master looked up by id when the snapshot is empty. Pivots group by the snapshot ENGLISH name (a renamed pooja appears as two pivot rows; a Malayalam-only change does not split).
- The `Poojas`/`ExpenseItems`/`DonationTypes` masters keep their fields (name, nameMl, frequency, price, variable, duplicatesAllowed).

## 2. Drafts
- Add-row INSERTS immediately with placeholders (donation `amount` 0; order `poojaId` ""; etc.). Completeness rule (same as `validate_orders`): order = date + poojaId + paymentMode; donation = date + paymentMode; expense = date + itemId (person and remarks are optional details saved by later updates; Add pre-fills the first item so the row counts at once; rows held back by the old rule are promoted at startup).
- Server computes `draft` (incomplete). Drafts are stored in the DB but are NOT in the in-memory `STATE` lists used for pivots/export/Excel/clash/receipts (keep them in `DRAFTS = {"orders": {}, "expenses": {}, "donations": {}}`); `GET /api/state` returns them inside the arrays marked `"draft": true` so a reload shows the placeholder row; a row leaves draft when an update makes it complete.
- Receipt numbers are assigned ONLY when an order/donation first becomes complete (shared series, `settings.nextReceipt`, same transaction). Empty drafts (no user content) are deleted at startup.

## 3. HTTP API (all JSON; license rules unchanged: 403 `{"error":"Activation required."}` unless activated)
- `GET /api/bootstrap` (exists): add `"upgrading": bool`, `"upgrade": {"phase","done","total","message"}`; while upgrading `state` is null and `setup` false.
- `GET /api/upgrade-status` -> `{"upgrading":bool,"phase":str,"done":int,"total":int,"message":str,"error":str,"source":"excel|json|none"}`; always available (no licence needed).
- While upgrading every other `/api/*` (except bootstrap, upgrade-status, activate, focus, quit) returns `503 {"upgrading":true}`.
- `GET /api/state`: as today (+ drafts).
- `POST /api/ops` body `{"ops":[...]}`: ONE SQLite transaction; STATE changed only if the whole batch succeeds. Ops (processed in order):
  - `{"op":"insert","kind":"orders|expenses|donations|poojas|expenseItems|donationTypes","tmp":"t1","after":"<id or null>","row":{...fields}}`
  - `{"op":"update","kind":...,"id":"12","fields":{...changed fields only...}}`
  - `{"op":"delete","kind":...,"id":"12"}`
  - `{"op":"settings","fields":{...}}`
  Reply `200 {"ok":true,"ids":{"t1":"101"},"rows":{"orders":{"101":{full row}}},"masters":{"poojas":[...],"expenseItems":[...],"donationTypes":[...]}(only kinds touched),"settings":{...},"clashes":{"orderId":"partnerOrderId"},"meta":{...}}`. `rows` carries every row whose server-decided fields changed (receiptNo, draft, snapshots, amountOverridden, pos).
  On a rule violation (unique master names, bad kind, missing id...) `400 {"error":"...","op":index}` and NOTHING is applied. Booking clashes are NOT errors: the edit is stored and reported in `clashes`; Export/Combine refuse while clashes exist (message as today).
- `PUT /api/state` (kept for Create/Import/replace paths and tests): replaces everything in one transaction (`Store.replace_all`).
- `POST /api/apply` body `{"kind":"pooja|expenseItem|donationType","id":"12","dateFrom":"YYYY-MM-DD","dateTo":"YYYY-MM-DD","overwriteOverridden":false,"dryRun":true}` -> `{"ok":true,"count":N,"skipped":K,"changes":[...short sample...],"clashes":{...}}`. dryRun=false first calls `take_backup("before-apply")`, then one transaction updates matching rows in range (orders by `date`, expenses by `date`, donations by `date`) copying name, nameMl, (orders: frequency) and, for poojas/expenseItems, price into `amount` — skipping rows with `amountOverridden` unless `overwriteOverridden`. Match rows by reference id (`poojaId`/`itemId`/`typeId`); also match rows whose snapshot English name equals the master's PREVIOUS name is NOT done (id only).
- `POST /api/save-excel`, `GET /api/export`, `/api/combine`, `/api/import`, `/api/open-another`, `/api/create*`, `/api/backup`, `/api/quit`, `/api/focus`: keep working; `/api/reload-excel` is REMOVED (no live Excel read-back; the page must not call it).

## 4. SQLite schema (guideline; agents may add indexes/columns, not drop these)
`settings(key PRIMARY KEY, value)` JSON values. `poojas`, `expense_items`, `donation_types` (id, pos, name, name_ml, + their fields). `orders`, `expenses`, `donations`: one column per STATE field (snake_case) + `pos REAL`, `draft INTEGER`, `extra TEXT` (JSON of any unknown fields so nothing is lost). Indexes on `date`, and `pooja_id`/`item_id`/`type_id`. Meta in `settings` (`schema`, `migrated_from`, `migrated_at`).

## 5. Migration (first launch after update, `Store.migrate_if_needed()`)
1. Trigger: `temple.db` missing/empty (no `schema` meta). Source: `data/operating.xlsx` FIRST (`parse_workbook`), else `data/state.json` (`normalize_state`), else nothing (fresh install -> setup screen). NO merging of the two. Entry sheets are read in sheet order (row order = book order; no rowOrder column); a legacy date-sorted Excel uses state.json only as an order hint. After verification `state.json` is deleted (a copy stays in `backups/pre-sqlite_*`).
2. Back up both files untouched to `data/backups/pre-sqlite_<timestamp>/`. Never delete the old files.
3. Fill snapshots from the then-current masters on every row (so screens look the same), assign new integer ids to masters and rows in sheet order (map old string ids -> new ids, remap `poojaId`/`itemId`/`typeId`), preserve `receiptNo` and `settings.nextReceipt` exactly, set `pos`.
4. Everything in ONE transaction into a TEMP db file (`temple.db.migrating`), verify (row counts per table, sum of amounts per table, set of receipt numbers, masters count, `PRAGMA integrity_check`) against the source dict, then atomically rename to `temple.db`. Any failure: delete the temp file, record the error, fall back to the other source (excel -> json); if both fail show a fatal message (old files untouched).
5. Runs in a background thread started in `main()` BEFORE the window opens; the window opens immediately and the page shows an "Upgrading your data..." animation, polling `/api/upgrade-status`; progress counts rows.
6. Data location logic (`data_dir()`) unchanged.

## 6. Excel and backups
- Excel is ONE-WAY: `operating.xlsx` (reference copy) is rebuilt in a background thread after transactions (at most every 5 s) and once on window close; the first snapshot of each day is also copied to `data/backups/operating_YYYYMMDD.xlsx` (keep 30 days). Never read back; `maybe_reload_excel` is deleted. Transaction tracking lives in `settings` rows (`last_txn_id`, `last_txn_time`, `last_excel_txn_id`, `last_excel_time`, `last_export_txn_id`, `last_export_file`); Export rebuilds only if something changed since the last export, otherwise it reuses the last file.
- Rolling DB backups: SQLite backup API to `data/backups/temple_YYYYMMDD_HHMMSS.db` at most every 10 minutes while editing and on close, keep the last 5.
- `build_workbook` uses row snapshots for names (fallback to masters) and pivot grouping by snapshot name; Orders/Expenses/Donations sheets gain `poojaName`/`itemName`/`typeName` from the snapshot (already columns) and `amountOverridden` helper columns are NOT exported.
- `parse_workbook` (Open / migration) maps rows to masters by id, then by name; snapshot fields come from the row's name columns, else the master.
- Slow-operation log: any ops/migration/export step over 500 ms is appended to `temple.log` (`slow <name> <ms>`).

## 7. Combine
Same checks as today (list ALL failures; add every row, no duplicate skipping). One transaction: `take_backup("before-combine")`, union masters by name, insert the other file's rows as-is with their snapshots, continue receipt numbers, rollback on any failure. Then STATE rebuilt from DB.

## 8. Page (web/app.js)
- Keep the whole-state client model. Saving becomes a DIFF: keep `lastSaved` (id -> JSON string per row/master, plus settings). `scheduleSave` (400 ms) computes inserts (rows with `t` ids), updates (changed fields only) and deletes, posts ONE `/api/ops` batch; Add-row clicks flush inserts immediately (no 400 ms wait). Maintain a strict queue (one request at a time), map temp ids from replies (and re-key the row in `state` + DOM), merge server-decided fields from `rows`, never overwrite a field the user edited after the request was sent.
- Remove all master -> existing-row propagation (price changes, names) and the re-derive at render (`o.amount = pooja.price`). Picking a pooja/item/type on a row COPIES snapshot fields (name, nameMl, frequency, price/amount) onto the row. Set `amountOverridden` per section 1.
- Pivots and row displays use the snapshot name with fallback to master; pivots group by snapshot English name.
- Upgrading screen: while `/api/bootstrap` reports `upgrading`, show the animated "Upgrading your data" panel and poll `/api/upgrade-status` every 400 ms, then reload the bootstrap.
- Each master row (Poojas / Expense items; Donation types too) gets an "Apply to existing entries" button -> dialog: date range PRE-FILLED from the page From/To, live preview from `/api/apply` dryRun ("N entries will change, K kept because their amount was edited by hand"), checkbox "also overwrite hand-edited amounts" (not for donation types), Apply button (busy shield while running), result banner. English UI strings only (chrome stays English).
- Remove the focus-time `/api/reload-excel` call.

## 9. Tests (tests/ + scratchpad e2e)
pytest suite (no network): store CRUD + ops atomicity, drafts and receipts, snapshot independence, apply-to-existing (range, overridden skip, dry run), migration (excel-first, json fallback, kill/corrupt mid-way, counts+sums+receipts identical, idempotent), Combine rollback, backups, one-way Excel. Playwright e2e against `python3 app.py` (TEMPLE_NO_BROWSER=1, port from TEMPLE_PORT): add/edit/delete rows of each type, Malayalam, scope views, pivots, Apply dialog, Combine, Export, reload persistence, upgrade screen with a legacy 10k data dir.


## Print, type filters, donation type (1.2.0)
- Header Print icon -> `POST /api/print-excel` with the page model (entry tabs: all rows of the day/month/year in view, narrowed by the type filter; pivots/masters: the visible tables). Result is an .xlsx (also copied to `data/exports/` so the app window's save dialog can offer it). No PDF.
- Orders / Donations / Expenses have a type filter (pooja / donation type / expense item); new rows start as the filtered type. Pivots (Daily/Monthly/Yearly) have a donation-type filter.
- Donation type is mandatory: untyped donations become "General" (created if missing) on load/migration; pivots label them General.
- Scope filtering resolves day/month once per render (a per-row month lookup made the Monthly view take 35 s at 10k rows).