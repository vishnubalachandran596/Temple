# Temple Accounts — agent rules

Canonical context for Cursor, Claude, and humans. Read this before changing code.

General local accounts app for pooja income and expenses. Double-click starts a server on **http://127.0.0.1:8765** and opens a browser tab.

Remote: `git@github.com:vishnubalachandran596/Temple.git` (`main`).

Also loaded as:

- Cursor workspace agent file (`AGENTS.md`)
- Claude Code (`CLAUDE.md`, `.claude/agents/`, `.claude/skills/`)
- Cursor project rules / agent / skill (`.cursor/rules/`, `.cursor/agents/`, `.cursor/skills/`)
- GitHub Copilot (`.github/copilot-instructions.md`)
- Gemini (`GEMINI.md` → this file)

---

## Guardrails (do not violate)

- Do **not** change the stack without asking (no Flask/FastAPI/npm/React/File System Access API).
- Do **not** commit `data/`, Excel, `.venv`, `dist/`, logs, devotee names, amounts, or any private key.
- Do **not** force-push `main`. Commit / push / tag only when asked.
- Do **not** add a private key or shared secret anywhere in the repo (licensing is public-key only, see *Licensing*).
- Do **not** overwrite `operating.xlsx` on Export. Do not add Restore-from-source.
- Do **not** let live Excel reload change `settings.language` or snap combo ids / `name`/`nameMl` to display labels. Only **Open / Import** replaces those from a workbook.
- Do **not** put `.combo-list` inside `.table-wrap`. Do not remount `#flt-lang` when `dataset.id` already matches `settings.language`.
- UI chrome stays English. Malayalam is **sheet content** only.
- Test UI against `python3 app.py` on port 8765, not the frozen `.app` (it serves bundled old JS). Kill whatever already owns 8765 first.

---

## Architecture

```
web/ (index.html, app.js, styles.css)
        HTTP 127.0.0.1:8765
                │
             app.py   ThreadingHTTPServer
                │
     ┌──────────┼──────────┐
     │          │          │
state.json  operating.xlsx  license.json
 (truth)     (live copy)    (licence key)
```

| Path | Role |
|------|------|
| `app.py` | Whole backend: server, JSON/Excel read and write, rules, pivots data, licence check, quit, packaging paths (code map below) |
| `config/licence_keys.json` | Public Ed25519 key(s) for licence verification (no secrets). Bundled into builds |
| `tests/` | pytest suite for licensing (`test_licence.py`, `licence_helpers.py`) |
| `web/` | UI (served as static files) |
| `scripts/version.py` | Reads the app version from the release branch/tag name (`release/1.2.0` gives `1.2.0`) and writes the git-ignored `app_version.py` at build time. There is no VERSION file in the repo |
| `packaging/linux/build-deb.sh` | Builds the Linux `.deb` (source + launcher, uses the distro's Python; no PyInstaller) |
| `build.sh` | Local Windows build (folder `dist/TempleAccounts/`) |
| `build-mac.sh` | Local Mac `.app` (`TempleAccounts.app`) |
| `TempleAccounts.spec` | Mac onedir bundle |
| `.github/workflows/build-windows.yml` | Job **Build apps** — push to a `release/**` branch → tag `latest` (never `main`) |
| `.github/workflows/release.yml` | Job **Release versioned apps** — tag `release/x.y.z` |

**Stack:** one Python file + vanilla web. Python **stdlib HTTP**. Dependencies (`requirements.txt`): `openpyxl` (reading workbooks), `cryptography` (licence signature check), `pywebview` (native window, Windows/Mac only), `pyinstaller` (builds). Excel is **written** by the app's own raw-XML writer, not openpyxl.

Python **3.9** on the author’s Mac: keep `from __future__ import annotations`. Put `global NAME` at the **top** of any function that assigns a module global.

`data/` lives next to the exe / next to `TempleAccounts.app` (parent of the `.app` bundle), or next to `app.py` in dev. If that folder is not writable on Mac, use `~/Library/Application Support/TempleAccounts`.

SQLite (`data/temple.db`) is the source of truth from 1.2.0 (see *Storage (1.2.0)*). Excel is a one-way reference copy.

1. First run: **Create new** (empty pooja and expense lists; opening cash/bank 0; temple name blank) or **Use existing** (user workbook, parsed once into the DB).
2. Every UI change is one `POST /api/ops` (insert / update / delete by id) applied in a single SQLite transaction; `state.json` is no longer written.
3. `operating.xlsx` is rebuilt in the background (about 60 s after the last edit and on close) for reference only and is never read back (no focus reload).
4. **Export** builds a **new** xlsx from the current data. It must not overwrite `operating.xlsx`.

Seeded masters are empty. Opening cash/bank start at 0. Header **From / To** is a view/export filter (`settings.dateFrom` / `dateTo`); it does not delete rows.

### Code map (where things live)

**`app.py`** (single file, top to bottom): constants and transliteration (`transliterate_ml/en`, `_phonetic_*`, `person_stored/label`, vocab tables `NAKSH_ML`, `PAY_ML`, `NAME_ML`) · master names (`item_label`, `fill_item_ml`, `split_master_names`) · paths (`app_dir`, `web_dir`, `config_dir`, `data_dir`, `state_path`, `operating_path`, `license_path`) · **licensing** (`LicenceError`, `raw_machine_id`, `device_hash`, `licence_keys`, `verify_licence`, `licence_info`, `stored_licence`, `license_is_valid`, `save_license`) · state (`seed_state`, `normalize_state`, `load_state_from_disk`, `save_state`, `write_operating_excel`, ``Store` (SQLite), `UPGRADE``) · rules and maths (`period_bounds`, `clash_partners`, `validate_orders`, `assign_receipts`, `opening_at`, `apply_flow`, `month_flow*`, `period_boxes`, `months_in_period`, financial-year helpers) · Excel writer (`XFormula`, `XSheet`, `XBook`, `_pivot_cache_xml`, `_pivot_table_xml`, `save_xlsx_bytes`, `build_workbook`, `excel_font_name`) · Excel reader (`sheet_maps`, `parse_workbook`, `_parse_open_workbook`, `as_str/as_float/as_bool`) · export and combine (`state_for_export`, `take_backup`, `combine_problems`, `merge_states`) · HTTP (`Handler.do_GET/do_PUT/do_POST`, `parse_multipart`, `public_meta`) · process (`_shutdown`, `open_browser`, `configure_stdio`, `main`, `handle_cli` = only `--device-id`).

**`web/app.js`** (one IIFE): i18n, transliteration and person helpers · period and opening-balance maths (`inPeriod`, `openingAt`, `applyFlow`, `setPeriodOpeningField`) · `combo()` searchable dropdown · API and autosave (`api`, `mergeById`, `scheduleSave`, `saveNow`, `runSave`, `applySaved`) · Poojas and Expense items tables · Orders/Expenses tables with Daily/Monthly/Yearly scope (`mountScope`, `setView`, `renderScoped`, `orderRow`, `expenseRow`, `periodCell`, clash marking) · Pivots (`renderDayPivot`, `renderMonthPivot`, `renderYearPivot`) · header (`paintTemple`, `paintOpening`) · busy shield and `flushEdits` · Combine Data screens · Malayalam keyboard (`buildKeyboard`, `kbdType`) · Start form (`showStartForm`) · upload/open · licence UI (`renderLicenceStatus`, `showActivateScreen`, `submitActivate`) and `boot()`.

**`web/index.html`** overlays: `#lock-screen`, `#activate-screen`, `#setup-screen`, `#start-screen`, `#busy-screen`, `#combine-screen`, `#ml-kbd`; then `#app` with the header, `#banner`, five tab panels. **`web/styles.css`**: light theme only.

### HTTP API (all on 127.0.0.1:8765; all responses `Cache-Control: no-store`)

| Method and path | Licence needed | Purpose |
|---|---|---|
| GET `/`, `/index.html`, `/styles.css`, `/app.js` | no | static UI |
| GET `/api/bootstrap` | no | `{activated, deviceId, version, setup, state, meta, pivots, licence, upgrading, upgrade}` (`state` is null while upgrading) |
| GET `/api/upgrade-status` | no | `{upgrading, phase, done, total, message, error, source}`; the page polls it during the first-launch migration |
| POST `/api/activate` | no | `{key}` → verify, store; failure 400 `{error, code}` (English) |
| POST `/api/quit` | no | save and stop the server |
| GET `/api/state` | yes | current state (+ draft rows marked `draft:true`) |
| POST `/api/ops` | yes | the page's saving path: `{ops:[insert/update/delete/settings]}` in ONE SQLite transaction (400 + op index, nothing applied, on a rule violation); reply has real ids, server-decided fields, masters, clashes |
| PUT `/api/state` | yes | replace everything in one transaction (Create/Import/tests); normalise, validate, assign receipts |
| POST `/api/apply` | yes | "Apply to existing entries": `{kind,id,dateFrom,dateTo,overwriteOverridden,dryRun}`; backup first, one transaction |
| GET `/api/export` | yes | new workbook for the From–To range (never overwrites `operating.xlsx`) |
| POST `/api/print-excel` | yes | Excel of the page on screen (JSON model in, .xlsx out; copy kept in `data/exports/`) |
| POST `/api/create` | yes | Create new Excel (empty masters) |
| POST `/api/import`, `/api/open-another` | yes | Use existing Excel / header Open (multipart `file`) |
| POST `/api/combine` | yes | merge another Temple workbook after checks (backup first) |
| POST `/api/save-excel`, `/api/backup`, `/api/create-replace` | yes | exist but the UI does not call them |

### Storage (1.2.0: SQLite)

- `data/temple.db` (SQLite, WAL, `synchronous=FULL`, `PRAGMA user_version=1`) is the ONLY live store. `state.json` and `operating.xlsx` are never read back after the first launch. Full contract: `docs/SQLITE_1_2.md`.
- The server keeps an in-memory `STATE` dict in the shape below for pivots, export, clash checks and Combine; each change is applied to the DB (one transaction) and `STATE` together under `_state_lock`. Ids are INTEGER AUTOINCREMENT in the DB and strings of those integers in JSON.
- Add-row INSERTS a placeholder row at once (a draft until it has the mandatory fields; receipts are assigned when a row first becomes complete). Field edits are UPDATEs by id, Delete is by id. No foreign keys: each order/expense/donation stores a SNAPSHOT of its pooja/item/type (name, nameMl, frequency, price) so editing a master never changes old entries; `amountOverridden` marks hand-typed amounts; the per-master "Apply to existing entries" button (date range, dry-run preview) copies the new values onto old rows and keeps overridden amounts unless told otherwise.
- First launch after the update: `Store.migrate_if_needed()` builds `temple.db` from `operating.xlsx` (first) merged by id with `state.json` (rows only in one of them are kept; JSON names win in Malayalam books), verifies counts/sums/receipts/integrity in a temp file, then renames it into place. The old files are copied to `backups/pre-sqlite_<time>/` and never deleted. The page shows an "Upgrading your data" screen meanwhile.
- `operating.xlsx` is a one-way reference copy (rebuilt about 60 s after the last edit and on close; first of each day also kept in `backups/`). Rolling DB backups in `backups/temple_*.db` (last 5). Slow operations (over 500 ms) are logged to `temple.log`.
- Downgrading to 1.0.x / 1.1.x is not supported: an old version loads the stale `state.json` from before the upgrade.

### Data model (in-memory `STATE`, the shape the page and API use; ids are strings)

- `settings`: `templeName`, `fyStart` (books start), `dateFrom`, `dateTo`, `openingCash`, `openingBank`, `periodOpenings` (`{ "YYYY-MM-DD": {cash, bank} }`), `nextReceipt`, `language` (`en`|`ml`).
- `poojas[]`: `id`, `name`, `nameMl`, `frequency` (`one|day|month|year|duration`), `price`, `variable`, `duplicatesAllowed`. `expenseItems[]`: `id`, `name`, `nameMl`, `price`, `variable`. Both sorted by English name.
- `orders[]`: `id`, `date`, `receiptNo`, `poojaId`, `periodStart`, `periodEnd`, `amount`, `name`, `nameMl`, `nakshathra`, `paymentMode`, `refNumber`. `donationTypes[]`: `id`, `name`, `nameMl` (alphabetical, unique, like expense items). `donations[]`: `id`, `date`, `receiptNo`, `typeId` (a donation type, optional for old data), `amount` (any), `name`/`nameMl` and `nakshathra` (both optional), `paymentMode`, `refNumber`, `remarks`; no pooja. `expenses[]`: `id`, `date`, `itemId`, `amount`, `person`, `personMl`, `remarks`, `paymentMode`.
- `normalize_state()` is the single place that coerces and defaults everything. The server does not recompute amounts (the UI does).

### Feature index (what the app does, and where it is described)

| Feature | Where |
|---|---|
| Offline licence activation (Ed25519, device-bound, `.lic` file, Buy button, Licence info) | *Licensing* below |
| Create new / Use existing Excel, Start form, Open | *Architecture* above, *Product rules* |
| Poojas and Expense items masters (alphabetical, unique names) | *Product rules* |
| Orders and Expenses, Daily/Monthly/Yearly views, receipts, duplicate rows, clash blocking | *Product rules* |
| Autosave (diff to `/api/ops`, 400 ms; inserts at once), SQLite store, one-way Excel copy, upgrade screen, Apply to existing entries | *Storage (1.2.0)* |
| Opening cash/bank per period, locked fields, double-click to change | *Product rules* |
| Pivots Daily/Monthly/Yearly (UI) and native PivotTables (Excel) | *Product rules* |
| Combine Data (merge another workbook, backup, full mismatch list) | *Product rules* |
| Export (new workbook, busy loader) | *Product rules* |
| English/Malayalam display, transliteration, Malayalam keyboard (ക) | *Product rules* |
| Single tab (BroadcastChannel) and single process (port bind) | *UI conventions* |
| Quit button, logging to `temple.log` when windowed | *Packaging* |
| Builds and releases (`latest` on push, versioned on tag) | *Packaging and releases* |

### Testing

- `python -m pytest tests -q` runs the licence, donation, Excel, snapshot, SQLite store, migration (Excel first / JSON fallback / merge / corruption) tests with a throwaway keypair (`tests/licence_helpers.py` points the app at a temp config and data dir via `TEMPLE_LICENCE_KEYS` and `TEMPLE_DATA_DIR`). Both CI workflows run it before building.
- Other env hooks: `TEMPLE_PORT`, `TEMPLE_NO_BROWSER=1`.
- Browser tests: `python3 tests_ui/test_front.py` drives `web/` against a fake server with Playwright (needs `pip install playwright` and a chromium; CI installs it). Migration and 10k-volume checks used throwaway scripts against `python3 app.py` with `TEMPLE_DATA_DIR`, `TEMPLE_LICENCE_KEYS`, `TEMPLE_PORT`, `TEMPLE_NO_BROWSER=1`.

---

## Licensing (offline Ed25519)

The app verifies a signed licence key fully offline (`verify_licence()` in `app.py`, `cryptography` package). It holds only **public** keys: `config/licence_keys.json` = `{"keys": {"<kid>": "<base64 raw 32-byte Ed25519 public key>"}}`, bundled by PyInstaller (`--add-data config`). Entries starting with `REPLACE` are placeholders; the app then says "Licence keys are not configured in this build." Several kids may coexist (rotation: add a new entry, keep the old one).

- **Device ID** = full 64-hex SHA-256 of `"temple-accounts|" + raw machine id` (Windows `MachineGuid`, macOS `IOPlatformUUID`, Linux `/etc/machine-id` for dev/tests). `python3 app.py --device-id` prints it.
- **Key** = `"VBL1-" + base64url(payload) + "." + base64url(signature)`, no padding. Payload = compact JSON, sorted keys: `dev, iat, kid, lic, prod="temple-accounts", v=1`. An old optional `ver` field is ignored. Signature = Ed25519 over `b"vb-licence/v1\n" + payload_bytes`. A `.lic` file holds the same text.
- **Checks, in order**: format, kid, signature, product, device, `iat` not in the future (5 min skew). Errors are English only.
- The website signs keys with a private key that exists only on the server. **This repo never holds a private key or shared secret.** Do not add one, and do not write a key generator here (tests create a throwaway keypair in `tests/licence_helpers.py`).
- `license.json` in the data folder stores the key; it is re-verified on every launch and API call, so a copied file fails on another computer. All APIs except `/api/bootstrap`, `/api/activate`, `/api/quit` return 403 until valid.
- **One key covers every release and every build** (direct download, Microsoft Store, Mac) on the same computer; the app version is not checked. Keys are per computer only. Rotating keys: add the new kid and public key to the config.
- Tests: `python -m pytest tests -q` (run in CI before building).

**Temple Expert agent** (answers questions about features, rules, licensing, packaging and pricing from these docs): `.claude/agents/temple-expert.md`, `.cursor/agents/temple-expert.md`. Keep its quick facts in sync when the rules above change.

When bumping a release:

1. Nothing to edit: the version is read from the branch/tag name at build time (`scripts/version.py`); `app.py` reports `dev` when run from source. Never add a VERSION file or an `APP_VERSION = "1.x.y"` literal back.
2. Commit on `main`, then push that commit to a **release branch named `release/X.Y.Z` plus an optional suffix** (`git push origin main:release/1.1.0-latest`; the suffix keeps it from sharing the tag's name). The version inside the app is the `X.Y.Z` part. A branch that does not start `release/X.Y.Z` fails the build on purpose — this ships unversioned `latest`: `TempleAccounts-windows.zip` + `TempleAccounts.app.zip`. Pushing `main` alone builds nothing.
3. Tag `release/1.1.0` (exactly `release/X.Y.Z`, no suffix; the tag name is the version) and push the tag (ships `TempleAccounts-1.1.0-windows.zip` + `TempleAccounts-1.1.0.app.zip`). Re-releasing an existing tag means force-moving it; the repo's push policy may refuse that, in which case delete the tag on GitHub first.
4. Only a change of the **major** number invalidates existing keys.

---

## Product rules

**Tabs:** Poojas, Expense items, Donation types, Orders, Donations, Expenses, Pivots.

- Pooja **names** unique. Expense item **names** unique.
- Booking uniqueness is by **pooja + overlapping period**, not by name of devotee. `frequency === "one"` or `duplicatesAllowed` skips the clash check. Period: one/day = that date; month = that calendar month; year = that year; duration = start–end. Clash rows get `.row-bad`; whole-state save is blocked until fixed.
- Order **name** and **nakshathra** are optional. An order needs date, pooja and payment. Expenses: if the user started one (person/remarks) it must have date, item, person, remarks.
- **Duplicate** (copy icon, right of each Orders / Expenses row) inserts a copy directly below with a new id (and a new receipt number on save).
- No Save button. Autosave debounce ~400ms once mandatory fields are filled; `#save-status` shows ✓ Saved.
- Order amount is always copied from the pooja price and is read-only. Changing the pooja (or its price) updates those orders. Expense amount is read-only when the item is not variable, and copied from the master when chosen.
- Payment: **Cash** is cash; anything else (Bank, UPI, Cheque) is bank for opening/closing boxes.
- Date range filters Orders, Expenses, Pivots, and **Export** only. `state.json` and `operating.xlsx` keep every order and expense. Export writes a new workbook with in-range rows and opening rolled to From.
- Pivots list **every month** from From through the last order/expense in the period (months with no entries still appear), and **every pooja / expense item** (zero rows included). Opening cash/bank sit on top of each pivot; income, expenses, closing cash/bank sit below the tables.
- **Row state is always visible in the row itself (red, with the reason on hover, plus a red note above the table):** FAILED (the save was refused or lost: `row-failed`, stays red until a retry succeeds), UNSAVED (the row differs from what the server holds, e.g. just edited or new; compared with `lastSaved`, so it survives tab/view switches) and DRAFT (stored but incomplete: order date+pooja+payment, donation date+type+payment, expense date+item only, with the missing fields named; Add pre-fills the first expense item). Drafts are left out of totals, pivots, export and print; the export/print banner says how many rows were skipped. Selecting (focusing) a red row shows its reason as a red message in the banner on top (not on buttons, so the click is never swallowed by a layout shift); a failed save also names the reason there. Print includes the opening and closing cash/bank boxes.
- **Daily pivot** (Pivots → Daily, the first button; Monthly stays the default view): pick a day (combo of days in the period that have orders or expenses, newest by default; ‹ › step between them; type `2026-10-14` or `14/10` to jump) and see every order (receipt, pooja, period, name, nakshathra, payment, amount) and every expense (item, person, remarks, payment, amount) of that day, with opening cash/bank on top (`openingAt(day)`, honours `periodOpenings`) and income, expenses, closing cash/bank below. Pooja/expense filters narrow the rows and the Income/Expenses boxes; closing cash/bank always cover the whole day. The Excel equivalent is the `Pivots` sheet (see below).
- Frequency values (`one`, `day`, `month`, `year`, `duration`) are **never translated**. Pooja/expense names, devotee/person names and nakshathra translate both ways (Malayalam typed → English stored/shown; English typed → Malayalam shown).
- **Donation types** (tab after Expense items): name list like Expense items (Latin + Malayalam name, sorted A-Z, unique); a type that has donations cannot be deleted. Excel sheet `DonationTypes`; `Donations` carries `typeId`/`typeName`.
- **Donations** (tab between Orders and Expenses): same Daily/Monthly/Yearly views, duplicate and delete as Orders (new rows get the working day and the first type; Add is disabled in Monthly/Yearly), a **Donation type** dropdown (alphabetical) but no pooja or period: the amount is typed freely, name and nakshathra may stay empty, plus a Remarks column. Donations count as income everywhere (`income_rows()` on the server, `incomeRows()` in `app.js`): cash/bank balances by payment channel, month/year pivots (a separate **Donations** section under the pooja income table, one row per donation type, alphabetical, untyped ones as General; hidden when a pooja filter is set), the Daily pivot (listed with the orders), Combine Data, Export. They share the receipt-number series with orders.
- **Orders / Expenses views** (Daily · Monthly · Yearly switch, Daily default): only the chosen day/month/period is rendered (chunked, 100 rows, "Show more"), so saves stay fast. **+ Add** works in Daily only and stamps the working day on every date field; it is disabled with a hint in Monthly/Yearly. Pooja / expense-item lists are always sorted alphabetically by English name (client `sortMasters`, server `normalize_state`).
- **Combine Data** (header button, `POST /api/combine`): confirmation with a red "not reversible" line, saves current state, takes `backups/before-combine_<ts>.json/.xlsx`, then merges another Temple workbook. Refuses (listing EVERY failed check) unless From, To, Books start, effective opening cash/bank at From, `periodOpenings`, pooja frequency/price and booking clashes all agree. Masters match by lower-cased English name; clashing receipt numbers are reassigned.
- **Export** shows a full-screen busy loader and flushes unsaved edits first; the same shield covers Combine. **Malayalam keyboard** (ക button) types into the last-focused text field so a wrong transliteration can be fixed; the fix is stored in `nameMl` / `personMl` (Orders/Expenses sheets carry those last columns).
- Names are free text and may be numbers: always coerce with `S()` (client) / `as_str()` (server). Saves are serialized with an `editSeq` guard; the PUT reply is lean (receipts + masters only).
- Excel is written by a raw-XML writer (`XBook`/`XSheet`, no openpyxl for writing). Excel sheets: `Settings`, `Poojas`, `ExpenseItems`, `DonationTypes`, `Orders`, `Donations`, `Expenses` (editable; Orders/Donations/Expenses are Excel Tables with helper columns Year, Month, Weekday, FinancialYear, CashOrBank, Count that import ignores), `Transactions` (one row per order/donation/expense), `Period summary` plus one static sheet per month (`Apr-26`, ...; opening cash/bank on top, Income by pooja, Donations as its own section, Expenses, then income, expenses, closing cash/bank; export only, import ignores them) and `Pivots` (opening and closing cash/bank on top, four native PivotTables: Orders, Donations, Expenses, Day book; rows Year > Month > Date, filters for pooja/item, cash-or-bank, financial year, weekday). Raw-XML pivot cache, `refreshOnLoad`, no cached records; checked in LibreOffice and openpyxl, not in desktop Excel. Import ignores Transactions, Pivots and the summary sheets.
- Header opening cash/bank and pivot opening boxes are the position at **From** (prior activity, plus any opening set for that duration). Yearly pivot is that date range, not a financial year.
- **Start form** (`#start-screen`) appears after **Create new**, **Use existing Excel** and header **Open**. It asks for temple name, From, To, opening cash and opening bank (prefilled from the workbook when one was opened). **Continue** stores them (books start = From, `periodOpenings` reset) and opens the app.
- **Open / Use existing Excel** reads Settings (temple name, opening cash, opening bank, start/end date; common label variants such as "Temple Name", "Opening Cash", "Start Date" are accepted; a missing start date falls back to the earliest order/expense). Everything, pivots included, is rebuilt from those values. A locked opening cash/bank can be changed by **double-clicking** it; the new value is stored for the From date.
- For each duration (From date), opening cash and bank can be set while they are still 0; a non-zero value (**including negative**) locks that field for that start date (`settings.periodOpenings`).
- Language (`settings.language`: `en` | `ml`) is the header combo. UI chrome uses `data-i18n` (English). Pooja and expense item **English** lives in `name` (canonical, uniqueness). **Malayalam** lives in `nameMl`. Devotee/person names and the temple name are stored in Latin; Malayalam is a display conversion; switching back to English romanizes any Malayalam text.
- **Temple name:** double-click `#temple-title` to edit (`settings.templeName`). No dedicated text field.
- Header is one compact top-aligned row: title, language, cash, bank, From, To, export **icon**, **Open**, quit **×**. No Backup. No Restore.

---

## UI conventions

- Searchable **combo**, not native `<select>`, everywhere a list is chosen (frequency, pooja, nakshathra, payment, expense item, pivot filters).
- One global list: `.combo-list` appended to `document.body`, `position: fixed`, `z-index: 5000`.
- Pivot filters are `div.combo-host`. Current values live in the JS `filters` object (`month`, `pooja`, `expense`, `year`, `yearPooja`, `yearExpense`). Language is `state.settings.language` via `#flt-lang`. Do not read `$("flt-year").value` or `$("flt-lang").value`.
- `combo()`: type to filter, click an option (portal list on `body`, pick on pointerup), Enter/Escape, blur snaps to a unique match. Do not fire `onChange` unless the id changed, and defer it so a table rerender does not swallow the click. After a pick, show the **chosen** id. Live Excel rewrite/reload must not snap the selection back; that only happens on explicit import. Keep in-progress row objects across rerenders (`mergeById`).
- Single **browser tab**: `BroadcastChannel("temple-accounts")`. Second tab shows the lock overlay. Single **process**: bind `127.0.0.1:8765`; if bound, just reopen the URL.
- If you change UI, exercise it in the browser (open, type, pick, move to another field, switch tabs). A screenshot is not enough. Bump `?v=` on `app.js` / `styles.css` when those files change.

---

## Packaging and releases

- **Windows:** PyInstaller `--onedir --noconsole` with `--version-file` (from `scripts/make_version_info.py`), shipped as a zip of the folder (`TempleAccounts-windows.zip`). CI compiles PyInstaller's bootloader from source (the prebuilt one is what antivirus engines flag). **Never onefile and never UPX** (both trigger Defender false positives). `--add-data "web;web" --add-data "config;config"`. CI runs `python -m pytest tests -q` first. App version is read from the release branch/tag name by `scripts/version.py` (stamped into `app_version.py`, which `app.py` imports; `dev` from source). Do not pass `--name` with dots (`1.0.0`); build `TempleAccounts.exe` then rename for a versioned release.
- **Mac:** `--onedir --windowed` `.app`. **Never** onefile+windowed (exits immediately). Ad-hoc `codesign --sign -` only — there is **no Apple Developer account**. Local ship is the `.app` only (no zip, no helper `.command`). First launch may need right-click → Open because of Gatekeeper.
- Frozen Mac `print()` crashes if stdout is None — `configure_stdio()` must run before any print, logging to `temple.log` beside the app.
- `app_dir()`: inside `.app/Contents/MacOS/` return the folder that **contains** the `.app`.
- Set `NSSupportsAutomaticTermination` and `NSSupportsSuddenTermination` to false. On Mac, open **Google Chrome** when it is installed.

**CI rule: Actions build from release branches/tags only, never from `main`.** This repo is private, so every build spends the account's Actions minutes (Windows counts 2x, macOS 10x). `build-windows.yml` triggers on `release/**` branch pushes, `release.yml` on `release/*` tags, `tests.yml` on `release/**` branches and PRs into them, and every job in both carries an `if: startsWith(github.ref, ...)` guard so a manual dispatch from another branch does nothing. A new workflow must follow the same rule. `tests/test_ci_guard.py` enforces it: it fails if any workflow can trigger outside `release/**` branches or `release/*` tags (or on a schedule), or if any job lacks the `if:` guard. Run it before pushing any change under `.github/`.

Two GitHub Actions (do not merge them):

| Trigger | Workflow | Artifacts |
|---------|----------|-----------|
| Push to a `release/**` branch | **Build apps** (`build-windows.yml`) | `TempleAccounts-windows.zip`, `TempleAccounts.app.zip` on tag `latest` |
| Tag `release/x.y.z` (the tag name is the version) | **Release versioned apps** (`release.yml`) | `TempleAccounts-x.y.z-windows.zip`, `TempleAccounts-x.y.z.app.zip` |

GitHub Releases can only attach files, so the Mac job zips the `.app` with `ditto -c -k --keepParent` (do not upload a raw `.app` folder as an artifact). Local Mac build must not zip. The download is a zip that contains the `.app`.

- Latest Windows: https://github.com/vishnubalachandran596/Temple/releases/latest/download/TempleAccounts-windows.zip
- Latest Mac: https://github.com/vishnubalachandran596/Temple/releases/latest/download/TempleAccounts.app.zip

---

## How to run and verify

```
python3 -m venv .venv
source .venv/bin/activate
pip install -r requirements.txt
python3 app.py
```

Local Windows (Git Bash): `./build.sh`  
Local Mac: `./build-mac.sh` (writes `dist/TempleAccounts.app`)

### Antivirus and Gatekeeper (unsigned builds)

Windows Defender flags unsigned PyInstaller one-file exes ("contains a virus or potentially unwanted software"). Mitigations in place: onedir, no UPX, bootloader compiled in CI, a full version-info resource, zip delivery. The complete fix is code signing (an OV/EV certificate, Azure Trusted Signing or SignPath) plus a false-positive report at https://www.microsoft.com/wdsi/filesubmission. No certificate exists yet, so none is configured. macOS builds are ad-hoc signed only; notarization needs an Apple Developer ID. User steps are in README.md → "If Windows or macOS blocks the app".

### Microsoft Store (MSIX)

CI also builds an unsigned `TempleAccounts.msix` (artifact `windows-msix`, not a release asset) with `scripts/make_msix.py` from `packaging/msix/AppxManifest.xml`. The Store signs it, so Store installs show no Defender or SmartScreen warning. Identity values come from Partner Center (Product identity) and are set as GitHub repository **variables** `MSIX_IDENTITY_NAME`, `MSIX_PUBLISHER` (`CN=...`) and `MSIX_PUBLISHER_DISPLAY`; without them the package builds with placeholders that the Store rejects. Store installs are read-only, so `data_dir()` falls back to `Documents\Temple Accounts`. Replace the generated tile art by committing PNGs to `packaging/msix/Assets/`. Declare `runFullTrust`; give reviewers a test licence key in the certification notes.

### App window (pywebview)

The app opens its own native window (pywebview: WebView2 on Windows, WKWebView on Mac, WebKit2GTK on Linux) pointing at the local server. Closing the window flushes pending edits, writes `operating.xlsx` and quits; the Quit button still works. A second launch asks the running instance to come to the front (`POST /api/focus`, no licence needed), so two windows cannot exist. Page-to-Python bridge: `NativeApi` in `app.py` (`save_copy` for the Export Save dialog, `open_url` for the Buy link); `app.js` uses it only when `window.pywebview.api` exists, otherwise the old browser behaviour (blob download, normal links). There is deliberately NO browser fallback: if the window cannot start the app shows an error dialog and exits (closing the window must always end the process). `TEMPLE_BROWSER=1` or `TEMPLE_NO_BROWSER=1` force browser mode for tests and development only; a dev checkout without pywebview installed also stays in browser mode. The window code is untested on real Windows/Mac machines as of 2026-10-20: check Export, Buy, file pickers, the Malayalam keyboard and close-to-quit there.

### Linux (.deb)

`packaging/linux/build-deb.sh` builds `temple-accounts_<version>_all.deb`: the source, `web/`, `config/`, a `/usr/bin/temple-accounts` launcher and a menu entry. Depends on `python3 (>= 3.9)`, `python3-openpyxl`, `python3-cryptography`, `python3-gi`, GTK3 and WebKit2GTK (4.1 or the older 4.0, so old distros work). A modern pywebview is bundled in `/usr/lib/temple-accounts/vendor` (pip `--target` at build time; `app.py` puts it first on `sys.path`), so an old distro `python3-webview` is never used. The window code accepts both the old (`window.closing`) and new (`window.events.closing`) pywebview event APIs. Data goes to `~/Documents/Temple Accounts` (install folder is read-only). Device ID on Linux = `/etc/machine-id` (hashed like the other platforms), so the key generator never needs to know the OS: a key is just a device ID signed. CI publishes `TempleAccounts-linux.deb` on `latest` and `TempleAccounts-x.y.z-linux.deb` on versioned tags. Untested on a real desktop as of 2026-10-20; other distros (rpm, AppImage, Flatpak) are not built.

### Selling the licence

The app is free to install everywhere (Microsoft Store, Mac, Linux, offline Windows zip). The licence is sold only on the website product page https://www.vishnubalachandran.com/software/temple-accounts-billing (the in-app "Buy a licence" button opens it in the real browser). Do not use the Microsoft Store in-app purchase API: one key must work on every platform. Microsoft Store policy 10.8.1 lets non-game PC apps use a secure third-party purchase API, and after install users may be sent to a browser to pay; note the third-party payment in Partner Center, state in the Store description that a licence key bought on the website is required, and give reviewers a test key.

### Windows installer (Setup.exe)

`packaging/windows/TempleAccounts.iss` (Inno Setup, installed on the runner via choco if missing) wraps the onedir folder into one `TempleAccounts-Setup.exe` (`TempleAccounts-x.y.z-Setup.exe` on tags): Program Files install (admin), Start menu entry, optional desktop icon, uninstaller; data stays in `Documents\Temple Accounts` because the install folder is read-only. Unsigned, so SmartScreen may still warn; the zip remains for PCs without admin rights.

## Responsiveness rules (Windows "Not responding")

- The window's `closing` handler runs on the UI thread: it must return at once. Never call `evaluate_js`, sleep or build Excel in it. It cancels the first close and `_graceful_close()` (a thread) hides the window, flushes the page, writes the Excel once, then destroys the window and exits (12 s watchdog).
- The reference Excel rebuild is debounced (about 60 s after the last edit, once on close), serialised by `_excel_write_lock`, and never blocks a save. `main()` sets `sys.setswitchinterval(0.0005)` so a workbook build cannot starve the UI thread. There is no Excel read-back and no focus-time reload any more.
