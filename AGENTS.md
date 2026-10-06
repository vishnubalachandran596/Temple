# Temple Accounts — agent rules

General local accounts app for pooja income and expenses. Double-click starts a server on **http://127.0.0.1:8765** and opens a browser tab.

Remote: `git@github.com:vishnubalachandran596/Temple.git` (`main`).

## Stack (do not change without asking)

- One Python file (`app.py`) + vanilla `web/index.html`, `web/app.js`, `web/styles.css`.
- Python **stdlib HTTP** (`ThreadingHTTPServer`). No Flask/FastAPI/npm/React.
- Dependencies: `openpyxl` and `pyinstaller` only (`requirements.txt`).
- Keep `from __future__ import annotations` so annotations work on local Python 3.9. Put `global NAME` at the **top** of any function that assigns a module global (3.9 SyntaxError otherwise).
- Do not use the File System Access API. Python writes `data/` on disk.

## Layout

| Path | Role |
|------|------|
| `app.py` | Server, JSON/Excel, uniqueness, pivots, quit, packaging paths |
| `web/` | UI (served as static files) |
| `packaging/Open Temple Accounts.command` | Mac Gatekeeper opener |
| `build.sh` | Local Windows exe |
| `build-mac.sh` | Local Mac `.app` + zip |
| `.github/workflows/build-windows.yml` | Job name **Build apps** — Windows + Mac + `latest` release |

## How data works

JSON is the source of truth. Excel is a live working copy.

1. First run: **Create new** (empty pooja and expense lists; opening cash/bank 0; temple name blank) or **Use existing** (user workbook).
2. Existing file is copied to `data/source.xlsx` (never overwritten) and `data/operating.xlsx` (live).
3. Every UI save writes `data/state.json`, then debounces a rewrite of `operating.xlsx`.
4. Window focus calls `POST /api/reload-excel`. If Excel is newer than our last write, parse it back into JSON (user may have edited in Excel). **Do not** let that live reload change `settings.language` or replace pooja/expense `name`/`nameMl` with display labels the app itself wrote. Combo ids (frequency, pooja, payment, …) stay as selected in the UI. Only **Import / Open another Excel** replaces those from a workbook. If Excel has the file open, write fails — banner: close Excel, then Save.
5. **Export** builds a **new** xlsx from current JSON. It must not overwrite source or operating.

`data/` lives next to the exe / next to `TempleAccounts.app` (parent of the `.app` bundle), or next to `app.py` in dev. Gitignore: `data/`, `*.xlsx`, `temple.log`, `dist/`. Never commit devotee names, amounts, or workbooks.

Seeded masters are empty. Opening cash/bank start at 0. FY start defaults to 1 April of the current financial year. Temple name is blank until the user sets it.

## Product rules

**Tabs:** Poojas, Expense items, Orders, Expenses, Pivots.

- Pooja **names** unique. Expense item **names** unique.
- Booking uniqueness is by **pooja + overlapping period**, not by name of devotee. `frequency === "one"` or `duplicatesAllowed` skips the clash check. Period depends on frequency: one/day = that date; month = that calendar month; year = that year; duration = start–end.
- Incomplete rows: if the user started an order (name or nakshathra) it must have date, pooja, name, nakshathra, payment. Same idea for expenses (person/remarks → date, item, person, remarks).
- Non-variable price is read-only on orders/expenses and copied from the master when the item is chosen.
- Payment: **Cash** is cash; anything else (Bank, UPI, Cheque) is bank for opening/closing boxes.
- Pivots: monthly and yearly. Filters for period + pooja + expense. Opening box is previous period’s closing (cash/bank split). Year filter is financial year (`2026–27`), not calendar year.
- **Language** (`settings.language`: `en` | `ml`) is the header combo. UI chrome uses `data-i18n`. Pooja and expense item **English** lives in `name` (canonical, uniqueness). **Malayalam** lives in `nameMl` (editable on Poojas / Expense items). Known seed names get a default `nameMl`; custom English names copy into `nameMl` until the user edits them. Switching to Malayalam fills empty/`name`-equal `nameMl` from that map. Orders, expenses, pivots, and Excel show the **current** language via `displayName` / `item_label`. Operating Excel still keeps `nameEn` + `nameMl` so a language toggle does not wipe the other. **Export** is the selected language only (no `nameEn`/`nameMl` columns). Sheet names and column keys stay English for parse. Do not read `$("flt-lang")` as a `<select>` — it is a combo host.

## UI conventions

- Searchable **combo**, not native `<select>`, everywhere a list is chosen (frequency, pooja, nakshathra, payment, expense item, pivot filters).
- One global list: `.combo-list` appended to `document.body`, `position: fixed`, `z-index: 5000`. Never put the list inside `.table-wrap` (overflow clips it).
- Pivot filters are `div.combo-host`. Current values live in the JS `filters` object (`month`, `pooja`, `expense`, `year`, `yearPooja`, `yearExpense`). Language is `state.settings.language` via `#flt-lang`. Do not read `$("flt-year").value` or `$("flt-lang").value` — those nodes are not `<select>`s.
- `combo()`: type to filter, click an option (portal list on `body`, pick on pointerup so the row is not destroyed mid-click), Enter/Escape, blur snaps to a unique match. Do not fire `onChange` unless the id changed, and defer it so a table rerender does not swallow the click. After a pick, the combo must show the **chosen** id (do not remount `#flt-lang` if `dataset.id` already matches `settings.language`). Live Excel rewrite/reload must not snap the selection back; that only happens on explicit import.
- Single **browser tab**: `BroadcastChannel("temple-accounts")`. Second tab shows the lock overlay. Single **process**: bind `127.0.0.1:8765`; if bound, just reopen the URL.

## Packaging

- **Windows:** PyInstaller `--onefile --noconsole`. `--add-data "web;web"`.
- **Mac:** `--onedir --windowed` `.app`. **Never** onefile+windowed (exits immediately). Ad-hoc `codesign --sign -` only — there is **no Apple Developer account**. Ship `Open Temple Accounts.command` in the zip (clears quarantine, then `open` the app).
- Frozen Mac `print()` crashes if stdout is None — `configure_stdio()` must run before any print, logging to `temple.log` beside the app.
- `app_dir()`: inside `.app/Contents/MacOS/` return the folder that **contains** the `.app`, so `data/` sits next to the bundle.

Push to `main` rebuilds both artifacts and overwrites GitHub release tag `latest`.

- Windows: https://github.com/vishnubalachandran596/Temple/releases/latest/download/TempleAccounts.exe
- Mac: https://github.com/vishnubalachandran596/Temple/releases/latest/download/TempleAccounts-macos.zip

## How to run and verify

```
python3 -m venv .venv
source .venv/bin/activate
pip install -r requirements.txt
python3 app.py
```

Test UI against **this** server, not the frozen `.app` (it serves bundled old JS). Kill whatever already owns port 8765 first.

If you change UI (layout, combo, tabs, pivots), exercise it in the browser: open, type, pick, move to another field, switch tabs. A screenshot is not enough.

## Git

- Commit / push only when asked. Pushing `main` is how GHA ships new exes.
- Do not commit `data/`, Excel, `.venv`, `dist/`, logs.
- Do not force-push `main`.
