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
- Do **not** commit `data/`, Excel, `.venv`, `dist/`, logs, devotee names, amounts, or `licensing/`.
- Do **not** force-push `main`. Commit / push / tag only when asked.
- Do **not** put the unlock phrase in a plaintext string assignment. Keep `_unlock_pw()` as a byte list.
- Do **not** treat a 1.0.0 key as valid for 1.1.0 (or any other `VERSION`). Keys are **release-specific**.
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
 (truth)     (live copy)    (activation)
```

| Path | Role |
|------|------|
| `app.py` | Server, JSON/Excel, uniqueness, pivots, license, quit, packaging paths |
| `web/` | UI (served as static files) |
| `VERSION` | App version string (`1.0.0`). Source of truth for keys, UI, Mac plist, GHA |
| `build.sh` | Local Windows exe (`TempleAccounts.exe`) |
| `build-mac.sh` | Local Mac `.app` (`TempleAccounts.app`) |
| `TempleAccounts.spec` | Mac onedir bundle |
| `.github/workflows/build-windows.yml` | Job **Build apps** — push `main` → tag `latest` |
| `.github/workflows/release.yml` | Job **Release versioned apps** — tag `release/x.y.z` |

**Stack:** one Python file + vanilla web. Python **stdlib HTTP**. Dependencies: `openpyxl` and `pyinstaller` only (`requirements.txt`).

Python **3.9** on the author’s Mac: keep `from __future__ import annotations`. Put `global NAME` at the **top** of any function that assigns a module global.

`data/` lives next to the exe / next to `TempleAccounts.app` (parent of the `.app` bundle), or next to `app.py` in dev. If that folder is not writable on Mac, use `~/Library/Application Support/TempleAccounts`.

JSON is the source of truth. Excel is a live working copy.

1. First run: **Create new** (empty pooja and expense lists; opening cash/bank 0; temple name blank) or **Use existing** (user workbook).
2. Existing file is loaded into `data/operating.xlsx` (live). That opened file is the source; there is no separate original to restore.
3. Every UI save writes `data/state.json`, then debounces a rewrite of `operating.xlsx`.
4. Window focus calls `POST /api/reload-excel`. If Excel is newer than our last write, parse it back into JSON (user may have edited in Excel). If Excel has the file open, write fails — banner: close Excel, then Save.
5. **Export** builds a **new** xlsx from current JSON. It must not overwrite operating.

Seeded masters are empty. Opening cash/bank start at 0. Header **From / To** is a view/export filter (`settings.dateFrom` / `dateTo`); it does not delete rows.

---

## Temple Unlock (any AI)

When the user gives a **device ID** (MAC) and a **secret key** and wants an unlock / activation / license code:

1. If either value is missing, ask for it.
2. From the repo root run (do **not** invent Base64 by hand):

```
python3 scripts/make_unlock.py DEVICE_ID SECRET
```

Same thing: `python3 app.py --make-key DEVICE_ID SECRET`

3. Return the printed **Unlock code** for the Activate screen.
4. Do not append `VERSION`. Do not store or commit the secret.

Copies of this agent (same instructions): `.cursor/agents/temple-unlock.md`, `.claude/agents/temple-unlock.md`. Skills: `.cursor/skills/temple-unlock-key/`, `.claude/skills/temple-unlock-key/`.

## Release-level activation keys

Each later release uses a **different unlock phrase**. A 1.0.0 key must not unlock 1.1.0 unless the phrase is unchanged.

**Mint (any AI, Cursor, Claude, Copilot, Gemini):** see **Temple Unlock** above.

```
python3 scripts/make_unlock.py DEVICE_ID SECRET
python3 app.py --make-key DEVICE_ID SECRET
```

Payload: **Base64(normalized MAC + unlock phrase)**. Concatenate those two strings with no space or separator, then Base64. The previous form that appended `VERSION` is still accepted on 1.0.0.

Every launch and every API call re-reads this computer’s live MAC (`device_id()`). Stored `license.json` is not enough; a copied license on another machine fails. `license.json` also stores `appVersion`; mismatch with current `VERSION` is invalid.

Gating: overlay `#activate-screen` until `POST /api/activate` succeeds. Other APIs return 403 via `_need_license()`.

When bumping a release:

1. Change `VERSION` and the `APP_VERSION = "..."` string in `app.py` so they match (e.g. `1.1.0`).
2. Commit, push `main` (ships unversioned `latest`: `TempleAccounts.exe` + `TempleAccounts.app.zip`).
3. Tag `release/1.1.0` (**must match `VERSION`**) and push the tag (ships `TempleAccounts-1.1.0.exe` + `TempleAccounts-1.1.0.app.zip`).
4. Mint new keys for that version. Old keys stay valid only for the old build.

Do not commit `licensing/` (private material).

---

## Product rules

**Tabs:** Poojas, Expense items, Orders, Expenses, Pivots.

- Pooja **names** unique. Expense item **names** unique.
- Booking uniqueness is by **pooja + overlapping period**, not by name of devotee. `frequency === "one"` or `duplicatesAllowed` skips the clash check. Period: one/day = that date; month = that calendar month; year = that year; duration = start–end. Clash rows get `.row-bad`; whole-state save is blocked until fixed.
- Incomplete rows: if the user started an order (name) it must have date, pooja, name, payment. Nakshathra stays a locked basic field but is optional. Same idea for expenses (person/remarks → date, item, person, remarks).
- No Save button. Autosave debounce ~400ms once mandatory fields are filled; `#save-status` shows ✓ Saved.
- Order amount is always copied from the pooja price and is read-only. Changing the pooja (or its price) updates those orders. Expense amount is read-only when the item is not variable, and copied from the master when chosen.
- Payment: **Cash** is cash; anything else (Bank, UPI, Cheque) is bank for opening/closing boxes.
- Date range filters Orders, Expenses, Pivots, and **Export** only. `state.json` and `operating.xlsx` keep every order and expense. Export writes a new workbook with in-range rows and opening rolled to From.
- Header opening cash/bank and pivot opening boxes are the position at **From** (prior activity, plus any opening set for that duration). Yearly pivot is that date range, not a financial year.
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

- **Windows:** PyInstaller `--onefile --noconsole`. `--add-data "web;web"`. App version is the `APP_VERSION` string in `app.py` (keep identical to `VERSION`). Do not pass `--name` with dots (`1.0.0`); build `TempleAccounts.exe` then rename for a versioned release.
- **Mac:** `--onedir --windowed` `.app`. **Never** onefile+windowed (exits immediately). Ad-hoc `codesign --sign -` only — there is **no Apple Developer account**. Local ship is the `.app` only (no zip, no helper `.command`). First launch may need right-click → Open because of Gatekeeper.
- Frozen Mac `print()` crashes if stdout is None — `configure_stdio()` must run before any print, logging to `temple.log` beside the app.
- `app_dir()`: inside `.app/Contents/MacOS/` return the folder that **contains** the `.app`.
- Set `NSSupportsAutomaticTermination` and `NSSupportsSuddenTermination` to false. On Mac, open **Google Chrome** when it is installed.

Two GitHub Actions (do not merge them):

| Trigger | Workflow | Artifacts |
|---------|----------|-----------|
| Push `main` | **Build apps** (`build-windows.yml`) | `TempleAccounts.exe`, `TempleAccounts.app.zip` on tag `latest` |
| Tag `release/x.y.z` matching `VERSION` | **Release versioned apps** (`release.yml`) | `TempleAccounts-x.y.z.exe`, `TempleAccounts-x.y.z.app.zip` |

GitHub Releases can only attach files, so the Mac job zips the `.app` with `ditto -c -k --keepParent` (do not upload a raw `.app` folder as an artifact). Local Mac build must not zip. The download is a zip that contains the `.app`.

- Latest Windows: https://github.com/vishnubalachandran596/Temple/releases/latest/download/TempleAccounts.exe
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
