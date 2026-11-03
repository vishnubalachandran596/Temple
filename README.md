# Temple Accounts

A simple order and expense tracker for temples or small scale operations.

**Agents / architecture:** [AGENTS.md](AGENTS.md) (Cursor, Claude, Copilot, Gemini). Licensing: AGENTS.md → *Licensing*.

Unzip the Windows download, then double-click `TempleAccounts.exe` inside the folder (keep the folder together). It starts a local server and shows the app in its own window (closing the window quits the app). It does not open in a browser. If the window cannot open (Windows needs the free Edge WebView2 Runtime), the app shows an error and exits. Only one copy can run at a time; a second click reopens that tab.

## First run

1. **Activate** — the first screen shows this computer's device ID. Copy it (or use **Buy**), get your licence key from the website, then paste it or open the `.lic` file.
2. **Create new Excel** (empty pooja and expense lists) or **Use existing Excel** (a Temple Accounts `.xlsx`; it becomes the live workbook, `data/operating.xlsx`).
3. **Start form** — asks for temple name, From and To dates, opening cash and opening bank. When you opened an existing workbook these are read from it; change anything that is wrong, then **Continue**. The same form appears again after the header **Open** button. Everything (pivots included) is rebuilt from these values.

Live data lives in `data/` next to the exe (inside the unzipped folder) (`state.json` + Excel). That folder is not committed to git.

## Tabs

1. **Poojas** — name, frequency (one / day / month / year / duration), price, variable amount, duplicates allowed
2. **Expense items** — name, price, variable
3. **Orders** — date, pooja, period, amount, devotee name (optional), nakshathra (optional), payment mode, optional ref. The copy icon at the right of a row duplicates it directly below.
4. **Expenses** — date, item, amount, person, remarks, payment mode. Same duplicate icon.
4a. **Orders and Expenses** have Daily / Monthly / Yearly views (Daily by default). New entries are added in Daily view only and take that day's date. Pooja and expense-item lists are alphabetical.
4b. **Combine Data** merges another Temple Excel into these books after a confirmation (backup first). It refuses and lists every mismatch when date range or opening balances differ. **Export** shows a loader while it runs. The **ക** button opens a Malayalam keyboard to correct names.
5. **Pivots** — daily, monthly (filter month / pooja / expense) and yearly (filter year / pooja / expense). Every month from From to the last entry is listed, and every pooja and expense item appears even with no entries. Opening cash/bank are on top; income, expenses and closing cash/bank are below the tables.
   - **Daily** — pick a day (or use ‹ › to step between days that have entries) to see every order and expense of that day, with that day's opening and closing cash/bank. In Excel the **Pivots** sheet has native PivotTables (Orders, Expenses, Day book) where you expand a year or month to its days and filter further.

**Language** (header): English or Malayalam. Pooja, expense, devotee/person names and nakshathra translate both ways; frequency words (one, day, month, year, duration) and the rest of the screen stay English. Double-click the temple name to edit it. Double-click a locked opening cash/bank to change it.

**Export** builds a new Excel from the current JSON (does not overwrite the live workbook). **Quit** stops the background process.

## Develop on this Mac

```
python3 -m venv .venv
source .venv/bin/activate
pip install -r requirements.txt
python3 app.py
```

## Windows exe

https://github.com/vishnubalachandran596/Temple/releases/latest/download/TempleAccounts-windows.zip

## Mac app (Apple Silicon)

https://github.com/vishnubalachandran596/Temple/releases/latest/download/TempleAccounts.app.zip

GitHub can only attach a file, so the download is `TempleAccounts.app` inside a zip. Unzip and double-click **TempleAccounts.app**. First time: right-click → Open if macOS blocks it.

A signature Gatekeeper fully trusts needs a paid [Apple Developer](https://developer.apple.com) account (~$99/year) plus notarization. This Mac build is **ad-hoc signed** only.

## Architecture (short)

JSON (`data/state.json`) is the source of truth. `operating.xlsx` is the live working copy. Export writes a **new** workbook. Date range From/To filters the UI and export only; storage keeps every row.

Code map, HTTP API, data model and feature index: [AGENTS.md](AGENTS.md) → *Architecture*.

Licensing is offline. The key is signed on the website (Ed25519); the app holds only the public key (`config/licence_keys.json`) and checks signature, product, this computer's device ID and issue time. A key works on one computer and on every version and build of the app. Full rules: [AGENTS.md](AGENTS.md) → *Licensing*. Tests: `python -m pytest tests -q`.

Each push to `main` rebuilds **latest** (`TempleAccounts-windows.zip` / `TempleAccounts.app.zip`).

Tag `release/x.y.z` (the tag name is the version; there is no VERSION file) runs a **separate** workflow and publishes versioned files (`TempleAccounts-1.0.0-windows.zip` / `TempleAccounts-1.0.0.app.zip`).

Local Windows (Git Bash): `./build.sh`  
Local Mac: `./build-mac.sh` (writes `dist/TempleAccounts.app`)

## If Windows or macOS blocks the app

The app is not code-signed, so downloads can be flagged.

- **Windows ("contains a virus or potentially unwanted software", SmartScreen):** download the `-windows.zip`, right-click the zip → Properties → tick **Unblock** → OK, then unzip and run. If Defender still quarantines it: Windows Security → Virus & threat protection → Protection history → Restore, then **Allow on device**. Do not run it from inside the zip. A signed build is the only complete fix (see AGENTS.md → Packaging).
- **macOS ("cannot be verified"):** System Settings → Privacy & Security → **Open Anyway**, or run `xattr -dr com.apple.quarantine /path/to/TempleAccounts.app` once.

## Linux

Download `TempleAccounts-linux.deb` from the latest release, then `sudo apt install ./TempleAccounts-linux.deb` and open **Temple Accounts** from the app menu. Data is kept in `~/Documents/Temple Accounts`.
