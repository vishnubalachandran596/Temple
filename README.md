# Temple Accounts

A simple order and expense tracker for temples or small scale operations.

Double-click `TempleAccounts.exe` (Windows). It starts a local server and opens **http://127.0.0.1:8765** in a new browser tab. Only one copy can run at a time; a second click reopens that tab.

## First run

- **Create new Excel** — empty pooja and expense lists. Add your own items.
- **Use existing Excel** — pick a Temple Accounts `.xlsx`. It is stored as `data/source.xlsx` (never overwritten) and `data/operating.xlsx` (live working copy).

Live data lives in `data/` next to the exe (`state.json` + Excel). That folder is not committed to git.

## Tabs

1. **Poojas** — name, frequency (one / day / month / year / duration), price, variable amount, duplicates allowed
2. **Expense items** — name, price, variable
3. **Orders** — date, pooja, period, amount, devotee name, nakshathra, payment mode, optional ref
4. **Expenses** — date, item, amount, person, remarks, payment mode
5. **Pivots** — monthly (filter month / pooja / expense) and yearly (filter year / pooja / expense), with opening balance from the previous period

**Export** builds a new Excel from the current JSON (does not overwrite source or operating). **Quit** stops the background process.

## Develop on this Mac

```
python3 -m venv .venv
source .venv/bin/activate
pip install -r requirements.txt
python3 app.py
```

## Windows exe

https://github.com/vishnubalachandran596/Temple/releases/latest/download/TempleAccounts.exe

## Mac app (Apple Silicon)

https://github.com/vishnubalachandran596/Temple/releases/latest/download/TempleAccounts.app.zip

GitHub can only attach a file, so the download is `TempleAccounts.app` inside a zip. Unzip and double-click **TempleAccounts.app**. First time: right-click → Open if macOS blocks it.

A signature Gatekeeper fully trusts needs a paid [Apple Developer](https://developer.apple.com) account (~$99/year) plus notarization. This Mac build is **ad-hoc signed** only.

Each push to `main` rebuilds both files.

Local Windows (Git Bash): `./build.sh`  
Local Mac: `./build-mac.sh` (writes `dist/TempleAccounts.app`)
