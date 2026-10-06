# Temple Accounts

Read **[AGENTS.md](AGENTS.md)** before any change. That file is the source of truth for:

- Stack and architecture (one `app.py` + vanilla `web/`, JSON vs live Excel)
- Guardrails (no Flask/React, no force-push `main`, never commit `data/` or `licensing/`)
- Release-level activation keys (`VERSION` is in the key; 1.0.0 keys do not unlock later versions)
- Product / UI rules, packaging, and the two GitHub Actions (`latest` vs `release/x.y.z`)

Cursor loads the same file as the workspace agent rule. Project rules in `.cursor/rules/` are short reminders that point here.

Mint a key: `python3 app.py --make-key [mac]` → Base64(device ID + unlock phrase + `VERSION`).
