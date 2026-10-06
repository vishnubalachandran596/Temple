# Temple Accounts

Read **[AGENTS.md](AGENTS.md)** before any change. That file is the source of truth for stack, architecture, guardrails, keys, and packaging.

**Temple Unlock** (device ID + secret → unlock code): follow **AGENTS.md** → “Temple Unlock (any AI)”, or `.claude/agents/temple-unlock.md`.

```
python3 scripts/make_unlock.py DEVICE_ID SECRET
python3 app.py --make-key DEVICE_ID SECRET
```

Do not invent Base64. Do not commit the secret.
