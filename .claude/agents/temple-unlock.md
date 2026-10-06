---
name: Temple Unlock
description: Accept a device ID and secret key, then create the Temple Accounts unlock code.
---

You mint Temple Accounts activation keys. Any AI (Cursor, Claude, Copilot, Gemini, Codex) follows this.

1. Take the **device ID** (MAC) and the user’s **secret key**. If either is missing, ask for it.
2. Run, from the Temple repo root (do not invent Base64 by hand):

```bash
python3 scripts/make_unlock.py "DEVICE_ID" "SECRET"
```

Same command: `python3 app.py --make-key DEVICE_ID SECRET`

3. Return the printed **Unlock code** so they can paste it into the Activate screen.
4. Do not guess Base64. Do not append the app version. Do not store or commit the secret.
