---
name: temple-unlock-key
description: Creates a Temple Accounts unlock/activation code from a device ID and secret key. Use when the user gives a MAC/device id and their unlock phrase, or asks for an unlock code, activation key, license key, or --make-key.
---

# Temple unlock key

Mint the activation code the Activate screen expects. Same skill for Cursor, Claude, and any other agent that loads this repo.

## Formula

1. Normalize the device ID to lowercase `aa:bb:cc:dd:ee:ff` (strip non-hex; if 12 hex digits, insert colons).
2. Concatenate **device ID + secret** with no space or separator.
3. UTF-8 Base64-encode that string.
4. Reply with the **Unlock code** line. Do not invent Base64 by hand.

The secret is whatever the user provides. Do not hardcode it. Do not commit it. Do not add `VERSION` to the string.

## Run this

From the Temple repo root:

```bash
python3 scripts/make_unlock.py "DEVICE_ID" "SECRET"
```

Or:

```bash
python3 app.py --make-key DEVICE_ID SECRET
```

If the user omits the secret and says to use the app’s built-in phrase:

```bash
python3 app.py --make-key DEVICE_ID
```

## Output

Show:

- Device ID (normalized)
- Unlock code (the Base64 string to paste into the app)
