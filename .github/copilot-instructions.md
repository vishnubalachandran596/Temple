Follow AGENTS.md in the repository root as the source of truth.

When the user gives a device ID (MAC) and a secret key and wants an unlock/activation/license code, run `python3 scripts/make_unlock.py DEVICE_ID SECRET` from the repo root and return the Unlock code. Do not invent Base64. Do not commit the secret.
