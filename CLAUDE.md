# Temple Accounts

Read **[AGENTS.md](AGENTS.md)** before any change. That file is the source of truth for stack, architecture, guardrails, keys, and packaging.

**Licensing** is offline Ed25519 (public key only in `config/licence_keys.json`). See **AGENTS.md** → “Licensing”. Never add a private key or shared secret to this repo. `python3 app.py --device-id` prints this computer's device ID.

**CI rule:** GitHub Actions build from `release/**` branches and `release/*` tags only, never from `main`. See **AGENTS.md** → “Packaging and releases”.
