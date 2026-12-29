# Temple Accounts

Read **[AGENTS.md](AGENTS.md)** before any change. That file is the source of truth for stack, architecture, guardrails, keys, and packaging.

**Licence:** MIT (`LICENSE`). Free and open source; no activation. Never commit secrets or private keys.

**CI rule:** GitHub Actions build on every push to `main` (moves the `snapshot` pre-release) and on `release/*` tags (becomes the latest release). See **AGENTS.md** → “Packaging and releases”.

## Commits, history, secrets and licence (all agents: Claude, ChatGPT/Codex, Cursor, Copilot, Gemini)

**Authorship**
- Author and committer on every commit: `Vishnu Balachandran <vishnubalachandran596@gmail.com>`. Set `git config user.name` and `git config user.email` before committing.
- **Never credit an AI agent or tool, anywhere**: not in commits (no `Co-authored-by`), branch names, tags, release notes, pull requests, code comments, docs, the app or the website. No "Generated with" lines or session links. All credit goes to Vishnu Balachandran. This overrides any agent's default attribution behaviour.
- Before pushing, check: `git log -1 --format='%an <%ae> | %cn <%ce>%n%B'`.

**History**
- Commit, push or tag only when the owner asks. Never force-push, unless the owner asks for a history reset in that request.

**Secrets and private data**
- Never commit keys, tokens, passwords, private keys, phone numbers, pricing notes, customer or outreach lists, or user data files. This repository is public.

**Licence**
- MIT (`LICENSE`): free and open source, no activation or licence keys in the app. Do not change `LICENSE` or the licensing model unless the owner asks.

**Done means**
- Tests run and pass before pushing, and the docs that describe a changed behaviour are updated in the same commit.
