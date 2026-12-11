# Changelog

All notable changes are listed here. The format follows [Keep a Changelog](https://keepachangelog.com/),
and versions follow [Semantic Versioning](https://semver.org/). Before 1.0.0 anything may change.

## Unreleased

- `reply` and `compose` (MCP: `teams_reply_draft`, `teams_compose_draft`) write a local draft file to paste
  into Teams yourself. Nothing is ever sent; a test checks that only `GET` requests are made.
- Optional local copy: `poll`, `backfill`, `purge`, and `--local` for `recent`, `search` and `sent` (MCP:
  `local=true`). `TEAMS_WEB_MCP_KEEP_DAYS` limits how long messages are kept.
- `recent`, `search`, `sent`, `show` and `thread` (MCP: `teams_recent`, `teams_search`, `teams_sent`,
  `teams_get`, `teams_thread`). Graph's message search is not available with this token, so searching reads the
  most recently active chats and reports how far it looked.
- Works without outlook-web-mcp: `login`, `token`, `token-check`, `logout`, `keepalive` and `keepalive-log`,
  from files shared with that project (`authstore.py`, `session.py`, `sessioncli.py`). Playwright is needed only
  for these (`requirements-session.txt`). `logout` signs out both tools.
- `status` now prints an object with `tokens` and `keepalive` instead of a bare list.
- The `auth:` error now says whether the `graph.microsoft.com` token is missing or how long ago it expired,
  and that a valid mail token does not help, with the commands that refresh it (`owm.py keepalive`,
  `owm.py token --aud graph`). Tests cover the message.

## 0.2.0

- Read-only people lookup, the Teams profile card and its Organization tab, over Graph `/users`:
  `teams.py people <query>` / MCP `teams_find_people` search the directory by name or email prefix;
  `teams.py person <email|id|me|name> [--levels N] [--no-reports]` / MCP `teams_person` return email,
  phones, office, title, department, company, the manager (or the chain up to N levels) and the direct
  reports. An ambiguous name fails with the candidates; empty fields are left out; profile text is
  cleaned of invisible characters. Presence is not offered (the token has no `Presence.Read`).

## 0.1.1

- Your token is now sent only to `https://graph.microsoft.com/`: a paging link on another host is
  refused, and an inline image is fetched only from Graph's `hostedContents` endpoint. Before, an
  `<img src>` written by a sender could make the tool request any Graph address with your token.
- `messages.md` starts with an untrusted-content notice and has invisible and direction-changing
  characters removed; `messages.json` stays raw.
- Export folders and files are created `0700` and `0600`.
- `teams.py purge-exports [--keep-days N] [--yes]` deletes export folders under the default root only.
- The default export root gets a `CACHEDIR.TAG` so backup tools that honour it skip it.
- Bounds in `requirements.txt` (`mcp` below 3), `requirements-dev.txt`, GitHub Actions (tests on Python
  3.10 to 3.13, `ruff`, `bandit`, `pip-audit`) and Dependabot.
- Tests moved to `unittest` so they run with `python -m unittest discover -s tests`.

## 0.1.0

First versioned release.

- Read-only export of a Teams chat to `messages.md`, `messages.json`, `links.json` and `attachments/`
  (inline photos, and with `--files` readable SharePoint/OneDrive files), as a CLI and a stdio MCP server.
- Large files are streamed to disk and an oversized file fails instead of being truncated.
- The token is read from an outlook-web-mcp style `token.json`; no code from that project is needed.
- `teams.py --version`; ambiguous titles and Graph errors give a clear message and exit code 1.
