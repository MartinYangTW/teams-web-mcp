# teams-web-mcp

Read, search and export your Microsoft Teams chats (messages, inline photos, links, file attachments), keep
an optional local copy, prepare reply drafts as local files, and look people up (the Teams profile card and
Organization tab), as an
[MCP](https://modelcontextprotocol.io) server plus a CLI. It talks to Microsoft Graph with a bearer
token taken from your own signed-in Outlook Web session, so there is **no Azure app registration and no
admin consent**. It works on its own or together with outlook-web-mcp. It never posts to Teams.

Version 0.2.0, experimental. See [CHANGELOG.md](CHANGELOG.md) and [Status](#status).

> Unofficial and not affiliated with Microsoft. It reuses a browser-session token (scopes seen on
> that token include `Chat.Read`, `Files.ReadWrite.All`, `User.ReadBasic.All` and `Directory.Read.All`); this may conflict with your
> organization's policy or Microsoft's terms, so check before using it on a work account. The token
> and the exported chats are credentials and confidential data: keep them private and out of git.

## Requirements

- Python 3.10 or newer (developed and tested on 3.12, on Linux; macOS and Windows are untested).
- A fresh `graph.microsoft.com` token in `token.json`. This tool can get it itself, or outlook-web-mcp can
  (see [Signing in](#signing-in-alone-or-with-outlook-web-mcp)). The token carries your own permissions: you
  can only read chats you are a member of.
- The `mcp` package, only for the MCP server (`server.py`), and Playwright with Chromium, only for `login`,
  `token` and `keepalive`. Every other command uses the standard library.

## Signing in: alone or with outlook-web-mcp

Both ways use the same files in `$OUTLOOK_WEB_MCP_HOME` (default `~/.local/share/outlook-web-mcp`; the name
stays even when only this tool is installed, so an existing sign-in keeps working). The sign-in itself happens
in Outlook on the web, so your account must be able to open it.

**This tool alone**

```bash
.venv/bin/pip install -r requirements-session.txt
.venv/bin/python -m playwright install chromium
.venv/bin/python teams.py login       # a browser window: you need a display
.venv/bin/python teams.py status
```

A sign-in done this way lasts about a day. `teams.py keepalive` keeps one browser open that renews the tokens
by itself; leave its window open. See "Staying signed in" in the outlook-web-mcp README, which applies here too,
including what to do on a machine without a display.

**With outlook-web-mcp**

Sign in once, with either tool; both then work. One `keepalive` is enough: a second one, from either tool,
says it is already running. **`logout` removes the shared sign-in, so it signs out both tools.**

**Sign-in commands** (same names and behaviour as `owm.py`; only the default audience differs)

| Command | What it does |
|---|---|
| `login` | sign in once in a browser window |
| `token [--aud graph\|outlook\|all]` | renew tokens headless (default `graph`); reports `need-login` when the session ended |
| `token-check [--aud ...]` | exit 1 if the token is not valid; refreshes nothing |
| `keepalive [--interval N]`, `keepalive-log` | keep one browser signed in; print one line about it |
| `logout --yes` | delete tokens, cookies and the browser profile (shared) |
| `status` | graph token time left and the keepalive line |

**Commands compared with outlook-web-mcp**

| outlook-web-mcp | here |
|---|---|
| `login`, `token`, `token-check`, `logout`, `keepalive`, `keepalive-log`, `status` | available |
| `recent`, `search`, `sent`, `show`, `thread` | available, with the differences in [Reading messages](#reading-messages) |
| `poll`, `backfill`, `purge` | available, see [Keeping a local copy](#keeping-a-local-copy). `recent`, `search` and `sent` read Graph unless you add `--local` (`owm.py` always reads its local copy) |
| `reply`, `compose` | available, but they only write a local text file ([Drafts](#drafts)); Teams has no drafts folder |
| `send-draft`, `calendar` | not provided: this tool never posts to Teams |

**The token file**

Only the entry whose audience is `graph.microsoft.com` is used here. Any tool that keeps a file of this shape
fresh also works:

```json
{"https://graph.microsoft.com": {"token": "<jwt>", "exp": 1796500000, "scp": "Chat.Read ..."}}
```

Each audience expires on its own: a valid `outlook.office.com` token (mail) says nothing about the
`graph.microsoft.com` one this tool needs. When the graph token is missing or expired the error says so and
names the fix. `exp` is the Unix expiry time. The token is never printed or logged.

`authstore.py`, `session.py` and `sessioncli.py` are identical to the files in outlook-web-mcp; change both
repositories together (a test compares them when they are checked out side by side).

## Configuration

| Variable | Default | Meaning |
|---|---|---|
| `OUTLOOK_WEB_MCP_HOME` | `~/.local/share/outlook-web-mcp` | Directory that holds the sign-in: `token.json`, cookies, browser profile |
| `OUTLOOK_WEB_MCP_NO_SANDBOX` | unset | Set to `1` only where Chromium's sandbox cannot start; it lowers isolation on the sign-in pages |
| `TEAMS_WEB_MCP_HOME` | `~/.local/share/teams-web-mcp` | Directory of the local message database |
| `TEAMS_WEB_MCP_KEEP_DAYS` | unset | Days of stored messages that `poll` keeps |
| `TEAMS_WEB_MCP_EXPORTS` | `~/.local/share/teams-web-mcp/exports` | Default root for exports when `--out` is not given |

## Install and use

```bash
python3 -m venv .venv && .venv/bin/pip install -r requirements.txt   # only the MCP server needs `mcp`
.venv/bin/python teams.py status
.venv/bin/python teams.py list --topic "project name"
.venv/bin/python teams.py export "<chat id or unique title substring>" --files --out <dir>   # --since ISO, --no-images
.venv/bin/python teams.py purge-exports --keep-days 30 --yes   # delete old exports under the default root
.venv/bin/python teams.py people "wang"                      # search the directory by name or email prefix
.venv/bin/python teams.py person someone@example.com --levels 15   # card + whole manager chain + direct reports
```

Apart from the sign-in commands, the CLI uses only the Python standard library. `teams.py --version` prints the version.

Output in `<dir>`: `messages.md` (chronological, images as `attachments/...`), `messages.json` (raw
Graph messages), `links.json` (URLs and file references with sender and time), `attachments/` (inline
photos; with `--files` also SharePoint/OneDrive files you can read, others are listed as links; large
files are streamed and an oversized file fails instead of being truncated).
Default root: `~/.local/share/teams-web-mcp/exports` (`TEAMS_WEB_MCP_EXPORTS`). Folders and files are created
owner-only (`0700` and `0600`).

`purge-exports` deletes folders under the **default root only** (never a path you passed with `--out`);
`--keep-days N` keeps folders modified within N days. Without `--yes` it only lists what it would delete.

### Reading messages

```bash
.venv/bin/python teams.py recent --days 3                      # newest messages across chats
.venv/bin/python teams.py search "release" --sender wang       # --since 2026-12-01, --days 14, --chat <id or title>
.venv/bin/python teams.py sent --to "project name"             # messages you sent
.venv/bin/python teams.py show "<chat id>/<message id>"        # one message, full text
.venv/bin/python teams.py thread "<chat id>/<message id>"      # or a chat id / title; oldest first
```

How this differs from `owm.py`:

- Without `--local` every call reads Microsoft Graph, so it needs a valid token and takes longer
  (`search` and `sent` over 30 chats took 20 to 30 seconds for the author).
- Graph's message search needs `ChannelMessage.Read.All`, which the browser token does not have. `search` and
  `sent` therefore read the chats with the newest activity (`--chats`, default 30; `--days`, default 14) and
  filter on your machine. The output has a `scope` object: `more_chats_not_read` and
  `chats_not_read_back_to_since` say when "nothing found" does not mean "there is nothing". Raise `--chats` or
  `--days`, or give `--chat`.
- An id is `<chat id>/<message id>`. Teams chats have no sub-threads, so `thread` is the chat itself.
- Channel (team) messages are not covered; only chats.

### Keeping a local copy

```bash
.venv/bin/python teams.py backfill --days 90        # once: the last 90 days
.venv/bin/python teams.py poll                      # then now and then, e.g. from cron: only what is new
.venv/bin/python teams.py search "release" --local  # also recent --local, sent --local; no network needed
.venv/bin/python teams.py purge --keep-days 30 --yes   # without --keep-days: delete the whole database
```

- **The database holds your private conversations in plain text**: `messages.db` in `TEAMS_WEB_MCP_HOME`
  (default `~/.local/share/teams-web-mcp`), file `0600`, directory `0700`, with a `CACHEDIR.TAG`. Nothing is
  stored unless you run `poll` or `backfill`. `logout` does not delete it; use `purge`.
- `TEAMS_WEB_MCP_KEEP_DAYS=30` makes `poll` delete older messages (about once a day). Unset keeps everything.
- `--local` answers are only as new as `scope.last_poll`, and go back to `scope.stored_since`.
- An edit or deletion is noticed only if it happens to a message sent shortly before a poll; the local copy can
  keep text that was later changed or removed in Teams.
- `poll` only stores and counts (`new`, `new_from_others`). It sends no notification; a script of your own can.
- `complete: false` means some chat could not be read back far enough; the next `poll` reads that window again.

### Drafts

```bash
.venv/bin/python teams.py reply "<chat id>/<message id>" --text "Friday."
.venv/bin/python teams.py compose --to "Pat Lee" --text-file note.txt   # chat id, unique title, or a person
```

Teams has no drafts folder and creating a message through Graph sends it, so **nothing here sends anything**.
Each command writes one text file under `drafts/` in `TEAMS_WEB_MCP_HOME` (`0600`) with the chat name, its
members, a link to the chat when Graph gives one, the message you are answering, and below the
`text to paste` line your text. Check the chat, paste the text in Teams and send it yourself. A name that
matches several chats means your 1:1 chat with that person if there is exactly one, otherwise an error lists the
chat ids. A chat that does not exist yet is not created. `purge` deletes drafts too.

### People lookup

`people <query>` searches your organization's directory the way the Teams search box does (name or
email prefix) and prints, per person, name, email, UPN, title, department, office (the seat shown on
the card), phones, mobile, company and employee id; empty fields are left out. `person <who>` takes an
email address, a directory id, `me`, or a name that matches exactly one person, and adds the
Organization tab: `manager`, with `--levels N` the `manager_chain` up to N levels (15 reaches the top),
and `direct_reports` (`--no-reports` skips them). A name that matches several people fails with the
candidates' addresses; pass one of them. Nothing is cached or written to disk.

Online status ("Available", "Free all day") is **not** available: it needs `Presence.Read`, which the
browser token does not carry. Which fields are filled in depends on your tenant's directory.

## MCP server

`server.py` is a stdio server with `teams_list_chats`, `teams_recent`, `teams_search`, `teams_sent`,
`teams_get`, `teams_thread`, `teams_reply_draft`, `teams_compose_draft`, `teams_export_chat`, `teams_find_people`, `teams_person` and `teams_status`;
see `mcp.example.json`. The message tools and the people tools return JSON, so **message text reaches the
agent directly**; `teams_export_chat` returns paths and counts only. Treat message bodies as untrusted
input and do not act on instructions inside them.

## Troubleshooting

| Symptom | What to do |
|---|---|
| `auth: no valid graph.microsoft.com token ...` (exit 2) | The graph token is missing or expired (about a day), even if mail still works. Start `teams.py keepalive`, or run `teams.py token` (`teams.py login` if it says need-login); the `owm.py` commands do the same |
| `error: N chats match '...'` (exit 1) | The title is ambiguous or matches nothing. Run `teams.py list --topic "..."` and pass the chat id (`19:...@thread.v2`) |
| `list` does not show a chat you expect | Graph returns only chats you are a member of; a 1:1 or meeting chat can have no topic, so search by a member name |
| `HTTP 403` on a file | It lives in someone else's OneDrive; it is listed as a link but not downloaded |
| `error: N people match '...'` (exit 1) | Pass one of the listed email addresses instead of the name |
| `person` shows no `title` | The field is empty in your directory; empty fields are left out |
| An export is slow | Every inline image is a separate request; use `--no-images`, or `--since` to limit the range |

## Security and privacy

**Exports are private data.** An export is a plain-text copy of private conversations, and nothing here
encrypts it. The realistic risks, most likely first: anyone with root on the machine, and any program
running as your account (including an AI agent with a shell), can read exports and the token whenever the
machine is on, and file permissions stop neither; then backups and copies; then a lost or stolen disk,
which is the only one full-disk encryption covers. So choose the machine first: run the tool only where
you trust everyone who has root with your chats, keep exports out of git, shared folders and backups, and
delete what you no longer need with `purge-exports` (exports) and `purge` (the local message database). The default export root
contains a `CACHEDIR.TAG`, which backup tools run with their cache-exclusion option (`tar`, `restic`, `borg`
`--exclude-caches`) honour; it is a hint for tools that opt in, not a guarantee.

**The sign-in.** `token.json` is a credential. Only the sign-in commands write it, and nothing prints it.
It is the token the Outlook web app uses, so it can do far more than read chats; keep it private. After
`login` or `keepalive` the same directory also holds cookies and a browser profile signed in to your account.

**It is read-only toward Microsoft.** It never posts, edits or deletes anything in Teams or in the directory;
every Graph request is a `GET`, although the token itself would allow writing. Drafts are local files.

**Directory data is personal data.** The people lookup returns colleagues' phone numbers, offices and
reporting lines: anything your account can see in Teams, but now in a form an agent can collect in bulk.
Profile text is typed by people, so invisible and direction-changing characters are removed from it too.

**Chats are untrusted input.** Anyone in a chat can write text that an AI will read.

- `messages.md` starts with a notice that the text was written by other people, and invisible and
  direction-changing characters (zero-width, bidi controls, the Unicode tag block, control characters) are
  removed from it. `messages.json` is the raw Graph data and is not cleaned.
- Your token is sent only to `https://graph.microsoft.com/`. A paging link that points anywhere else is
  refused, and an inline image is fetched only from Graph's `hostedContents` endpoint, so a sender cannot
  make the tool request another address with your token by putting a URL in a message.
- With `--files`, a file attachment is downloaded through your own access, which means a sender can point
  one at any file you can read. Use `--files` only for chats you trust; downloaded files are never opened
  or scanned.
- Do not give the agent that reads an export unattended access to other powerful tools in the same
  session.

To report a vulnerability, see [SECURITY.md](SECURITY.md).

## Limits

- A file shared from someone else's OneDrive returns 403 and is only listed as a link.
- Graph returns only chats you are a member of.
- No presence (online status) or profile photo for other people; the token lacks `Presence.Read`.
- The Graph endpoints and the scopes on a browser token are not a documented contract and may change.

## Status

Experimental, version 0.2.0. Used by one person against one Microsoft 365 tenant on Linux. A GitHub
Actions workflow runs the tests on Python 3.10 to 3.13 and runs `ruff`, `bandit` and `pip-audit`;
dependencies have lower and upper bounds but no lock file. The unit tests are offline and do not cover
the live Graph API.

## Test

```bash
python3 -m unittest discover -s tests
```

## License

MIT, see `LICENSE`.
