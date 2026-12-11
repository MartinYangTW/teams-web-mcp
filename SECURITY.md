# Security policy

## Supported versions

Only the latest release (currently 0.1.x) gets fixes. This is an experimental project maintained by
one person, so response times are best effort.

## Reporting a vulnerability

Please do not open a public issue with exploit details.

- Use GitHub's private reporting: **Security -> Report a vulnerability** on this repository.
- If that option is not available, open an issue that says only that you have a security report and
  ask for a private channel. Do not include details, tokens or any chat content.

Include the version (`teams.py --version`), what you did, what you expected and what happened. Never
attach `token.json` or an export.

## What is sensitive

- `token.json`, the cookies and the browser profile in the shared data directory can be used to act as you.
  Only the sign-in commands (`login`, `token`, `keepalive`, `logout`) change them.
- An export contains private conversations and downloaded files in plain text.
- `messages.db` (written only by `poll` and `backfill`) contains private conversations in plain text.

## Known limits

- It relies on a browser-session token and Graph endpoints that are not a documented contract for
  this use, and may conflict with your organization's policy. Check before using it on a work account.
- Exports are not encrypted; folders are created `0700` and files `0600`. Anyone with root on the machine, or a program running as your account, can read them while the machine is on, and neither permissions nor full-disk encryption stops that, so run the tool only where you trust the administrators. Keep exports out of backups you do not control.
- Downloaded files are not scanned.
- Chat text is written by other people. It is labelled in `messages.md` and stripped of invisible characters there, but that reduces prompt-injection risk rather than removing it.
- With `--files`, an attachment reference chosen by a sender is downloaded with your access; use it only for chats you trust.
- Your token is only sent to `https://graph.microsoft.com/`; other hosts in paging links and image URLs are refused.
