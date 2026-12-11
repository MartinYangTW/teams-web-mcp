#!/usr/bin/env python3
"""teams-web-mcp CLI: teams.py list [--topic X] | export <chat id or title> [--since ISO] [--files] [--out DIR]
| people <name or email> | person <email, id, me or name> [--levels N] [--no-reports] | status
| recent | search [query] | sent [query] | show <id> | thread <id or chat>
| poll | backfill [--days N] | purge [--keep-days N] --yes
| reply <id> --text T | compose --to <chat or person> --text T   (local draft files; nothing is sent)
| login | token | token-check | logout | keepalive | keepalive-log"""
from __future__ import annotations

import argparse
import json
import os
import sys
import urllib.error

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import authstore  # noqa: E402
import sessioncli  # noqa: E402
import teamscore as tc  # noqa: E402
import teamsstore as store  # noqa: E402


def main() -> int:
    ap = argparse.ArgumentParser(prog="teams.py")
    ap.add_argument("--version", action="version", version=f"teams-web-mcp {tc.__version__}")
    sp = ap.add_subparsers(dest="cmd", required=True)
    a = sp.add_parser("list"); a.add_argument("--topic", default=""); a.add_argument("--type", default=""); a.add_argument("--limit", type=int, default=50)
    e = sp.add_parser("export"); e.add_argument("chat"); e.add_argument("--since", default=""); e.add_argument("--out", default="")
    e.add_argument("--no-images", action="store_true"); e.add_argument("--files", action="store_true", help="also download SharePoint/OneDrive file attachments")
    f = sp.add_parser("people", help="search the directory by name or email prefix"); f.add_argument("query"); f.add_argument("--limit", type=int, default=10)
    o = sp.add_parser("person", help="profile card, manager and direct reports of one person")
    o.add_argument("person", help='email, directory id, "me", or a name that matches one person')
    o.add_argument("--levels", type=int, default=1, help="manager levels to walk up (0 none, max 15)")
    o.add_argument("--no-reports", action="store_true")
    r_ = sp.add_parser("recent", help="newest messages across your chats")
    r_.add_argument("--days", type=int, default=3); r_.add_argument("--limit", type=int, default=30)
    r_.add_argument("--chats", type=int, default=30, help="most recently active chats to read at most")
    r_.add_argument("--local", action="store_true", help="read the stored messages (see poll) instead of Graph")
    for name, text in (("search", "find messages by text and/or sender"), ("sent", "find messages you sent")):
        q = sp.add_parser(name, help=text)
        q.add_argument("query", nargs="?", default=""); q.add_argument("--since", default="", help="2026-12-01; overrides --days")
        q.add_argument("--days", type=int, default=14); q.add_argument("--limit", type=int, default=20)
        q.add_argument("--chats", type=int, default=30, help="most recently active chats to read at most")
        q.add_argument("--local", action="store_true", help="search the stored messages (see poll) instead of Graph")
        if name == "search":
            q.add_argument("--sender", default=""); q.add_argument("--chat", default="", help="read only this chat (id or title)")
        else:
            q.add_argument("--to", default="", help="only chats whose title or member names contain this")
    h = sp.add_parser("show", help="one message with its full text"); h.add_argument("id", help="chat-id/message-id")
    d = sp.add_parser("thread", help="the conversation of a message or chat, oldest first")
    d.add_argument("id", help="message id (chat-id/message-id), chat id or unique title"); d.add_argument("--limit", type=int, default=50)
    rp = sp.add_parser("reply", help="write a local draft answering a message (nothing is sent)")
    rp.add_argument("id", help="chat-id/message-id")
    cp = sp.add_parser("compose", help="write a local draft for a chat (nothing is sent)")
    cp.add_argument("--to", required=True, help="chat id, unique title, or a person's name for your 1:1 chat")
    for x in (rp, cp):
        g = x.add_mutually_exclusive_group(required=True)
        g.add_argument("--text"); g.add_argument("--text-file")
    pl = sp.add_parser("poll", help="store messages that arrived since the last poll")
    pl.add_argument("--days", type=int, default=3, help="how far the first poll goes back")
    bf = sp.add_parser("backfill", help="store the last N days of messages")
    bf.add_argument("--days", type=int, default=90); bf.add_argument("--chats", type=int, default=500)
    pg = sp.add_parser("purge", help="delete stored messages (not exports); needs --yes")
    pg.add_argument("--keep-days", type=int, default=None); pg.add_argument("--yes", action="store_true")
    sp.add_parser("status")
    sessioncli.add_parsers(sp, token_aud="graph", check_aud="graph")
    p = sp.add_parser("purge-exports", help="delete export folders under the default export root only; needs --yes")
    p.add_argument("--keep-days", type=int, default=None)
    p.add_argument("--yes", action="store_true")
    n = ap.parse_args()
    if n.cmd in sessioncli.COMMANDS:
        return sessioncli.run(n)
    try:
        if n.cmd == "list":
            r = tc.list_chats(n.type, n.topic, n.limit)
        elif n.cmd == "export":
            r = tc.export_chat(n.chat, n.out, n.since, not n.no_images, n.files)
        elif n.cmd in ("reply", "compose"):
            if n.text_file:
                with open(n.text_file, encoding="utf-8") as fh:
                    body = fh.read()
            else:
                body = n.text
            r = store.reply_draft(n.id, body) if n.cmd == "reply" else store.compose_draft(n.to, body)
        elif n.cmd == "poll":
            r = store.poll(max(n.days, 0))
        elif n.cmd == "backfill":
            r = store.backfill(max(n.days, 1), min(max(n.chats, 1), 500))
        elif n.cmd == "purge":
            if n.keep_days is not None and n.keep_days < 0:
                print("error: --keep-days must be 0 or more", file=sys.stderr)
                return 2
            r = store.purge(n.keep_days, dry_run=not n.yes)
            if not n.yes:
                print(json.dumps({"ok": False, "would_delete": r, "error": "nothing deleted; add --yes"}, indent=1))
                return 2
        elif n.cmd == "recent" and n.local:
            r = store.query(since=tc._since("", n.days), limit=min(max(n.limit, 1), 200))
        elif n.cmd == "search" and n.local:
            if not n.query and not n.sender:
                raise ValueError("give a query or --sender")
            r = store.query(n.query, n.sender, tc._since(n.since, n.days), n.chat, limit=min(max(n.limit, 1), 200))
        elif n.cmd == "sent" and n.local:
            r = store.query(n.query, since=tc._since(n.since, n.days), to=n.to, mine=True, limit=min(max(n.limit, 1), 200))
        elif n.cmd == "recent":
            r = tc.recent_messages(n.days, min(max(n.limit, 1), 200), min(max(n.chats, 1), 200))
        elif n.cmd == "search":
            r = tc.search_messages(n.query, n.sender, n.since, n.days, n.chat, min(max(n.chats, 1), 200), min(max(n.limit, 1), 200))
        elif n.cmd == "sent":
            r = tc.sent_messages(n.query, n.to, n.since, n.days, min(max(n.chats, 1), 200), min(max(n.limit, 1), 200))
        elif n.cmd == "show":
            r = tc.show_message(n.id)
        elif n.cmd == "thread":
            r = tc.thread_messages(n.id, min(max(n.limit, 1), 500))
        elif n.cmd == "people":
            r = tc.find_people(n.query, min(max(n.limit, 1), 50))
        elif n.cmd == "person":
            r = tc.get_person(n.person, min(max(n.levels, 0), 15), not n.no_reports)
        elif n.cmd == "purge-exports":
            if n.keep_days is not None and n.keep_days < 0:
                print("error: --keep-days must be 0 or more", file=sys.stderr)
                return 2
            r = tc.purge_exports(n.keep_days, dry_run=not n.yes)
            if not n.yes:
                r = {"ok": False, "would_delete": r, "error": "nothing deleted; add --yes"}
                print(json.dumps(r, ensure_ascii=False, indent=1))
                return 2
        else:
            r = {"tokens": [t for t in tc.token_status() if "graph" in t["aud"]],
                 "keepalive": authstore.keepalive_line(), "store": store.status()}
    except tc.AuthError as ex:
        print(f"auth: {ex}", file=sys.stderr)
        return 2
    except (OSError, ValueError, urllib.error.HTTPError) as ex:  # e.g. a title or name matching several, or a Graph error
        print(f"error: {ex}", file=sys.stderr)
        return 1
    print(json.dumps(r, ensure_ascii=False, indent=1))
    return 0


if __name__ == "__main__":
    sys.exit(main())
