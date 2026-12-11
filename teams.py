#!/usr/bin/env python3
"""teams-web-mcp CLI: teams.py list [--topic X] | export <chat id or title> [--since ISO] [--files] [--out DIR]
| people <name or email> | person <email, id, me or name> [--levels N] [--no-reports] | status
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
                 "keepalive": authstore.keepalive_line()}
    except tc.AuthError as ex:
        print(f"auth: {ex}", file=sys.stderr)
        return 2
    except (ValueError, urllib.error.HTTPError) as ex:  # e.g. a title or name matching several, or a Graph error
        print(f"error: {ex}", file=sys.stderr)
        return 1
    print(json.dumps(r, ensure_ascii=False, indent=1))
    return 0


if __name__ == "__main__":
    sys.exit(main())
