#!/usr/bin/env python3
"""teams-web-mcp CLI: teams.py list [--topic X] | export <chat id or title> [--since ISO] [--files] [--out DIR] | status"""
from __future__ import annotations

import argparse
import json
import os
import sys
import urllib.error

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import teamscore as tc  # noqa: E402


def main() -> int:
    ap = argparse.ArgumentParser(prog="teams.py")
    ap.add_argument("--version", action="version", version=f"teams-web-mcp {tc.__version__}")
    sp = ap.add_subparsers(dest="cmd", required=True)
    a = sp.add_parser("list"); a.add_argument("--topic", default=""); a.add_argument("--type", default=""); a.add_argument("--limit", type=int, default=50)
    e = sp.add_parser("export"); e.add_argument("chat"); e.add_argument("--since", default=""); e.add_argument("--out", default="")
    e.add_argument("--no-images", action="store_true"); e.add_argument("--files", action="store_true", help="also download SharePoint/OneDrive file attachments")
    sp.add_parser("status")
    p = sp.add_parser("purge-exports", help="delete export folders under the default export root only; needs --yes")
    p.add_argument("--keep-days", type=int, default=None)
    p.add_argument("--yes", action="store_true")
    n = ap.parse_args()
    try:
        if n.cmd == "list":
            r = tc.list_chats(n.type, n.topic, n.limit)
        elif n.cmd == "export":
            r = tc.export_chat(n.chat, n.out, n.since, not n.no_images, n.files)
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
            r = [t for t in tc.token_status() if "graph" in t["aud"]]
    except tc.AuthError as ex:
        print(f"auth: {ex}", file=sys.stderr)
        return 2
    except (ValueError, urllib.error.HTTPError) as ex:  # e.g. a title matching several chats, or a Graph error
        print(f"error: {ex}", file=sys.stderr)
        return 1
    print(json.dumps(r, ensure_ascii=False, indent=1))
    return 0


if __name__ == "__main__":
    sys.exit(main())
