"""Local files of teams-web-mcp: the message database (poll, backfill, purge, searching without Graph) and
reply drafts.

Both hold private conversations in plain text, created 0600 in a 0700 directory. The database is written only
by poll and backfill, drafts only by reply and compose. A draft is a text file: nothing here can send a message,
every request to Graph is a GET. Nothing here notifies anyone: a caller that wants that runs poll and reads the
counts or `recent --local`.
"""
from __future__ import annotations

import calendar
import json
import os
import sqlite3
import time
import urllib.parse
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path

import teamscore as tc

HOME = Path(os.environ.get("TEAMS_WEB_MCP_HOME", Path.home() / ".local/share/teams-web-mcp"))
DB_PATH = HOME / "messages.db"
RETENTION_ENV = "TEAMS_WEB_MCP_KEEP_DAYS"
RETENTION_EVERY = 20 * 3600  # prune at most about once a day, however often poll runs
OVERLAP = 600  # seconds read again on every poll, for messages that appear late and recent edits or deletions
SCHEMA = """
CREATE TABLE IF NOT EXISTS messages(
  id TEXT PRIMARY KEY, chat_id TEXT, chat TEXT, members TEXT, time TEXT, sender TEXT, sender_id TEXT,
  text TEXT, files TEXT);
CREATE INDEX IF NOT EXISTS ix_time ON messages(time);
CREATE TABLE IF NOT EXISTS kv(k TEXT PRIMARY KEY, v TEXT);
"""


def _iso(t: float) -> str:
    return time.strftime("%Y-%m-%dT%H:%M:%SZ", time.gmtime(t))


def _epoch(iso: str) -> float:
    return calendar.timegm(time.strptime(iso, "%Y-%m-%dT%H:%M:%SZ"))


def retention_days() -> int | None:
    """Days of messages to keep. Unset or empty means keep everything; a bad value is an error, never "delete all"."""
    raw = os.environ.get(RETENTION_ENV, "").strip()
    if not raw:
        return None
    if not raw.isdigit() or int(raw) < 1:
        raise ValueError(f"{RETENTION_ENV} must be a whole number of days, 1 or more (got {raw!r})")
    return int(raw)


def connect(create: bool = False) -> sqlite3.Connection:
    if not DB_PATH.exists():
        if not create:
            raise ValueError("nothing is stored yet: run `teams.py backfill` or `teams.py poll` first")
        tc._private_dir(HOME)
        tc._mark_not_for_backup(HOME)
        os.close(os.open(DB_PATH, os.O_WRONLY | os.O_CREAT, 0o600))
    os.chmod(DB_PATH, 0o600)
    con = sqlite3.connect(DB_PATH, timeout=60)
    con.row_factory = sqlite3.Row
    con.execute("PRAGMA secure_delete=ON")
    con.executescript(SCHEMA)
    return con


def kv_get(con, k: str, default: str = "") -> str:
    r = con.execute("SELECT v FROM kv WHERE k=?", (k,)).fetchone()
    return r["v"] if r else default


def kv_set(con, k: str, v) -> None:
    con.execute("INSERT OR REPLACE INTO kv(k, v) VALUES(?, ?)", (k, str(v)))


# ------------------------------------------------------------------ fetching
def _fetch(con, since: str, max_chats: int, pages: int) -> dict:
    """Read every chat active since `since` back to `since` and store what is there."""
    me = tc.my_id()
    kv_set(con, "me", me)
    chats, cut = tc.active_chats(since, max_chats)
    with ThreadPoolExecutor(max_workers=tc.READERS) as pool:
        read = list(pool.map(lambda c: tc.chat_messages(c["id"], since, pages), chats))
    new = new_from_others = updated = removed = 0
    unfinished = []
    for c, (msgs, more) in zip(chats, read):
        label = tc._chat_label(c, me)
        members = tc.clean_untrusted(", ".join(m.get("displayName") or "" for m in c.get("members", [])))
        if more:
            unfinished.append(label)
        for m in msgs:
            key = f"{c['id']}/{m['id']}"
            if m.get("deletedDateTime"):
                removed += con.execute("DELETE FROM messages WHERE id=?", (key,)).rowcount
                continue
            if not tc._is_message(m):
                continue
            x = tc._message(m, c["id"], label, full=True)
            sender_id = ((m.get("from") or {}).get("user") or {}).get("id") or ""
            old = con.execute("SELECT text FROM messages WHERE id=?", (key,)).fetchone()
            if old is None:
                new += 1
                new_from_others += sender_id != me
            elif old["text"] != x["text"]:
                updated += 1
            con.execute("INSERT OR REPLACE INTO messages(id, chat_id, chat, members, time, sender, sender_id, text, files) "
                        "VALUES(?,?,?,?,?,?,?,?,?)", (key, c["id"], label, members, x["time"], x["from"], sender_id,
                                                      x["text"], json.dumps(x.get("files", []), ensure_ascii=False)))
    return {"since": since, "chats_read": len(chats), "new": new, "new_from_others": new_from_others,
            "updated": updated, "removed": removed, "more_chats_not_read": cut,
            "chats_not_read_back_to_since": unfinished}


def poll(first_days: int = 3) -> dict:
    """Store messages that arrived since the last poll. The first poll takes the last `first_days` days."""
    keep = retention_days()  # a bad value stops the poll before it does anything
    con = connect(create=True)
    try:
        started = time.time()
        mark = kv_get(con, "watermark")
        since = _iso(_epoch(mark) - OVERLAP) if mark else _iso(started - first_days * 86400)
        r = _fetch(con, since, 500, 100)
        complete = not r["more_chats_not_read"] and not r["chats_not_read_back_to_since"]
        if complete:  # otherwise the next poll reads the same window again
            kv_set(con, "watermark", _iso(started))
            if not kv_get(con, "stored_since"):
                kv_set(con, "stored_since", since)
        kv_set(con, "last_poll", _iso(started))
        if keep is not None and started - float(kv_get(con, "last_prune", "0")) >= RETENTION_EVERY:
            r["pruned"] = _delete_older(con, keep)
            kv_set(con, "last_prune", started)
        con.commit()
        return {"ok": True, "complete": complete, "baseline": not mark, **r}
    finally:
        con.close()


def backfill(days: int = 90, max_chats: int = 500) -> dict:
    """Store the last `days` days of every chat that was active in that time."""
    keep = retention_days()
    if keep is not None:
        days = min(days, keep)
    con = connect(create=True)
    try:
        started = time.time()
        since = _iso(started - days * 86400)
        r = _fetch(con, since, max_chats, 200)
        complete = not r["more_chats_not_read"] and not r["chats_not_read_back_to_since"]
        if complete:
            have = kv_get(con, "stored_since")
            kv_set(con, "stored_since", min(have, since) if have else since)
            if not kv_get(con, "watermark"):
                kv_set(con, "watermark", _iso(started))
                kv_set(con, "last_poll", _iso(started))
        con.commit()
        return {"ok": True, "complete": complete, **r}
    finally:
        con.close()


# ------------------------------------------------------------------ deleting
def _delete_older(con, keep_days: int) -> int:
    cutoff = _iso(time.time() - keep_days * 86400)
    n = con.execute("DELETE FROM messages WHERE time < ?", (cutoff,)).rowcount
    if kv_get(con, "stored_since") and kv_get(con, "stored_since") < cutoff:
        kv_set(con, "stored_since", cutoff)
    return n


def _old_drafts(keep_days: int | None) -> list[Path]:
    cutoff = None if keep_days is None else time.time() - keep_days * 86400
    return [p for p in sorted((HOME / "drafts").glob("*.txt")) if cutoff is None or p.stat().st_mtime < cutoff]


def purge(keep_days: int | None = None, dry_run: bool = False) -> dict:
    """Delete stored messages and drafts. keep_days=None removes the database file and every draft; otherwise
    only what is older."""
    drafts = _old_drafts(keep_days)
    if not dry_run:
        for p in drafts:
            p.unlink()
    if not DB_PATH.exists():
        return {"messages": 0, "database": False, "drafts": len(drafts)}
    con = connect()
    try:
        if keep_days is None:
            n = con.execute("SELECT count(*) c FROM messages").fetchone()["c"]
        else:
            n = con.execute("SELECT count(*) c FROM messages WHERE time < ?",
                            (_iso(time.time() - keep_days * 86400),)).fetchone()["c"]
        if not dry_run and keep_days is not None:
            _delete_older(con, keep_days)
            con.commit()
            con.execute("VACUUM")
    finally:
        con.close()
    if not dry_run and keep_days is None:
        for suffix in ("", "-journal", "-wal", "-shm"):
            Path(str(DB_PATH) + suffix).unlink(missing_ok=True)
    return {"messages": n, "database": keep_days is None, "drafts": len(drafts)}


# ------------------------------------------------------------------ reading the store
def status() -> dict | None:
    if not DB_PATH.exists():
        return None
    con = connect()
    try:
        return {"messages": con.execute("SELECT count(*) c FROM messages").fetchone()["c"],
                "stored_since": kv_get(con, "stored_since"), "last_poll": kv_get(con, "last_poll"),
                "keep_days": os.environ.get(RETENTION_ENV) or None}
    finally:
        con.close()


def _like(s: str) -> str:
    return "%" + s.replace("\\", "\\\\").replace("%", "\\%").replace("_", "\\_") + "%"


def query(text: str = "", sender: str = "", since: str = "", chat: str = "", to: str = "", mine: bool = False,
          limit: int = 20) -> dict:
    """Stored messages, newest first. `scope` says what the store covers and when it was last updated."""
    con = connect()
    try:
        where, args = ["time >= ?"], [since]
        if text:
            where.append("(text LIKE ? ESCAPE '\\' OR files LIKE ? ESCAPE '\\')")
            args += [_like(text)] * 2
        if sender:
            where.append("sender LIKE ? ESCAPE '\\'")
            args.append(_like(sender))
        if chat:
            where.append("(chat_id = ? OR chat LIKE ? ESCAPE '\\')")
            args += [chat, _like(chat)]
        if to:
            where.append("(chat LIKE ? ESCAPE '\\' OR members LIKE ? ESCAPE '\\')")
            args += [_like(to)] * 2
        if mine:
            where.append("sender_id = ?")
            args.append(kv_get(con, "me"))
        cond = " AND ".join(where)  # fixed fragments only; every value is a parameter
        total = con.execute(f"SELECT count(*) c FROM messages WHERE {cond}", args).fetchone()["c"]  # nosec B608
        rows = con.execute(f"SELECT * FROM messages WHERE {cond} ORDER BY time DESC LIMIT ?",  # nosec B608
                           [*args, limit]).fetchall()
        out = []
        for r in rows:
            t = r["text"]
            item = {"id": r["id"], "time": r["time"], "chat": r["chat"], "from": r["sender"],
                    "text": t if len(t) <= tc.PREVIEW else t[:tc.PREVIEW] + "..."}
            if r["files"] and r["files"] != "[]":
                item["files"] = json.loads(r["files"])
            out.append(item)
        stored = kv_get(con, "stored_since")
        return {"scope": {"source": "local", "since": since, "stored_since": stored, "last_poll": kv_get(con, "last_poll"),
                          "asked_further_back_than_stored": bool(stored) and since < stored, "matches": total},
                "messages": out}
    finally:
        con.close()


# ------------------------------------------------------------------ drafts (local text files; nothing is sent)
NOT_SENT = "Not sent. Open the chat and paste the text yourself."


def _draft_chat(ref: str) -> dict:
    """The one chat a draft is for: a chat id, a unique title, or a person's name (your 1:1 chat with them)."""
    if ref.startswith("19:"):
        return tc.get_json(f"{tc.GRAPH}/me/chats/{urllib.parse.quote(ref)}", {"$expand": "members"})
    me = tc.my_id()
    low = ref.casefold()
    params = {"$top": 50, "$expand": "members"}
    hits = []
    for c in tc.paged(f"{tc.GRAPH}/me/chats", params, max_pages=40):
        others = [m.get("displayName") or "" for m in c.get("members", []) if m.get("userId") != me]
        if low in ((c.get("topic") or "") + " " + " ".join(others)).casefold():
            hits.append(c)
    direct = [c for c in hits if c.get("chatType") == "oneOnOne"]
    for pick in (hits, [c for c in hits if low in (c.get("topic") or "").casefold()], direct):
        if len(pick) == 1:
            return pick[0]
    if not hits:
        raise ValueError(f"no chat matches {ref!r}. A new chat cannot be created here; start it in Teams")
    raise ValueError(f"{len(hits)} chats match {ref!r}: " + "; ".join(
        f"{tc._chat_label(c, me)} [{c['id']}]" for c in hits[:8]) + ". Pass the chat id")


def _write_draft(chat: dict, text: str, quoted: dict | None = None) -> dict:
    text = (text or "").strip()
    if not text:
        raise ValueError("the draft text is empty")
    me = tc.my_id()
    label = tc._chat_label(chat, me)
    members = [tc.clean_untrusted(m.get("displayName") or "") for m in chat.get("members", []) if m.get("userId") != me]
    link = chat.get("webUrl") or ""
    head = [NOT_SENT, f"Chat: {label}", f"Members besides you: {len(members)} ({', '.join(members[:8])}{', ...' if len(members) > 8 else ''})",
            f"Chat id: {chat['id']}"]
    if link:
        head.append(f"Open: {link}")
    if quoted:
        excerpt = " ".join(quoted["text"].split())[:200]
        head.append(f"Replying to {quoted['from']} ({quoted['time']}): {excerpt}")
    tc._private_dir(HOME)
    tc._mark_not_for_backup(HOME)
    folder = tc._private_dir(HOME / "drafts")
    stem = f"{time.strftime('%Y%m%d-%H%M%S')}-{tc._slug(label, 40)}"
    path, n = folder / f"{stem}.txt", 1
    while path.exists():
        n += 1
        path = folder / f"{stem}-{n}.txt"
    tc._write_private(path, "\n".join(head) + "\n----- text to paste -----\n" + text + "\n")
    return {"ok": True, "sent": False, "draft_file": str(path), "chat": label, "chat_id": chat["id"],
            "members": members[:12], "open": link, "text": text, "note": NOT_SENT}


def reply_draft(msg_id: str, text: str) -> dict:
    """Write a draft answering one message. Nothing is sent."""
    cid, _ = tc.split_id(msg_id)
    quoted = tc.show_message(msg_id)
    return _write_draft(_draft_chat(cid), text, quoted)


def compose_draft(to: str, text: str) -> dict:
    """Write a draft for a chat (id, title, or a person's name). Nothing is sent."""
    return _write_draft(_draft_chat(to), text)
