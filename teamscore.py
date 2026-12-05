"""teams-web-mcp core: read Teams chats through Microsoft Graph with the Outlook Web session token.

The bearer token is read from a token store written by outlook-web-mcp: a JSON file `token.json`
in $OUTLOOK_WEB_MCP_HOME (default ~/.local/share/outlook-web-mcp) shaped like
{"<audience>": {"token": "<jwt>", "exp": <unix time>, "scp": "<scopes>"}}. Only the audience
graph.microsoft.com is used (scopes Chat.Read / Files.ReadWrite.All). No separate sign-in and no
app registration. Read-only: nothing is ever posted to Teams. Tokens are never printed or logged.
"""
from __future__ import annotations

import html
import json
import mimetypes
import os
import re
import time
import urllib.error
import urllib.parse
import urllib.request
from html.parser import HTMLParser
from pathlib import Path

__version__ = "0.1.0"

TOKEN_PATH = Path(os.environ.get("OUTLOOK_WEB_MCP_HOME", Path.home() / ".local/share/outlook-web-mcp")) / "token.json"
GRAPH = "https://graph.microsoft.com/v1.0"
EXPORT_ROOT = Path(os.environ.get("TEAMS_WEB_MCP_EXPORTS", Path.home() / ".local/share/teams-web-mcp/exports"))
HOSTED_RE = re.compile(r"https://graph\.microsoft\.com/(?:v1\.0|beta)/chats/[^/]+/messages/([^/]+)/hostedContents/([^/]+)/\$value")
URL_RE = re.compile(r"https?://[^\s<>\"')\]]+")
EXT = {"image/png": ".png", "image/jpeg": ".jpg", "image/jpg": ".jpg", "image/gif": ".gif", "image/webp": ".webp",
       "image/bmp": ".bmp", "image/heic": ".heic"}


class AuthError(Exception):
    pass


def load_tokens() -> dict:
    try:
        return json.loads(TOKEN_PATH.read_text())
    except (OSError, ValueError):
        return {}


def token_status(margin: int = 120) -> list[dict]:
    """Token metadata only (audience, seconds left, scopes); never the token itself."""
    now = time.time()
    return [{"aud": a, "expires_in": int(t["exp"] - now), "valid": t["exp"] - now > margin, "scp": t.get("scp", "")[:80]}
            for a, t in load_tokens().items()]


def _bearer() -> str:
    now = time.time()
    for aud, t in load_tokens().items():
        if "graph.microsoft" in aud and t["exp"] - now > 60:
            return t["token"]
    raise AuthError("no valid graph.microsoft.com token; sign in with outlook-web-mcp so token.json is refreshed")


def _open(url: str, params: dict | None = None, timeout: int = 60):
    if params:
        url += ("&" if "?" in url else "?") + urllib.parse.urlencode(params, safe="$,:")
    req = urllib.request.Request(url, headers={"Authorization": "Bearer " + _bearer(), "Accept": "application/json"})
    for attempt in range(4):
        try:
            return urllib.request.urlopen(req, timeout=timeout)
        except urllib.error.HTTPError as e:
            if e.code in (429, 503, 504) and attempt < 3:
                time.sleep(int(e.headers.get("Retry-After", 2 * (attempt + 1))))
                continue
            if e.code in (401, 403):
                raise AuthError(f"HTTP {e.code} {url.split('?')[0]} (token may lack scope or be expired)") from None
            raise


def get_json(url: str, params: dict | None = None) -> dict:
    with _open(url, params) as r:
        return json.loads(r.read())


def get_bytes(url: str, limit: int = 50_000_000) -> tuple[bytes, str]:
    with _open(url, timeout=120) as r:
        data = r.read(limit + 1)
        if len(data) > limit:
            raise ValueError(f"response larger than {limit} bytes")  # never keep a silently truncated file
        return data, r.headers.get("Content-Type", "").split(";")[0].strip().lower()


def download_to(url: str, dest: Path, limit: int = 2_000_000_000) -> str:
    """Stream a (large) file to disk; fail instead of truncating. Returns the content type."""
    n = 0
    tmp = dest.with_name(dest.name + ".part")
    with _open(url, timeout=300) as r, open(tmp, "wb") as f:
        ct = r.headers.get("Content-Type", "").split(";")[0].strip().lower()
        while chunk := r.read(1 << 20):
            n += len(chunk)
            if n > limit:
                f.close()
                tmp.unlink(missing_ok=True)
                raise ValueError(f"file larger than {limit} bytes")
            f.write(chunk)
    os.replace(tmp, dest)
    return ct


def paged(url: str, params: dict | None = None, max_pages: int = 100):
    for _ in range(max_pages):
        d = get_json(url, params)
        yield from d.get("value", [])
        url, params = d.get("@odata.nextLink"), None
        if not url:
            return


# ------------------------------------------------------------------ chats
def list_chats(chat_type: str = "", topic: str = "", limit: int = 50) -> list[dict]:
    params = {"$top": 50, "$expand": "members"}
    if chat_type:
        params["$filter"] = f"chatType eq '{chat_type}'"
    out = []
    for c in paged(f"{GRAPH}/me/chats", params, max_pages=40):
        t = c.get("topic") or ""
        names = [m.get("displayName") for m in c.get("members", []) if m.get("displayName")]
        if topic and topic.lower() not in (t + " " + " ".join(names)).lower():
            continue
        out.append({"chat_id": c["id"], "topic": t or "(no topic)", "type": c.get("chatType"),
                    "last_updated": c.get("lastUpdatedDateTime"), "members": names[:12], "member_count": len(names)})
        if len(out) >= limit:
            break
    return out


def resolve_chat(ref: str) -> tuple[str, str]:
    """ref is a chat id (19:...@thread.v2) or a unique topic substring. Returns (chat_id, topic)."""
    if ref.startswith("19:"):
        try:
            return ref, get_json(f"{GRAPH}/me/chats/{urllib.parse.quote(ref)}").get("topic") or ref
        except urllib.error.HTTPError:
            return ref, ref
    hits = list_chats(topic=ref, limit=200)
    hits = [h for h in hits if ref.lower() in h["topic"].lower()] or hits
    if len(hits) != 1:
        raise ValueError(f"{len(hits)} chats match {ref!r}: " + "; ".join(f"{h['topic']} [{h['chat_id']}]" for h in hits[:8]))
    return hits[0]["chat_id"], hits[0]["topic"]


# ------------------------------------------------------------------ html -> markdown
class _MD(HTMLParser):
    def __init__(self, img_map: dict[str, str]):
        super().__init__(convert_charrefs=True)
        self.o: list[str] = []
        self.img_map = img_map
        self.href: list[str | None] = []
        self.list_depth = 0

    def handle_starttag(self, tag, a):
        a = dict(a)
        if tag in ("br",):
            self.o.append("\n")
        elif tag in ("p", "div", "tr", "blockquote"):
            self.o.append("\n" + ("> " if tag == "blockquote" else ""))
        elif tag == "li":
            self.o.append("\n- ")
        elif tag in ("b", "strong"):
            self.o.append("**")
        elif tag in ("i", "em"):
            self.o.append("_")
        elif tag == "code":
            self.o.append("`")
        elif tag == "a":
            self.href.append(a.get("href"))
            self.o.append("[")
        elif tag == "td":
            self.o.append(" | ")
        elif tag == "img":
            src = a.get("src") or ""
            self.o.append(f"![{a.get('alt') or 'image'}]({self.img_map.get(src, src)})")
        elif tag == "attachment":
            self.o.append(f"\n(attachment {a.get('id', '')})")
        elif tag == "at":
            self.o.append("@")

    def handle_endtag(self, tag):
        if tag in ("b", "strong"):
            self.o.append("**")
        elif tag in ("i", "em"):
            self.o.append("_")
        elif tag == "code":
            self.o.append("`")
        elif tag == "a":
            h = self.href.pop() if self.href else None
            self.o.append(f"]({h})" if h else "]")
        elif tag in ("p", "div", "tr", "blockquote", "ul", "ol"):
            self.o.append("\n")

    def handle_data(self, d):
        self.o.append(d)


def to_markdown(src: str, img_map: dict[str, str] | None = None) -> str:
    p = _MD(img_map or {})
    p.feed(src or "")
    t = html.unescape("".join(p.o)).replace("\xa0", " ")
    t = re.sub(r"\[\]\([^)]*\)", "", t)
    t = re.sub(r"[ \t]+\n", "\n", t)
    return re.sub(r"\n{3,}", "\n\n", t).strip()


def _links(src: str) -> list[tuple[str, str]]:
    out = []

    class P(HTMLParser):
        cur = None

        def handle_starttag(s, tag, a):
            if tag == "a" and dict(a).get("href"):
                s.cur = [dict(a)["href"], ""]

        def handle_data(s, d):
            if s.cur:
                s.cur[1] += d

        def handle_endtag(s, tag):
            if tag == "a" and s.cur:
                out.append((s.cur[0], s.cur[1].strip()))
                s.cur = None
    P().feed(src or "")
    return out


# ------------------------------------------------------------------ export
def _slug(s: str, n: int = 60) -> str:
    return re.sub(r"[^\w.-]+", "_", s, flags=re.U).strip("_")[:n] or "chat"


def export_chat(ref: str, out_dir: str = "", since: str = "", include_images: bool = True,
                include_files: bool = False, max_pages: int = 200) -> dict:
    chat_id, topic = resolve_chat(ref)
    root = Path(out_dir).expanduser() if out_dir else EXPORT_ROOT / _slug(topic)
    att = root / "attachments"
    root.mkdir(parents=True, exist_ok=True)
    os.chmod(root, 0o700)
    cq = urllib.parse.quote(chat_id)
    raw = list(paged(f"{GRAPH}/me/chats/{cq}/messages", {"$top": 50}, max_pages=max_pages))
    msgs = [m for m in raw if m.get("messageType") == "message" and not m.get("deletedDateTime")]
    if since:
        msgs = [m for m in msgs if (m.get("createdDateTime") or "") >= since]
    msgs.sort(key=lambda m: m.get("createdDateTime") or "")

    img_map: dict[str, str] = {}
    st = {"images_downloaded": 0, "images_failed": 0, "files_downloaded": 0, "files_failed": 0}
    errors: list[str] = []
    if include_images:
        att.mkdir(exist_ok=True)
        for m in msgs:
            for src in re.findall(r'src="([^"]+)"', (m.get("body") or {}).get("content") or ""):
                src = html.unescape(src)
                if src in img_map:
                    continue
                mt = HOSTED_RE.match(src)
                if mt and "/chats/" in src:
                    url, name = src, f"{mt.group(1)}_{_slug(mt.group(2), 40)}"
                elif src.startswith("https://graph.microsoft.com/"):
                    url, name = src, f"{_slug(m['id'])}_{_slug(src.rsplit('/', 2)[-2], 40)}"
                else:
                    continue  # external image URL: leave as is
                done = list(att.glob(name + ".*"))
                if done:
                    img_map[src] = f"attachments/{done[0].name}"
                    continue
                try:
                    data, ct = get_bytes(url)
                    ext = EXT.get(ct) or mimetypes.guess_extension(ct) or ".bin"
                    (att / (name + ext)).write_bytes(data)
                    img_map[src] = f"attachments/{name}{ext}"
                    st["images_downloaded"] += 1
                except Exception as e:  # keep going; report at the end
                    st["images_failed"] += 1
                    errors.append(f"image {name}: {type(e).__name__} {e}"[:200])

    lines = [f"# {topic}", "", f"chat_id: `{chat_id}`  ", f"exported: {time.strftime('%Y-%m-%d %H:%M:%S')}  ",
             f"messages: {len(msgs)}", ""]
    links: dict[str, dict] = {}
    for m in msgs:
        who = ((m.get("from") or {}).get("user") or {}).get("displayName") or (m.get("from") or {}).get("application", {}).get("displayName") or "unknown"
        when = m.get("createdDateTime", "")
        body = m.get("body") or {}
        src = body.get("content") or ""
        text = to_markdown(src, img_map) if body.get("contentType") == "html" else src.strip()
        lines += [f"### {who} — {when}" + (" (edited)" if m.get("lastEditedDateTime") else ""), ""]
        if (m.get("subject")):
            lines += [f"**{m['subject']}**", ""]
        lines += [text or "_(no text)_", ""]
        for url, label in _links(src) + [(u, u) for u in URL_RE.findall(html.unescape(re.sub(r"<[^>]+>", " ", src)))]:
            if url.startswith("http") and "/hostedContents/" not in url:
                links.setdefault(url, {"url": url, "text": label or url, "sender": who, "timestamp": when, "message_id": m["id"]})
        for a in m.get("attachments") or []:
            cu, nm = a.get("contentUrl"), a.get("name") or a.get("id")
            if a.get("contentType") == "reference" and cu:
                local = ""
                if include_files:
                    try:
                        att.mkdir(exist_ok=True)
                        sid = "u!" + __import__("base64").urlsafe_b64encode(cu.encode()).decode().rstrip("=")
                        fn = f"{_slug(m['id'], 20)}_{_slug(nm or 'file', 80)}"
                        download_to(f"{GRAPH}/shares/{sid}/driveItem/content", att / fn)
                        local = f" → `attachments/{fn}`"
                        st["files_downloaded"] += 1
                    except Exception as e:
                        st["files_failed"] += 1
                        errors.append(f"file {nm}: {type(e).__name__} {e}"[:200])
                lines.append(f"- attachment: [{nm}]({cu}){local}")
                links.setdefault(cu, {"url": cu, "text": nm, "sender": who, "timestamp": when, "message_id": m["id"], "attachment": True})
            elif a.get("name"):
                lines.append(f"- {a.get('contentType')}: {a['name']}")
        for r in m.get("reactions") or []:
            lines.append(f"- reaction {r.get('reactionType')}")
        lines.append("")
    (root / "messages.md").write_text("\n".join(lines), encoding="utf-8")
    (root / "messages.json").write_text(json.dumps(msgs, ensure_ascii=False, indent=1), encoding="utf-8")
    (root / "links.json").write_text(json.dumps(list(links.values()), ensure_ascii=False, indent=1), encoding="utf-8")
    return {"topic": topic, "chat_id": chat_id, "messages": len(msgs),
            "first": msgs[0].get("createdDateTime") if msgs else None, "last": msgs[-1].get("createdDateTime") if msgs else None,
            "unique_links": len(links), **st, "errors": errors[:10], "dir": str(root),
            "files": {"markdown": str(root / "messages.md"), "json": str(root / "messages.json"), "links": str(root / "links.json"),
                      "attachments": str(att) if include_images else None}}
