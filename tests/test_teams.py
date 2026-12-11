import io
import json
import os
import sys
import tempfile
import time
import unittest
from pathlib import Path
from unittest import mock

sys.path.insert(0, os.path.join(os.path.dirname(__file__), ".."))
import teamscore as tc  # noqa: E402

HOSTED = "https://graph.microsoft.com/v1.0/chats/19:abc@thread.v2/messages/1792/hostedContents/aWQ9/$value"


class ConversionTests(unittest.TestCase):
    def test_markdown_image_and_link(self):
        src = f'<p>hi <b>x</b> <a href="https://e.com/a">link</a></p><img src="{HOSTED}" alt="pic">'
        md = tc.to_markdown(src, {HOSTED: "attachments/1_2.png"})
        self.assertIn("**x**", md)
        self.assertIn("[link](https://e.com/a)", md)
        self.assertIn("![pic](attachments/1_2.png)", md)

    def test_hosted_regex(self):
        m = tc.HOSTED_RE.match(HOSTED)
        self.assertTrue(m)
        self.assertEqual(m.group(1), "1792")

    def test_links(self):
        self.assertEqual(tc._links('<a href="https://x.y/z">t</a>'), [("https://x.y/z", "t")])


class SafetyTests(unittest.TestCase):
    def test_token_only_goes_to_graph(self):
        self.assertEqual(tc._graph_only("https://graph.microsoft.com/v1.0/me/chats"), "https://graph.microsoft.com/v1.0/me/chats")
        for bad in ("http://graph.microsoft.com/v1.0/me", "https://evil.example/x", "file:///etc/passwd",
                    "https://graph.microsoft.com.evil.example/v1.0/x", "https://graph.microsoft.com@evil.example/x"):
            with self.assertRaises(ValueError, msg=bad):
                tc._graph_only(bad)

    def test_a_next_link_on_another_host_is_refused(self):
        pages = [{"value": [1], "@odata.nextLink": "https://evil.example/next"}]
        with mock.patch.object(tc, "get_json", side_effect=lambda u, p=None: pages.pop(0)):
            with self.assertRaises(ValueError):
                list(tc.paged("https://graph.microsoft.com/v1.0/me/chats"))

    def test_only_hosted_contents_images_are_fetched(self):
        self.assertEqual(tc.inline_image_target(HOSTED, "m1")[0], HOSTED)
        channel = "https://graph.microsoft.com/v1.0/teams/t1/channels/c1/messages/9/hostedContents/h1/$value"
        self.assertIsNotNone(tc.inline_image_target(channel, "m1"))
        for hostile in ("https://graph.microsoft.com/v1.0/me/messages/AAA/$value",
                        "https://graph.microsoft.com/v1.0/me/drive/root/children",
                        "https://graph.microsoft.com.evil.example/v1.0/x/hostedContents/1/$value",
                        "https://evil.example/hostedContents/1/$value", "http://graph.microsoft.com/v1.0/x/hostedContents/1/$value"):
            self.assertIsNone(tc.inline_image_target(hostile, "m1"), hostile)

    def test_clean_untrusted_strips_invisible_text_but_keeps_real_text(self):
        self.assertEqual(tc.clean_untrusted("ig\u200bnore\u202e this\U000e0041\x07"), "ignore this")
        keep = "line1\n\tline2 \u4e2d\u6587 \U0001F600"
        self.assertEqual(tc.clean_untrusted(keep), keep)


class ExportTests(unittest.TestCase):
    def test_export_is_private_labelled_clean_and_fetches_only_hosted_images(self):
        msg = {"id": "1792", "messageType": "message", "createdDateTime": "2026-12-01T00:00:00Z",
               "from": {"user": {"displayName": "Bob"}},
               "body": {"contentType": "html", "content":
                        f'<p>hello\u200b world</p><img src="{HOSTED}"><img src="https://graph.microsoft.com/v1.0/me/messages/AAA/$value">'
                        '<img src="https://evil.example/x.png">'}}
        fetched = []

        def fake_bytes(url, limit=0):
            fetched.append(url)
            return b"png", "image/png"

        with tempfile.TemporaryDirectory() as d:
            with mock.patch.object(tc, "resolve_chat", return_value=("19:abc@thread.v2", "Topic")), \
                    mock.patch.object(tc, "paged", return_value=iter([msg])), \
                    mock.patch.object(tc, "get_bytes", side_effect=fake_bytes):
                r = tc.export_chat("Topic", out_dir=d + "/out")
            self.assertEqual(fetched, [HOSTED])  # nothing the sender chose besides the hostedContents image
            self.assertEqual(r["images_downloaded"], 1)
            md = (Path(d) / "out" / "messages.md").read_text(encoding="utf-8")
            self.assertIn("written by other people", md)
            self.assertIn("hello world", md)
            self.assertNotIn("\u200b", md)
            self.assertIn("\u200b", json.dumps(json.loads((Path(d) / "out" / "messages.json").read_text()), ensure_ascii=False))
            for p in (Path(d) / "out").rglob("*"):
                expect = 0o700 if p.is_dir() else 0o600
                self.assertEqual(p.stat().st_mode & 0o777, expect, str(p))


class BackupMarkerTests(unittest.TestCase):
    def test_default_export_root_is_marked_and_purge_keeps_the_marker(self):
        with tempfile.TemporaryDirectory() as d:
            root = Path(d) / "exports"
            msg = {"id": "1", "messageType": "message", "createdDateTime": "2026-12-01T00:00:00Z",
                   "from": {"user": {"displayName": "Bob"}}, "body": {"contentType": "text", "content": "hi"}}
            with mock.patch.object(tc, "EXPORT_ROOT", root), \
                    mock.patch.object(tc, "resolve_chat", return_value=("19:abc@thread.v2", "Topic")), \
                    mock.patch.object(tc, "paged", return_value=iter([msg])):
                tc.export_chat("Topic", include_images=False)
                self.assertTrue((root / "CACHEDIR.TAG").read_text().startswith("Signature: 8a477f597d28d172789f06886806bc55"))
                tc.purge_exports(None)
                self.assertTrue((root / "CACHEDIR.TAG").exists())  # purge removes folders, never the marker
                self.assertEqual([p.name for p in root.iterdir()], ["CACHEDIR.TAG"])


def _fake_graph(routes):
    """get_json stand-in: routes maps a URL suffix to a response dict or an HTTP status code."""
    calls = []

    def fake(url, params=None, headers=None):
        calls.append((url, params, headers))
        for suffix, resp in routes.items():
            if url.endswith(suffix):
                if isinstance(resp, int):
                    raise tc.urllib.error.HTTPError(url, resp, "x", {}, io.BytesIO())
                return resp
        raise AssertionError("unexpected " + url)
    return fake, calls


class PeopleTests(unittest.TestCase):
    ALICE = {"id": "a1", "displayName": "Alice\u200b Wu", "mail": "alice@x.com", "jobTitle": "", "businessPhones": ["+1 1", ""],
             "officeLocation": "B2-301", "mobilePhone": None}

    def test_person_card_manager_chain_and_reports(self):
        fake, calls = _fake_graph({
            "/users/alice@x.com": self.ALICE,
            "/users/a1/manager": {"id": "b1", "displayName": "Bob"},
            "/users/b1/manager": {"id": "c1", "displayName": "Carol"},
            "/users/c1/manager": 404,
            "/users/a1/directReports": {"value": [{"id": "d1", "displayName": "dan"},
                                                  {"id": "e1", "displayName": "Eve", "@odata.type": "#microsoft.graph.orgContact"}]}})
        with mock.patch.object(tc, "get_json", side_effect=fake):
            r = tc.get_person("alice@x.com", manager_levels=15)
        self.assertEqual(r["name"], "Alice Wu")  # invisible characters removed
        self.assertEqual(r["phones"], ["+1 1"])
        self.assertNotIn("title", r)  # empty fields dropped
        self.assertNotIn("mobile", r)
        self.assertEqual(r["office"], "B2-301")
        self.assertEqual(r["manager"]["name"], "Bob")
        self.assertEqual([m["name"] for m in r["manager_chain"]], ["Bob", "Carol"])
        self.assertEqual(r["direct_reports_count"], 2)
        self.assertEqual([d["name"] for d in r["direct_reports"]], ["dan", "Eve"])
        self.assertEqual(r["direct_reports"][1]["kind"], "orgContact")
        self.assertTrue(all(u.startswith("https://graph.microsoft.com/v1.0/") for u, _, _ in calls))

    def test_manager_cycle_stops(self):
        fake, _ = _fake_graph({"/me": self.ALICE, "/users/a1/manager": {"id": "b1", "displayName": "Bob"},
                               "/users/b1/manager": {"id": "a1", "displayName": "Alice"}})
        with mock.patch.object(tc, "get_json", side_effect=fake):
            r = tc.get_person("me", manager_levels=15, direct_reports=False)
        self.assertEqual([m["name"] for m in r["manager_chain"]] if "manager_chain" in r else [r["manager"]["name"]], ["Bob"])
        self.assertNotIn("direct_reports", r)

    def test_alias_address_falls_back_to_mail_filter_and_quotes_are_escaped(self):
        fake, calls = _fake_graph({"/users/o%27neil@x.com": 404, "/users": {"value": [self.ALICE]}})
        with mock.patch.object(tc, "get_json", side_effect=fake):
            self.assertEqual(tc.resolve_person("o'neil@x.com")["id"], "a1")
        self.assertEqual(calls[1][1]["$filter"], "mail eq 'o''neil@x.com'")

    def test_name_must_match_one_person(self):
        two = {"value": [{"displayName": "Ann Lee"}, {"displayName": "Ann Lin", "mail": "al@x.com"}]}
        fake, calls = _fake_graph({"/users": two})
        with mock.patch.object(tc, "get_json", side_effect=fake):
            with self.assertRaises(ValueError) as e:
                tc.resolve_person("Ann")
            self.assertIn("al@x.com", str(e.exception))
            self.assertEqual(tc.resolve_person("ann lin")["mail"], "al@x.com")  # an exact name wins
        self.assertEqual(calls[0][2], {"ConsistencyLevel": "eventual"})

    def test_search_strips_quotes_from_the_query(self):
        fake, calls = _fake_graph({"/users": {"value": [self.ALICE]}})
        with mock.patch.object(tc, "get_json", side_effect=fake):
            self.assertEqual(tc.find_people('al" OR "x')[0]["mail"], "alice@x.com")
        self.assertEqual(calls[0][1]["$search"].count('"'), 6)  # only the three phrases the tool builds
        with self.assertRaises(ValueError):
            tc.find_people('  ""  ')


class PurgeTests(unittest.TestCase):
    def test_purge_exports_touches_only_folders_under_the_default_root(self):
        with tempfile.TemporaryDirectory() as d:
            root, outside = Path(d) / "exports", Path(d) / "outside"
            for p in (root / "old", root / "new", outside):
                p.mkdir(parents=True)
                (p / "f.txt").write_text("x")
            os.utime(root / "old", (1, 1))
            (root / "link").symlink_to(outside)
            with mock.patch.object(tc, "EXPORT_ROOT", root):
                self.assertEqual(tc.purge_exports(30, dry_run=True)["folders"], ["old"])
                self.assertTrue((root / "old").exists())  # a dry run deletes nothing
                self.assertEqual(tc.purge_exports(30)["folders"], ["old"])
                self.assertFalse((root / "old").exists())
                self.assertTrue((root / "new").exists())
                self.assertEqual(sorted(tc.purge_exports(None)["folders"]), ["new"])
            self.assertTrue((outside / "f.txt").exists())  # a symlink is never followed
            self.assertTrue(root.joinpath("link").is_symlink())



class TokenContractTests(unittest.TestCase):
    def _with_tokens(self, data):
        d = tempfile.mkdtemp()
        path = Path(d) / "token.json"
        path.write_text(json.dumps(data))
        return mock.patch.object(tc, "TOKEN_PATH", path)

    def test_expired_graph_token_is_explained_even_if_the_outlook_token_is_fresh(self):
        now = __import__("time").time()
        data = {"https://outlook.office.com": {"token": "o", "exp": now + 3600, "scp": ""},
                "https://graph.microsoft.com": {"token": "g", "exp": now - 600, "scp": ""}}
        with self._with_tokens(data), self.assertRaises(tc.AuthError) as cm:
            tc._bearer()
        msg = str(cm.exception)
        self.assertIn("expired 10 min ago", msg)
        self.assertIn("teams.py token", msg)
        self.assertNotIn("\"g\"", msg)

    def test_missing_graph_token_is_explained(self):
        with self._with_tokens({"https://outlook.office.com": {"token": "o", "exp": 9e9, "scp": ""}}), \
                self.assertRaises(tc.AuthError) as cm:
            tc._bearer()
        self.assertIn("no graph.microsoft.com token", str(cm.exception))

    def test_valid_graph_token_is_used(self):
        with self._with_tokens({"https://graph.microsoft.com": {"token": "g", "exp": 9e9, "scp": ""}}):
            self.assertEqual(tc._bearer(), "g")


class SharedFiles(unittest.TestCase):
    def test_shared_sign_in_files_match_the_other_repository(self):
        here = Path(__file__).resolve().parents[1]
        other = here.parent / "outlook-web-mcp"
        if not (other / "authstore.py").is_file():
            self.skipTest("outlook-web-mcp is not checked out next to this repository")
        for name in ("authstore.py", "session.py", "sessioncli.py"):
            self.assertEqual((here / name).read_text(), (other / name).read_text(), name)


CID = "19:abc@thread.v2"


def _msg(mid, when, who, text, kind="message", **more):
    return {"id": mid, "createdDateTime": when, "messageType": kind, "from": {"user": {"id": who, "displayName": who.title()}},
            "body": {"contentType": "html", "content": f"<p>{text}</p>"}, **more}


class MessageTests(unittest.TestCase):
    def setUp(self):
        now = time.time()
        at = lambda h: time.strftime("%Y-%m-%dT%H:%M:%SZ", time.gmtime(now - h * 3600))
        self.msgs = [_msg("3", at(1), "me", "I will send the log"), _msg("2", at(2), "pat", "Please send the LOG\u200b file"),
                     _msg("9", at(3), "pat", "joined", kind="systemEventMessage"), _msg("1", at(24 * 40), "pat", "old log")]
        chats = {"value": [{"id": CID, "topic": "", "members": [{"userId": "me", "displayName": "Me"}, {"userId": "pat", "displayName": "Pat"}],
                            "lastMessagePreview": {"createdDateTime": at(1)}}]}

        def get_json(url, params=None, headers=None):
            if url.endswith("/me"):
                return {"id": "me"}
            if url.endswith("/me/chats"):
                return chats
            if url.endswith("/messages"):
                return {"value": self.msgs}
            if url.rsplit("/", 1)[-1].isdigit():
                return next(m for m in self.msgs if m["id"] == url.rsplit("/", 1)[-1])
            return {"topic": "Log chat"}
        self.patch = mock.patch.object(tc, "get_json", get_json)
        self.patch.start()
        self.addCleanup(self.patch.stop)

    def test_search_matches_text_and_sender_inside_the_window_and_says_how_far_it_looked(self):
        r = tc.search_messages("log", sender="pat")
        self.assertEqual([m["id"] for m in r["messages"]], [f"{CID}/2"])  # not the old one, not mine
        self.assertEqual(r["messages"][0]["text"], "Please send the LOG file")  # invisible character removed
        self.assertEqual(r["messages"][0]["chat"], "Pat")  # a chat without a title is named after the others
        self.assertEqual((r["scope"]["chats_read"], r["scope"]["more_chats_not_read"]), (1, False))
        self.assertRaises(ValueError, tc.search_messages)
        self.assertRaises(ValueError, tc.search_messages, "x", since="last week")

    def test_sent_and_recent(self):
        self.assertEqual([m["id"] for m in tc.sent_messages()["messages"]], [f"{CID}/3"])
        self.assertEqual(tc.sent_messages(to="nobody")["scope"]["chats_read"], 0)
        self.assertEqual([m["id"] for m in tc.recent_messages(limit=5)["messages"]], [f"{CID}/3", f"{CID}/2"])

    def test_show_and_thread(self):
        self.assertEqual(tc.show_message(f"{CID}/2")["from"], "Pat")
        self.assertRaises(ValueError, tc.show_message, "2")
        r = tc.thread_messages(f"{CID}/1", limit=1)  # reads back far enough to include the asked message
        self.assertTrue(r["asked_message_included"])
        self.assertEqual([m["id"].rsplit("/", 1)[1] for m in r["messages"]], ["1", "2", "3"])


class StoreTests(unittest.TestCase):
    def setUp(self):
        import teamsstore
        self.store = teamsstore
        home = Path(tempfile.mkdtemp()) / "data"
        for p in (mock.patch.object(teamsstore, "HOME", home), mock.patch.object(teamsstore, "DB_PATH", home / "messages.db"),
                  mock.patch.object(tc, "my_id", lambda: "me"), mock.patch.object(tc, "active_chats", self._chats),
                  mock.patch.object(tc, "chat_messages", self._messages)):
            p.start()
            self.addCleanup(p.stop)
        self.at = lambda h: time.strftime("%Y-%m-%dT%H:%M:%SZ", time.gmtime(time.time() - h * 3600))
        self.msgs = [_msg("2", self.at(1), "me", "100% done"), _msg("1", self.at(30), "pat", "send the report")]
        self.unfinished = False
        self.asked = []

    def _chats(self, since, max_chats):
        return [{"id": CID, "topic": "Reports", "members": [{"userId": "pat", "displayName": "Pat Lee"}]}], False

    def _messages(self, chat_id, since, pages=4):
        self.asked.append(since)
        return [m for m in self.msgs if m["createdDateTime"] >= since], self.unfinished

    def test_poll_is_incremental_private_and_does_not_duplicate(self):
        r = self.store.poll()
        self.assertEqual((r["baseline"], r["new"], r["new_from_others"], r["complete"]), (True, 2, 1, True))
        self.assertEqual(os.stat(self.store.DB_PATH).st_mode & 0o777, 0o600)
        self.assertEqual(os.stat(self.store.HOME).st_mode & 0o777, 0o700)
        r = self.store.poll()
        self.assertEqual((r["baseline"], r["new"]), (False, 0))
        self.assertLess(self.asked[0], self.asked[1])  # the second poll reads only the recent window
        self.msgs[0] = dict(self.msgs[0], createdDateTime=self.at(0), deletedDateTime=self.at(0))
        self.assertEqual(self.store.poll()["removed"], 1)
        self.assertEqual(self.store.status()["messages"], 1)

    def test_an_incomplete_poll_reads_the_same_window_again(self):
        self.unfinished = True
        self.assertFalse(self.store.poll()["complete"])
        self.assertTrue(self.store.poll()["baseline"])

    def test_local_query_and_scope(self):
        self.assertRaises(ValueError, self.store.query)  # nothing stored yet
        self.store.backfill(days=7)
        q = self.store.query
        self.assertEqual([m["id"] for m in q("report", since=self.at(48))["messages"]], [f"{CID}/1"])
        self.assertEqual(q("100%", since=self.at(48))["scope"]["matches"], 1)  # % is text, not a wildcard
        self.assertEqual(q("10_%", since=self.at(48))["scope"]["matches"], 0)
        self.assertEqual([m["from"] for m in q(since=self.at(48), mine=True, to="pat lee")["messages"]], ["Me"])
        self.assertTrue(q(since=self.at(24 * 30))["scope"]["asked_further_back_than_stored"])

    def test_purge_and_retention(self):
        self.store.backfill(days=7)
        self.assertEqual(self.store.purge(1, dry_run=True)["messages"], 1)
        self.assertEqual(self.store.status()["messages"], 2)
        self.store.purge(1)
        self.assertEqual(self.store.status()["messages"], 1)
        self.store.purge()
        self.assertFalse(self.store.DB_PATH.exists())
        with mock.patch.dict(os.environ, {"TEAMS_WEB_MCP_KEEP_DAYS": "0"}):
            self.assertRaises(ValueError, self.store.poll)
        self.assertFalse(self.store.DB_PATH.exists())


class DraftTests(unittest.TestCase):
    CHATS = [{"id": CID, "chatType": "oneOnOne", "topic": None, "webUrl": "https://teams.microsoft.com/l/chat/x",
              "members": [{"userId": "me", "displayName": "Me"}, {"userId": "pat", "displayName": "Pat Lee"}]},
             {"id": "19:grp@thread.v2", "chatType": "group", "topic": "Pat and team", "members": [{"userId": "pat", "displayName": "Pat Lee"}]},
             {"id": "19:two@thread.v2", "chatType": "group", "topic": "Release", "members": [{"userId": "sam", "displayName": "Sam"}]}]

    def setUp(self):
        import teamsstore
        self.store = teamsstore
        home = Path(tempfile.mkdtemp()) / "data"
        self.requests = []

        def urlopen(req, timeout=60):
            self.requests.append((req.get_method(), req.data))
            url = req.full_url.split("?")[0]
            if url.endswith("/me"):
                body = {"id": "me"}
            elif url.endswith("/me/chats"):
                body = {"value": self.CHATS}
            elif url.endswith("/messages/7"):
                body = _msg("7", "2026-12-01T00:00:00Z", "pat", "when is the build?")
            else:
                body = self.CHATS[0]
            return io.BytesIO(json.dumps(body).encode())

        for p in (mock.patch.object(teamsstore, "HOME", home), mock.patch.object(teamsstore, "DB_PATH", home / "messages.db"),
                  mock.patch.object(tc, "_bearer", lambda: "t"), mock.patch("urllib.request.urlopen", urlopen)):
            p.start()
            self.addCleanup(p.stop)

    def test_reply_and_compose_write_private_files_and_only_read_from_graph(self):
        r = self.store.reply_draft(f"{CID}/7", "Friday.")
        f = Path(r["draft_file"])
        self.assertEqual(os.stat(f).st_mode & 0o777, 0o600)
        body = f.read_text()
        self.assertIn("Not sent", body)
        self.assertIn("Replying to Pat", body)
        self.assertTrue(body.endswith("----- text to paste -----\nFriday.\n"))
        self.assertFalse(r["sent"])
        self.assertEqual(self.store.compose_draft("pat lee", "Hi")["chat_id"], CID)  # a name means the 1:1 chat
        self.assertEqual(self.store.compose_draft("release", "Hi")["chat"], "Release")
        self.assertEqual({m for m, _ in self.requests}, {"GET"})
        self.assertEqual({d for _, d in self.requests}, {None})

    def test_unclear_target_and_empty_text_write_nothing(self):
        self.assertRaisesRegex(ValueError, "no chat matches", self.store.compose_draft, "nobody", "Hi")
        self.assertRaisesRegex(ValueError, "empty", self.store.compose_draft, "release", "  ")
        self.assertFalse((self.store.HOME / "drafts").exists())

    def test_purge_removes_drafts(self):
        f = Path(self.store.compose_draft("release", "Hi")["draft_file"])
        self.assertEqual(self.store.purge(dry_run=True)["drafts"], 1)
        self.assertEqual(self.store.purge(30)["drafts"], 0)
        self.assertEqual(self.store.purge()["drafts"], 1)
        self.assertFalse(f.exists())


class SignInCommands(unittest.TestCase):
    def _run(self, *argv):
        import contextlib
        import io
        import sys
        import teams
        buf = io.StringIO()
        with mock.patch.object(sys, "argv", ["teams.py", *argv]), contextlib.redirect_stdout(buf):
            return teams.main(), buf.getvalue()

    def test_token_check_asks_for_graph_by_default(self):
        import authstore
        with mock.patch.object(authstore, "TOKEN_PATH", Path(tempfile.mkdtemp()) / "none.json"):
            code, out = self._run("token-check")
        self.assertEqual(code, 1)
        self.assertEqual(json.loads(out)["invalid"], ["graph"])

    def test_logout_needs_yes_and_says_it_is_shared(self):
        import authstore
        import session
        home = Path(tempfile.mkdtemp())
        (home / "token.json").write_text("{}")
        with mock.patch.object(authstore, "HOME", home), mock.patch.object(authstore, "TOKEN_PATH", home / "token.json"), \
                mock.patch.object(authstore, "COOKIES", home / "c"), mock.patch.object(authstore, "PROFILE", home / "p"), \
                mock.patch.object(session, "keepalive_running", lambda: False):
            code, out = self._run("logout")
        self.assertEqual(code, 2)
        self.assertIn("signs out both", out)
        self.assertTrue((home / "token.json").exists())


if __name__ == "__main__":
    unittest.main()
