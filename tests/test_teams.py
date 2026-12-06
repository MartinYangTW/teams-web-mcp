import json
import os
import sys
import tempfile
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


if __name__ == "__main__":
    unittest.main()
