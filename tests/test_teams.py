import sys, os
sys.path.insert(0, os.path.join(os.path.dirname(__file__), ".."))
import teamscore as tc


def test_markdown_image_and_link():
    src = '<p>hi <b>x</b> <a href="https://e.com/a">link</a></p><img src="https://graph.microsoft.com/v1.0/chats/c/messages/1/hostedContents/2/$value" alt="pic">'
    key = 'https://graph.microsoft.com/v1.0/chats/c/messages/1/hostedContents/2/$value'
    md = tc.to_markdown(src, {key: "attachments/1_2.png"})
    assert "**x**" in md and "[link](https://e.com/a)" in md and "![pic](attachments/1_2.png)" in md


def test_hosted_regex():
    m = tc.HOSTED_RE.match("https://graph.microsoft.com/v1.0/chats/19:abc@thread.v2/messages/1792/hostedContents/aWQ9/$value")
    assert m and m.group(1) == "1792"


def test_links():
    assert tc._links('<a href="https://x.y/z">t</a>') == [("https://x.y/z", "t")]
