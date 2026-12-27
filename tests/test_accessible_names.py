"""Every static button and field in the page files has a name a screen reader can say."""

from html.parser import HTMLParser

import pytest

from _frontend_source import WEB

FIELDS = {"input", "select", "textarea"}
VOID = {"input", "img", "br", "hr", "meta", "link", "source"}

# Buttons whose text a script fills in before they show.
SCRIPT_FILLED = {"confirmNo", "confirmYes", "rail-recents-more"}


class _Controls(HTMLParser):
    """Collects controls with their text, and the ids that labels point at."""

    def __init__(self):
        super().__init__()
        self.stack = []
        self.controls = []
        self.label_for = set()

    def handle_starttag(self, tag, attrs):
        node = {"tag": tag, "attrs": dict(attrs), "text": "", "line": self.getpos()[0]}
        if tag == "label" and node["attrs"].get("for"):
            self.label_for.add(node["attrs"]["for"])
        if tag == "button" or (
            tag in FIELDS and node["attrs"].get("type") not in ("hidden", "file")
        ):
            # A label names only the first field inside it.
            label = next((n for n in self.stack if n["tag"] == "label"), None)
            node["labelled"] = label is not None and not label.get("used")
            if label is not None:
                label["used"] = True
            self.controls.append(node)
        if tag not in VOID:
            self.stack.append(node)

    def handle_endtag(self, tag):
        while tag not in VOID and self.stack and self.stack.pop()["tag"] != tag:
            pass

    def handle_data(self, data):
        for node in self.stack:
            node["text"] += data


def _unnamed(html: str) -> list[str]:
    page = _Controls()
    page.feed(html)
    out = []
    for node in page.controls:
        attrs = node["attrs"]
        ident = attrs.get("id") or attrs.get("data-role") or attrs.get("class")
        named = (
            attrs.get("aria-label")
            or attrs.get("aria-labelledby")
            or attrs.get("title")
            or attrs.get("id") in page.label_for
            or node["labelled"]
            or (node["tag"] == "button" and node["text"].strip())
        )
        if not named and ident not in SCRIPT_FILLED:
            out.append(f"line {node['line']}: {node['tag']} {ident}")
    return out


@pytest.mark.parametrize("path", sorted(WEB.glob("*.html")), ids=lambda p: p.name)
def test_static_controls_are_named(path):
    assert not _unnamed(path.read_text(encoding="utf-8"))


def test_a_placeholder_is_not_a_name():
    assert _unnamed('<input id="q" placeholder="Search">')
    assert _unnamed("<button><span></span></button>")
    assert not _unnamed('<label>Name <input id="q"></label>')
