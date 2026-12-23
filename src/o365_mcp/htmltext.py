"""HTML -> readable plain text for mail bodies and Teams messages (stdlib only).

Keeps paragraphs, line breaks, list items, table rows (cells joined with `` | ``) and
link targets; drops scripts, styles, comments and Outlook conditional comments. Teams
specifics: ``<at>`` mentions keep their text, ``<emoji alt>`` becomes the alt text,
``<attachment id>`` becomes ``[attachment]``.
"""

from __future__ import annotations

import re
from html.parser import HTMLParser

_BLOCK = {
    "address",
    "article",
    "blockquote",
    "div",
    "dl",
    "dt",
    "dd",
    "footer",
    "form",
    "h1",
    "h2",
    "h3",
    "h4",
    "h5",
    "h6",
    "header",
    "hr",
    "main",
    "ol",
    "p",
    "pre",
    "section",
    "table",
    "ul",
}
_SKIP = {"script", "style", "head", "title", "noscript", "template", "xml"}
_HEADINGS = {"h1": "# ", "h2": "## ", "h3": "### "}


class _Parser(HTMLParser):
    def __init__(self) -> None:
        super().__init__(convert_charrefs=True)
        self.out: list[str] = []
        self.skip = 0
        self.pre = 0
        self.href: list[str | None] = []
        self.link_text: list[int] = []
        self.cells_in_row = 0

    # --- helpers -------------------------------------------------------------

    def nl(self, n: int = 1) -> None:
        self.out.append("\n" * n)

    def text(self, s: str) -> None:
        if not self.skip:
            self.out.append(s)

    # --- parser callbacks ----------------------------------------------------

    def handle_starttag(self, tag: str, attrs: list[tuple[str, str | None]]) -> None:
        a = dict(attrs)
        if tag in _SKIP:
            self.skip += 1
            return
        if self.skip:
            return
        if tag == "br":
            self.nl()
        elif tag == "li":
            self.nl()
            self.out.append("- ")
        elif tag == "tr":
            self.nl()
            self.cells_in_row = 0
        elif tag in ("td", "th"):
            if self.cells_in_row:
                self.out.append(" | ")
            self.cells_in_row += 1
        elif tag in _HEADINGS:
            self.nl(2)
            self.out.append(_HEADINGS[tag])
        elif tag in _BLOCK:
            self.nl(2 if tag in ("p", "table", "blockquote", "hr") else 1)
            if tag == "pre":
                self.pre += 1
        elif tag == "a":
            self.href.append(a.get("href"))
            self.link_text.append(len(self.out))
        elif tag == "img" or tag == "emoji":
            alt = a.get("alt")
            if alt:
                self.out.append(alt if tag == "emoji" else f"[{alt}]")
        elif tag == "attachment":
            self.out.append("[attachment]")

    def handle_startendtag(self, tag: str, attrs: list[tuple[str, str | None]]) -> None:
        self.handle_starttag(tag, attrs)
        if tag in _SKIP:
            self.skip -= 1

    def handle_endtag(self, tag: str) -> None:
        if tag in _SKIP:
            self.skip = max(0, self.skip - 1)
            return
        if self.skip:
            return
        if tag == "a" and self.href:
            href = self.href.pop()
            start = self.link_text.pop()
            shown = "".join(self.out[start:]).strip()
            if href and href.startswith(("http://", "https://", "mailto:")):
                target = href.removeprefix("mailto:")
                if target not in shown:
                    self.out.append(f" ({href})" if shown else href)
        elif tag in _BLOCK or tag in _HEADINGS:
            if tag == "pre":
                self.pre = max(0, self.pre - 1)
            self.nl(2 if tag in ("p", "table", "blockquote") or tag in _HEADINGS else 1)

    def handle_data(self, data: str) -> None:
        if self.skip:
            return
        if self.pre:
            self.out.append(data)
        else:
            self.out.append(re.sub(r"\s+", " ", data))


def html_to_text(html: str | None) -> str:
    """Convert an HTML fragment or document to plain text."""
    if not html:
        return ""
    parser = _Parser()
    parser.feed(html)
    parser.close()
    raw = "".join(parser.out).replace("\xa0", " ").replace("\u200b", "")
    lines = [line.strip() for line in raw.split("\n")]
    text = "\n".join(lines)
    text = re.sub(r"[ \t]+", " ", text)
    text = re.sub(r"\n{3,}", "\n\n", text)
    return text.strip()


def body_text(body: dict | None) -> str:
    """Graph ``itemBody`` (``{contentType, content}``) -> plain text."""
    if not body:
        return ""
    content = body.get("content") or ""
    if str(body.get("contentType", "")).lower() == "html":
        return html_to_text(content)
    return content.strip()
