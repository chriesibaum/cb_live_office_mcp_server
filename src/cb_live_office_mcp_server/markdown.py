"""The Markdown-ish text `read` returns (spec §6).

One line per paragraph: `<index> <hash> | <text>`. Paragraphs in a
`Heading 1`–`Heading 6` style get `#`–`######`, like the content format
inserts them (D13); any other style except the editors' body defaults is
named in parentheses before the bar. The text after the bar (minus the
heading marks) is exactly the visible text the hash covers (D35), except
that line breaks inside a paragraph are shown as `\\n`, `\\r` and `\\v` so
each paragraph stays on one line; `format: "json"` returns the raw text.

B4 extends this to lists and inline emphasis.
"""

from __future__ import annotations

import re
from collections.abc import Iterable

from .model import Para

# Body styles that carry no information worth a token: Word, Writer (programmatic names).
BODY_STYLES = frozenset(
    {"", "Normal", "Standard", "Default", "Default Paragraph Style", "Body Text", "Text body", "Text Body"}
)

_HEADING = re.compile(r"^Heading ([1-6])$")
_BREAKS = str.maketrans({"\n": "\\n", "\r": "\\r", "\v": "\\v"})


def heading_level(style: str) -> int:
    """1-6 for a `Heading N` paragraph style, else 0."""
    m = _HEADING.match(style)
    return int(m.group(1)) if m else 0


def render_paragraph(p: Para) -> str:
    text = p.text.translate(_BREAKS)
    level = heading_level(p.style)
    if level:
        return f"{p.index} {p.hash} | {'#' * level} {text}"
    if p.style not in BODY_STYLES:
        return f"{p.index} {p.hash} ({p.style}) | {text}"
    return f"{p.index} {p.hash} | {text}"


def render_read(document: str, paras: Iterable[Para], start: int, total: int) -> str:
    lines = [render_paragraph(p) for p in paras]
    end = start + len(lines)
    if lines:
        head = f"document {document}: paragraphs {start}..{end - 1} (the body has {total})"
    else:
        head = f"document {document}: no paragraphs in {start}.. (the body has {total})"
    return "\n".join([head, *lines])
