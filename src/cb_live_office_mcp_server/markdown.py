"""The Markdown subset: content for inserts and the text `read` returns (spec §6, D13, D39).

Content (`parse_content`): one line per paragraph, blank lines skipped.
`#`-`######` + space -> heading 1-6; `-`, `*`, `+` or `1.`/`1)` + space ->
bullet or numbered list item, nested by indentation; `**bold**`,
`*italic*`, `***both***`; `\\` escapes ASCII punctuation, and `\\n`,
`\\r`, `\\v` are line breaks inside the paragraph.

Read (`render_read`): one line per paragraph, `<index> <hash> | <text>`,
the text in the same subset, so `render_block(parse_content(x))` gives `x`
back. Paragraphs at outline level 1-6 (`Para.level`, from the editor, so
localized and custom heading styles count) get `#`-`######`; list items get
their marker, indented four spaces per level, numbers counted within the
read; any other style except the editors' body defaults is named in
parentheses before the bar. Unformatted text is the visible text the hash
covers (D35), except that line breaks show as `\\n`, `\\r`, `\\v`, and a `*`
or `\\` that would read as markup is escaped. `format: "json"` returns the
raw text, list info and runs.
"""

from __future__ import annotations

import re
from collections.abc import Iterable
from dataclasses import dataclass

from .model import ListInfo, Para, Run, normalize_runs

# Body styles that carry no information worth a token: Word, Writer (programmatic names).
BODY_STYLES = frozenset(
    {"", "Normal", "Standard", "Default", "Default Paragraph Style", "Body Text", "Text body", "Text Body"}
)

_BREAKS = str.maketrans({"\n": "\\n", "\r": "\\r", "\v": "\\v"})
_UNBREAK = {"n": "\n", "r": "\r", "v": "\v"}
MARKDOWN_LEVELS = 6  # deeper outline levels show their style name instead
LIST_INDENT = 4  # spaces per list level in read output
MAX_LIST_LEVEL = 9
_PUNCT = frozenset("!\"#$%&'()*+,-./:;<=>?@[\\]^_`{|}~")

_HEADING = re.compile(r"(#{1,6})(?:[ \t]|$)")
_BULLET = re.compile(r"([-*+])(?:[ \t]|$)")
_NUMBER = re.compile(r"(\d{1,9})[.)](?:[ \t]|$)")


def one_line(text: str) -> str:
    """Line breaks inside a paragraph as \\n, \\r, \\v."""
    return text.translate(_BREAKS)


@dataclass(frozen=True, slots=True)
class Block:
    """One paragraph of parsed content: heading level 1-6 or list item, and its runs."""

    runs: tuple[Run, ...]
    level: int = 0
    list: ListInfo | None = None

    @property
    def text(self) -> str:
        return "".join(r.text for r in self.runs)


# --- content -> blocks --------------------------------------------------------------


def _indent(s: str) -> int:
    return len(s.expandtabs(4)) - len(s.expandtabs(4).lstrip(" "))


def _after_marker(line: str, end: int) -> str:
    """The text after a block marker that ends at `end`: one separating space or tab is dropped."""
    return line[end + 1 :] if end < len(line) else ""


def parse_content(content: str) -> tuple[Block, ...]:
    """Markdown subset -> blocks. Never fails: anything unrecognized is plain text."""
    blocks: list[Block] = []
    indents: list[int] = []  # list nesting: one indentation per open level
    for line in content.replace("\r\n", "\n").replace("\r", "\n").split("\n"):
        if not line.strip():
            continue
        body = line.lstrip(" \t")
        if m := _HEADING.match(body):
            indents.clear()
            blocks.append(Block(parse_inline(_after_marker(body, m.end(1))), level=len(m.group(1))))
            continue
        m = _BULLET.match(body)
        kind = "bullet"
        if m is None:
            m, kind = _NUMBER.match(body), "number"
        if m is None:
            indents.clear()
            blocks.append(Block(parse_inline(line)))  # leading spaces are kept: they are text
            continue
        width = _indent(line)
        while indents and indents[-1] > width:
            indents.pop()
        if not indents or indents[-1] < width:
            indents.append(width)
        level = min(len(indents), MAX_LIST_LEVEL)
        end = m.end(1) + (1 if kind == "number" else 0)
        blocks.append(Block(parse_inline(_after_marker(body, end)), list=ListInfo(kind, level)))
    return tuple(blocks)


_TOGGLES = {1: ("*",), 2: ("**",), 3: ("**", "*")}


def parse_inline(text: str) -> tuple[Run, ...]:
    """Inline subset -> runs.

    Each `*` run toggles formats: `*` italic, `**` bold, `***` both. Turning
    a format on needs a non-space character after the run, turning it off a
    non-space character before it; otherwise, for longer runs, and for a
    format never turned off, the `*` stay text. Normal Markdown emphasis
    reads as usual, and formats may overlap.
    """
    # Tokens: literal characters (str) and `*` runs (int: their length, negative = run id).
    tokens: list[str | int] = []
    runs_at: list[int] = []  # token index of each `*` run
    i = 0
    while i < len(text):
        c = text[i]
        if c == "\\" and i + 1 < len(text) and (text[i + 1] in _PUNCT or text[i + 1] in _UNBREAK):
            tokens.append(_UNBREAK.get(text[i + 1], text[i + 1]))
            i += 2
        elif c == "*":
            j = i
            while j < len(text) and text[j] == "*":
                j += 1
            runs_at.append(len(tokens))
            tokens.append(j - i)
            i = j
        else:
            tokens.append(c)
            i += 1

    def solid(pos: int) -> bool:
        return 0 <= pos < len(tokens) and isinstance(tokens[pos], str) and not tokens[pos].isspace()  # type: ignore[union-attr]

    toggles: dict[int, set[str]] = {}  # token index -> formats it switches
    open_at: dict[str, int | None] = {"**": None, "*": None}
    for pos in runs_at:
        kinds = _TOGGLES.get(tokens[pos])  # type: ignore[arg-type]
        if kinds is None:
            continue
        if all(solid(pos - 1) if open_at[k] is not None else solid(pos + 1) for k in kinds):
            toggles[pos] = set(kinds)
            for k in kinds:
                open_at[k] = None if open_at[k] is not None else pos
    for k, pos in open_at.items():
        if pos is not None:
            toggles[pos].discard(k)  # never turned off: text

    chars: list[tuple[str, bool, bool]] = []
    on: set[str] = set()
    for pos, tok in enumerate(tokens):
        if isinstance(tok, str):
            chars.append((tok, "**" in on, "*" in on))
            continue
        used = toggles.get(pos, set())
        on ^= used
        rest = tok - sum(len(k) for k in used)
        chars.extend(("*", "**" in on, "*" in on) for _ in range(rest))
    runs = normalize_runs(Run(ch, b, it) for ch, b, it in chars)
    plain = "".join(ch for ch, _, _ in chars)
    return runs or ((Run(plain),) if plain else ())


# --- paragraphs -> text -------------------------------------------------------------


def _pieces(runs: Iterable[Run]) -> list[tuple[str, str]]:
    """Runs -> pieces: ("lit", ch) is document text, ("mk", s) is markup.

    One `*` run per format change. A space gets the formats its nearest
    non-space neighbours share, so a run never has a space on the side
    whose format it switches on or off; formats on spaces may shrink.
    """
    chars = [(ch, r.bold, r.italic) for r in runs for ch in r.text]
    solid = [i for i, (ch, _, _) in enumerate(chars) if not ch.isspace()]
    pieces: list[tuple[str, str]] = []
    prev = (False, False)
    k = 0
    for i, (ch, b, it) in enumerate(chars):
        if ch.isspace():
            while k < len(solid) and solid[k] < i:
                k += 1
            left = chars[solid[k - 1]] if k > 0 else None
            right = chars[solid[k]] if k < len(solid) else None
            b, it = (left[1] and right[1], left[2] and right[2]) if left and right else (False, False)
        if n := 2 * (b != prev[0]) + (it != prev[1]):
            pieces.append(("mk", "*" * n))
        prev = (b, it)
        pieces.append(("mk", one_line(ch)) if ch in "\n\r\v" else ("lit", ch))
    if n := 2 * prev[0] + prev[1]:
        pieces.append(("mk", "*" * n))
    return pieces


def render_inline(runs: Iterable[Run]) -> str:
    """Runs -> inline subset; `parse_inline` reads it back to the same text and formats."""
    pieces = _pieces(runs)

    def space(pi: int) -> bool:
        return not 0 <= pi < len(pieces) or (pieces[pi][0] == "lit" and pieces[pi][1].isspace())

    out: list[str] = []
    for pi, (kind, s) in enumerate(pieces):
        if kind == "mk":
            out.append(s)
        elif s == "*":
            # A `*` between spaces can neither open nor close.
            out.append("*" if space(pi - 1) and space(pi + 1) else "\\*")
        elif s == "\\":
            nxt = pieces[pi + 1][1][0] if pi + 1 < len(pieces) else ""
            out.append("\\\\" if nxt in _PUNCT or nxt in _UNBREAK else "\\")
        else:
            out.append(s)
    return "".join(out)


def _escape_start(text: str) -> str:
    """Escape a paragraph start that would read as a heading or list marker."""
    body = text.lstrip(" \t")
    pad = text[: len(text) - len(body)]
    if _HEADING.match(body) or _BULLET.match(body):
        return f"{pad}\\{body}"
    if m := _NUMBER.match(body):
        return f"{pad}{m.group(1)}\\{body[len(m.group(1)) :]}"
    return text


def _runs(p: Para | Block) -> tuple[Run, ...]:
    return p.runs or ((Run(p.text),) if p.text else ())


def render_block(block: Block, number: int = 1) -> str:
    """One block or paragraph as content: the inverse of `parse_content` for one line."""
    inline = render_inline(_runs(block))
    if 1 <= block.level <= MARKDOWN_LEVELS:
        return f"{'#' * block.level} {inline}"
    if block.list is not None:
        marker = "-" if block.list.kind == "bullet" else f"{number}."
        return f"{' ' * LIST_INDENT * (block.list.level - 1)}{marker} {inline}"
    return _escape_start(inline)


class _Numbers:
    """Numbered list counters per level, counted within one read."""

    def __init__(self) -> None:
        self._at: dict[int, tuple[str, int]] = {}

    def next(self, p: Para | Block) -> int:
        lst = p.list
        if lst is None or 1 <= p.level <= MARKDOWN_LEVELS:
            self._at.clear()
            return 1
        for deeper in [lvl for lvl in self._at if lvl > lst.level]:
            del self._at[deeper]
        kind, n = self._at.get(lst.level, ("", 0))
        n = n + 1 if kind == lst.kind else 1
        self._at[lst.level] = (lst.kind, n)
        return n


def render_content(blocks: Iterable[Block]) -> str:
    numbers = _Numbers()
    return "\n".join(render_block(b, numbers.next(b)) for b in blocks)


def render_paragraph(p: Para, number: int = 1) -> str:
    text = render_block(p, number)  # type: ignore[arg-type]
    if p.list is None and not 1 <= p.level <= MARKDOWN_LEVELS and p.style not in BODY_STYLES:
        return f"{p.index} {p.hash} ({p.style}) | {text}"
    return f"{p.index} {p.hash} | {text}"


def render_read(
    document: str, paras: Iterable[Para], start: int, total: int, *, section: Para | None = None
) -> str:
    numbers = _Numbers()
    lines = [render_paragraph(p, numbers.next(p)) for p in paras]
    end = start + len(lines)
    if lines and section is not None:
        head = (
            f"document {document}: section {one_line(section.text)!r}, paragraphs {start}..{end - 1} "
            f"(the body has {total})"
        )
    elif lines:
        head = f"document {document}: paragraphs {start}..{end - 1} (the body has {total})"
    else:
        head = f"document {document}: no paragraphs in {start}.. (the body has {total})"
    return "\n".join([head, *lines])
