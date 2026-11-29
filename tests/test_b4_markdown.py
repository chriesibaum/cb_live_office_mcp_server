"""B4: the Markdown subset, parsed into blocks and rendered back through the fake's `read`."""

from __future__ import annotations

import random

import pytest

from cb_live_office_mcp_server.fake import FakeBackend
from cb_live_office_mcp_server.markdown import (
    Block,
    parse_content,
    parse_inline,
    render_content,
    render_inline,
)
from cb_live_office_mcp_server.model import (
    ListInfo,
    Para,
    Run,
    normalize_runs,
    paragraph_hash,
)
from cb_live_office_mcp_server.registry import DocumentRegistry
from cb_live_office_mcp_server.tools import ToolSet

B, I, BI = (True, False), (False, True), (True, True)


def runs(*parts: str | tuple[str, tuple[bool, bool]]) -> tuple[Run, ...]:
    return tuple(Run(p) if isinstance(p, str) else Run(p[0], *p[1]) for p in parts)


MIXED = """\
# Release notes
Plain paragraph with **bold**, *italic* and ***both***.
## Install *quickly*
- first bullet
- second with **bold *nested* text**
    - nested bullet
        1. deep number
        2. deep number two
    - back to level 2
- third
1. step one
2. step **two**
###### Six
Text with snake\\*case, a lone * star, C:\\Users and a\\vbreak.
\\# not a heading, - mid-line is plain
1\\. not a number"""


# --- blocks ---------------------------------------------------------------------------


def test_blocks_of_mixed_content():
    blocks = parse_content(MIXED)
    assert [(b.level, b.list and (b.list.kind, b.list.level), b.text) for b in blocks] == [
        (1, None, "Release notes"),
        (0, None, "Plain paragraph with bold, italic and both."),
        (2, None, "Install quickly"),
        (0, ("bullet", 1), "first bullet"),
        (0, ("bullet", 1), "second with bold nested text"),
        (0, ("bullet", 2), "nested bullet"),
        (0, ("number", 3), "deep number"),
        (0, ("number", 3), "deep number two"),
        (0, ("bullet", 2), "back to level 2"),
        (0, ("bullet", 1), "third"),
        (0, ("number", 1), "step one"),
        (0, ("number", 1), "step two"),
        (6, None, "Six"),
        (0, None, "Text with snake*case, a lone * star, C:\\Users and a\vbreak."),
        (0, None, "# not a heading, - mid-line is plain"),
        (0, None, "1. not a number"),
    ]
    assert blocks[1].runs == runs("Plain paragraph with ", ("bold", B), ", ", ("italic", I), " and ", ("both", BI), ".")
    assert blocks[4].runs == runs("second with ", ("bold ", B), ("nested", BI), (" text", B))
    assert blocks[2].runs == runs("Install ", ("quickly", I))


@pytest.mark.parametrize(
    "line, expected",
    [
        ("* star bullet", ("bullet", "star bullet")),
        ("+ plus bullet", ("bullet", "plus bullet")),
        ("3) paren number", ("number", "paren number")),
        ("-no space", (None, "-no space")),
        ("####### seven", (None, "####### seven")),
        ("#hashtag", (None, "#hashtag")),
        ("*not a bullet*", (None, "not a bullet")),
    ],
)
def test_block_markers(line, expected):
    (block,) = parse_content(line)
    assert (block.list and block.list.kind, block.text) == expected


def test_blank_lines_are_skipped_and_crlf_is_accepted():
    blocks = parse_content("a\r\n\r\n  \nb\rc\n")
    assert [b.text for b in blocks] == ["a", "b", "c"]


def test_list_nesting_follows_indentation_not_a_fixed_width():
    blocks = parse_content("- a\n  - b\n     - c\n  - d\n\t- e\n- f\nx\n  - g")
    assert [b.list.level if b.list else 0 for b in blocks] == [1, 2, 3, 2, 3, 1, 0, 1]


def test_list_levels_stop_at_nine():
    content = "\n".join(" " * 2 * i + "- x" for i in range(12))
    assert [b.list.level for b in parse_content(content)] == [*range(1, 10), 9, 9, 9]


@pytest.mark.parametrize(
    "text, expected",
    [
        ("**a** *b*", runs(("a", B), " ", ("b", I))),
        ("**unclosed", runs("**unclosed")),
        ("a ** b ** c", runs("a ** b ** c")),  # runs next to spaces neither open nor close
        ("snake*case*word", runs("snake", ("case", I), "word")),
        ("**a*b***", runs(("a", B), ("b", BI))),
        ("**a*****b***", runs("**a*****b***")),  # runs of four or more are text
        ("*a **b* c**", runs(("a ", I), ("b", BI), (" c", B))),  # formats may overlap
        ("*a***b**", runs(("a", I), ("b", B))),
        ("***a*b**", runs(("a", BI), ("b", B))),
        ("\\*\\*not bold\\*\\*", runs("**not bold**")),
        ("\\d stays", runs("\\d stays")),  # only punctuation and n, r, v are escapes
        ("line\\nbreak", runs("line\nbreak")),
        ("", ()),
    ],
)
def test_inline(text, expected):
    assert parse_inline(text) == expected


# --- rendering ------------------------------------------------------------------------


def test_mixed_content_renders_back_unchanged():
    assert render_content(parse_content(MIXED)) == MIXED


def test_rendering_normalizes_markers_numbers_and_indentation():
    assert render_content(parse_content("* a\n  + b\n5) c\n7. d\n\n- e\n1. f")) == (
        "- a\n    - b\n1. c\n2. d\n- e\n1. f"
    )


def test_spaces_at_a_format_boundary_move_outside_the_markers():
    assert render_inline(runs(("bold ", B), "plain")) == "**bold** plain"
    assert render_inline(runs("plain", (" italic", I))) == "plain *italic*"
    assert render_inline(runs((" ", B))) == " "


def test_unformatted_text_is_only_escaped_where_it_would_read_as_markup():
    assert render_inline(runs("2 * 3 = 6, C:\\Users")) == "2 * 3 = 6, C:\\Users"
    assert render_inline(runs("a*b")) == "a\\*b"
    assert render_inline(runs("back\\*slash")) == "back\\\\\\*slash"
    assert render_inline(runs("ends with \\", ("bold", B))) == "ends with \\\\**bold**"
    assert render_inline(runs("slash\\\nbreak")) == "slash\\\\\\nbreak"


def test_random_runs_round_trip():
    rng = random.Random(4)
    alphabet = "ab *\\#-1.\n"
    flags = [(False, False), B, I, BI]
    for _ in range(5000):
        original = normalize_runs(
            Run("".join(rng.choice(alphabet) for _ in range(rng.randint(1, 4))), *rng.choice(flags))
            for _ in range(rng.randint(1, 8))
        ) or (Run(rng.choice(alphabet)),)
        text = "".join(r.text for r in original)
        back = parse_inline(render_inline(original))
        assert "".join(r.text for r in back) == text, original
        # Formats survive on every non-space character.
        want = [(c, r.bold, r.italic) for r in original for c in r.text]
        got = [(c, r.bold, r.italic) for r in back for c in r.text]
        assert [w for w in want if not w[0].isspace()] == [g for g in got if not g[0].isspace()], original


def test_random_block_starts_round_trip():
    rng = random.Random(7)
    for _ in range(2000):
        text = "".join(rng.choice(" \t#-+*1.)a") for _ in range(rng.randint(1, 6)))
        if not text.strip():
            continue
        block = Block((Run(text),))
        (back,) = parse_content(render_content([block]))
        assert (back.level, back.list, back.text) == (0, None, text), repr(text)


# --- through the fake backend ---------------------------------------------------------


@pytest.fixture
def fake():
    b = FakeBackend()
    b.add_document("d1", "Notes.docx", MIXED)
    return b


@pytest.fixture
def tools(fake):
    return ToolSet(DocumentRegistry([fake]))


def body(read: str) -> list[str]:
    """The read lines without header, index and hash."""
    return [line.split(" | ", 1)[1] for line in read.splitlines()[1:]]


async def test_fake_document_reads_back_as_the_content(tools):
    md = await tools.call("read", {})
    assert "\n".join(body(md)) == MIXED
    first = md.splitlines()[1:3]
    assert first == [
        f"0 {paragraph_hash('Release notes')} | # Release notes",
        (
            f"1 {paragraph_hash('Plain paragraph with bold, italic and both.')} | "
            "Plain paragraph with **bold**, *italic* and ***both***."
        ),
    ]


async def test_hashes_and_text_targets_ignore_markup(fake, tools):
    data = await tools.call("read", {"start": 4, "end": 5, "format": "json"})
    (p,) = data["paragraphs"]
    assert p.text == "second with bold nested text" and p.hash == paragraph_hash(p.text)
    out = await tools.call("replace_text", {"old": "bold nested", "new": "strong inner", "track": False})
    assert out["old_text"] == "bold nested"
    md = await tools.call("read", {"start": 4, "end": 5})
    # New text takes the format before it, as in the editors.
    assert body(md) == ["- second with **strong inner text**"]


async def test_json_read_carries_list_and_runs(tools):
    data = await tools.call("read", {"start": 3, "end": 7, "format": "json"})
    dicts = [p.to_dict() for p in data["paragraphs"]]
    assert dicts[0]["list"] == {"kind": "bullet", "level": 1} and "runs" not in dicts[0]
    assert dicts[1]["runs"][1] == {"text": "bold ", "bold": True, "italic": False}
    assert dicts[3]["list"] == {"kind": "number", "level": 3}


async def test_numbers_are_counted_within_the_read(tools):
    md = await tools.call("read", {"start": 7, "end": 8})
    assert body(md) == ["        1. deep number two"]  # a partial read starts counting at 1


def test_list_items_show_no_style_name_and_other_styles_still_do():
    from cb_live_office_mcp_server.markdown import render_paragraph

    item = Para.make(2, "x", "List Paragraph", list=ListInfo("bullet", 2))
    assert render_paragraph(item) == f"2 {paragraph_hash('x')} |     - x"
    quote = Para.make(3, "*q*", "Quote", runs=runs(("*q*", I)))
    assert render_paragraph(quote) == f"3 {paragraph_hash('*q*')} (Quote) | *\\*q\\**"


def test_para_rejects_runs_that_do_not_match_its_text():
    with pytest.raises(ValueError):
        Para.make(0, "abc", runs=runs(("ab", B)))
    assert Para.make(0, "ab", runs=runs("a", "b")).runs == ()  # all plain is stored as no runs
    with pytest.raises(ValueError):
        ListInfo("roman")
    with pytest.raises(ValueError):
        ListInfo("bullet", 10)


def test_fake_edits_keep_formats_like_the_editors():
    from cb_live_office_mcp_server.fake import _Para

    p = _Para("ab cd", "Normal", "p1", runs=runs(("ab", B), " cd"))
    p.splice(2, 2, "X")  # typing after bold text continues bold
    assert (p.text, p.runs) == ("abX cd", runs(("abX", B), " cd"))
    p.splice(0, 3, "zz")  # a replacement takes the first replaced character's format
    assert (p.text, p.runs) == ("zz cd", runs(("zz", B), " cd"))
    p.splice(0, 5, "plain")
    assert (p.text, p.runs) == ("plain", runs(("plain", B)))
