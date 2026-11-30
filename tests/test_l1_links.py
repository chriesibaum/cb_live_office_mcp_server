"""L1: links in read and insert_paragraphs, and set_link, through the tools and the fake editor.

Also the shared rules (model.plan_link, check_url), the wire format and the
Writer helper's copies of the rules. The live editors' halves are tested in
addin/test/links.test.mjs and live in test_writer_live.py / tests/manual/word_l1_live.py.
"""

from __future__ import annotations

import pytest

from cb_live_office_mcp_server.backend import para_from_wire, set_link_outcome, set_link_params
from cb_live_office_mcp_server.errors import ErrorCode, InvalidRequest, OfficeError
from cb_live_office_mcp_server.fake import FakeBackend
from cb_live_office_mcp_server.markdown import parse_content, parse_inline, render_inline, render_read
from cb_live_office_mcp_server.model import (
    AgentSettings,
    EditMarker,
    Para,
    Run,
    SelectionTarget,
    TextTarget,
    check_url,
    plan_link,
)
from cb_live_office_mcp_server.registry import DocumentRegistry
from cb_live_office_mcp_server.tools import ToolSet

from .test_writer import helper_mod  # noqa: F401  (fixture)

DOCS = "https://example.com/docs"
DOC = "# Links\nRead [the docs](https://example.com/docs) and [mail us](mailto:help@example.com).\nPlain words here."
MARK = "[Calvin & Hobbes] edited"


@pytest.fixture
def fake():
    b = FakeBackend()
    b.add_document("d", "Doc", DOC, track_changes=True)
    return b


@pytest.fixture
def tools(fake):
    return ToolSet(DocumentRegistry([fake]))


async def error(coro) -> OfficeError:
    with pytest.raises(OfficeError) as info:
        await coro
    return info.value


async def lines(tools) -> list[str]:
    return [line.split(" | ", 1)[1] for line in (await tools.call("read", {})).splitlines()[1:]]


# --- Markdown --------------------------------------------------------------------------------


@pytest.mark.parametrize(
    "text",
    [
        "see [the docs](https://x.org/a_(b)) now",
        "**[bold link](http://a.b)** and *it [x](mailto:a@b)*",
        "**a [b** c](http://q)",
        "[a](http://u)[b](http://v)",
        "[line\\nbreak](#top)",
        "lit \\[x](y) and [a \\] b](#bm)",
        "plain [ bracket ] and [x](y z) and [](u)",
        "[t](http://a/\\)\\()",
    ],
)
def test_inline_links_round_trip(text):
    assert render_inline(parse_inline(text)) == text


def test_links_parse_to_runs_formats_may_cross_their_ends():
    assert parse_inline("**a [b** c](http://q)") == (
        Run("a ", bold=True), Run("b", bold=True, link="http://q"), Run(" c", link="http://q"),
    )
    assert parse_inline("[x](http://h/a_(b))") == (Run("x", link="http://h/a_(b)"),)
    # Not links: empty text, a space in the URL, a nested "[", no "(".
    for text in ("[](http://u)", "[x](http://a b)", "[a [b](http://u)", "[x] (http://u)"):
        assert not any(r.link for r in parse_inline(text)) or text == "[a [b](http://u)"
    assert parse_inline("[a [b](http://u)") == (Run("[a "), Run("b", link="http://u"))


def test_document_text_that_looks_like_markup_is_escaped():
    assert render_inline((Run("[x](y)"),)) == "\\[x](y)"
    assert render_inline((Run("a "), Run("[b]", link="http://h"))) == "a [\\[b\\]](http://h)"
    assert render_inline((Run("x", link="http://h/a b"),)) == "[x](http://h/a%20b)"  # no spaces in markup
    assert render_inline((Run("[not a link]"),)) == "[not a link]"  # minimal escaping (D39)


def test_read_shows_links_and_hashes_ignore_them(fake):
    paras = fake.docs["d"].snapshot()
    assert paras[1].text == "Read the docs and mail us."
    assert render_read("d1", paras, 0, 3).splitlines()[2].endswith(
        "| Read [the docs](https://example.com/docs) and [mail us](mailto:help@example.com)."
    )
    assert Para.make(1, "Read the docs and mail us.").hash == paras[1].hash


def test_runs_with_links_on_the_wire():
    p = para_from_wire({"index": 0, "text": "ab", "runs": [{"text": "a", "link": "http://x"}, {"text": "b", "link": ""}]})
    assert p.runs == (Run("a", link="http://x"), Run("b"))
    assert Run("a", link="http://x").to_dict() == {"text": "a", "bold": False, "italic": False, "link": "http://x"}
    assert Run("a").to_dict() == {"text": "a", "bold": False, "italic": False}


# --- URLs and the plan -----------------------------------------------------------------------


@pytest.mark.parametrize("url", ["http://a.b", "HTTPS://a.b/c?d=e#f", "mailto:x@y.z", "#top"])
def test_allowed_urls(url):
    assert check_url(url) == url


@pytest.mark.parametrize(
    "url", ["", "#", "file:///etc/passwd", "javascript:alert(1)", "JavaScript:x", "ftp://a", "docs.html",
            "http:/a", "https://", "mailto:", "http://a b", "http://a\nb", 3, None],
)
def test_refused_urls(url):
    with pytest.raises(InvalidRequest):
        check_url(url)


L = [None, None, "u", "u", "u", None, "v", None]  # "..uuu.v."


@pytest.mark.parametrize(
    ("start", "end", "url", "expect", "answer"),
    [
        (0, 2, "w", None, []),  # plain text
        (2, 5, "w", None, ["u"]),  # exactly one link
        (0, 8, None, None, ["u", "v"]),  # several, whole
        (3, 5, "w", None, {"status": "partial"}),  # starts inside u
        (1, 4, None, None, {"status": "partial"}),  # ends inside u
        (0, 2, None, None, {"status": "no_link"}),
        (2, 5, "w", "u", ["u"]),
        (2, 5, "w", "x", {"status": "changed", "current": ["u"]}),
        (3, 5, "w", "u", {"status": "changed", "current": ["u"]}),  # part of u is not "one link"
        (2, 7, None, "u", {"status": "changed", "current": ["u", "v"]}),
    ],
)
def test_plan_link(helper_mod, start, end, url, expect, answer):  # noqa: F811
    assert plan_link(L, start, end, url, expect) == answer
    assert helper_mod.plan_link(L, start, end, url, expect) == answer  # the helper's copy


def test_helper_link_url_and_blocks(helper_mod):  # noqa: F811
    assert helper_mod.link_url(None) is None and helper_mod.link_url("#a") == "#a"
    for bad in ("javascript:x", "file:///a", "", 1):
        with pytest.raises(helper_mod.RpcError):
            helper_mod.link_url(bad)
    [b] = helper_mod.check_blocks([{"text": "ab", "runs": [{"text": "a", "link": "http://x"}, {"text": "b"}]}])
    assert b["runs"] == [("a", False, False, "http://x"), ("b", False, False, None)]


# --- set_link through the tools -----------------------------------------------------------------


async def test_add_a_link_to_plain_text(fake, tools):
    r = await tools.call("set_link", {"text": "words", "url": "https://n.org/"})
    assert r["old_text"] == "words" and r["old_links"] == [] and r["tracked"] is True
    assert r["paragraphs"][0]["runs"][1] == {"text": "words", "bold": False, "italic": False, "link": "https://n.org/"}
    assert (await lines(tools))[2] == "Plain [words](https://n.org/) here."
    assert fake.docs["d"].comments[-1].text == MARK and r["marker_comment_id"] == fake.docs["d"].comments[-1].id


async def test_change_and_remove_with_expect_url(fake, tools):
    r = await tools.call("set_link", {"text": "the docs", "url": "https://n.org/", "expect_url": DOCS})
    assert r["old_links"] == [DOCS]
    assert (await lines(tools))[1].startswith("Read [the docs](https://n.org/) and")
    r = await tools.call("set_link", {"text": "the docs", "url": None})
    assert r["old_links"] == ["https://n.org/"]
    assert (await lines(tools))[1] == "Read the docs and [mail us](mailto:help@example.com)."


async def test_remove_every_link_inside_the_target(tools):
    r = await tools.call("set_link", {"text": "Read the docs and mail us.", "url": None})
    assert r["old_links"] == [DOCS, "mailto:help@example.com"]
    assert (await lines(tools))[1] == "Read the docs and mail us."


async def test_one_link_over_several(tools):
    await tools.call("set_link", {"text": "the docs and mail us", "url": "#top"})
    assert (await lines(tools))[1] == "Read [the docs and mail us](#top)."


async def test_user_changed_link_gives_conflict_changed(fake, tools):
    fake.user_set_link("d", 1, 5, 13, "https://evil.example/")
    e = await error(tools.call("set_link", {"text": "the docs", "url": "https://n.org/", "expect_url": DOCS}))
    assert e.code is ErrorCode.CONFLICT_CHANGED and e.details == {"current": ["https://evil.example/"]}
    e = await error(tools.call("set_link", {"text": "Plain", "url": None, "expect_url": DOCS}))
    assert e.code is ErrorCode.CONFLICT_CHANGED and e.details == {"current": []}


async def test_refusals_write_nothing(fake, tools):
    before = fake.docs["d"].snapshot()
    for args, code in [
        ({"text": "docs", "url": "https://n.org/"}, ErrorCode.UNSUPPORTED),  # partly covered
        ({"text": "Read the", "url": None}, ErrorCode.UNSUPPORTED),
        ({"text": "Plain", "url": None}, ErrorCode.CONFLICT_NOT_FOUND),  # no link to remove
        ({"text": "nowhere", "url": "#a"}, ErrorCode.CONFLICT_NOT_FOUND),
        ({"text": "s", "url": "#a"}, ErrorCode.AMBIGUOUS),
    ]:
        e = await error(tools.call("set_link", args))
        assert e.code is code, args
    fake.user_set_tracking("d", False)
    e = await error(tools.call("set_link", {"text": "words", "url": "#a"}))
    assert e.code is ErrorCode.TRACKING_OFF
    assert fake.docs["d"].snapshot() == before and fake.docs["d"].comments == []
    r = await tools.call("set_link", {"text": "words", "url": "#a", "track": False})
    assert r["tracked"] is False


@pytest.mark.parametrize(
    "args",
    [
        {"text": "words", "url": "javascript:alert(1)"},
        {"text": "words", "url": "file:///etc/passwd"},
        {"text": "words"},  # url is required (null removes)
        {"url": "#a"},  # no target
        {"text": "words", "selection": True, "url": "#a"},
        {"text": "words", "url": "#a", "expect_url": ""},
        {"text": "words", "url": "#a", "selection": "yes"},
    ],
)
async def test_bad_requests(tools, args):
    with pytest.raises(InvalidRequest):
        await tools.call("set_link", args)


async def test_selection_target(fake, tools):
    fake.user_select("d", 2, 6, 11)
    r = await tools.call("set_link", {"selection": True, "url": "mailto:a@b.c"}, AgentSettings(mark_edits="none"))
    assert r["old_text"] == "words" and "marker_comment_id" not in r
    fake.user_select("d", 2, 3, 3)
    e = await error(tools.call("set_link", {"selection": True, "url": "#a"}))
    assert e.code is ErrorCode.CONFLICT_NOT_FOUND


async def test_replace_text_inside_a_link_keeps_it(tools):
    await tools.call("replace_text", {"old": "docs", "new": "manual"})
    await tools.call("replace_text", {"old": "mail us", "new": "write"})
    assert (await lines(tools))[1] == "Read [the manual](https://example.com/docs) and [write](mailto:help@example.com)."


# --- insert_paragraphs with links ----------------------------------------------------------------


async def test_insert_linked_text_and_read_it_back(tools):
    content = "New [linked **text**](https://x.org/a_(b)) and [top](#top)"
    r = await tools.call("insert_paragraphs", {"content": content, "text": "Plain"})
    assert r["paragraphs"][0]["text"] == "New linked text and top"
    assert (await lines(tools))[3] == content


@pytest.mark.parametrize("url", ["javascript:alert(1)", "file:///etc/passwd", "relative/page.html"])
async def test_insert_refuses_other_schemes(fake, tools, url):
    with pytest.raises(InvalidRequest):
        await tools.call("insert_paragraphs", {"content": f"x [y]({url})", "text": "Plain"})
    assert len(fake.docs["d"].paras) == 3


def test_parse_content_keeps_links_in_list_items():
    [b] = parse_content("- see [it](http://a)")
    assert b.list is not None and b.runs[1] == Run("it", link="http://a")


# --- wire -------------------------------------------------------------------------------------


def test_params_and_outcomes():
    t = TextTarget("x", occurrence=2)
    assert set_link_params(t, "#a", "http://b", True, EditMarker("L")) == {
        "target": {"type": "text", "text": "x", "occurrence": 2}, "url": "#a", "expect_url": "http://b",
        "track": True, "marker": "[L] edited", "label": "L",
    }
    ok = {"status": "ok", "paragraph": 0, "old_text": "x", "text": "x", "style": "", "level": 0, "id": None,
          "runs": [{"text": "x", "link": "#a"}], "tracked": True, "old_links": ["http://b"], "marker_id": "m"}
    r = set_link_outcome("d", t, None, True, ok)
    assert r.old_links == ("http://b",) and r.paragraphs[0].runs == (Run("x", link="#a"),)
    assert r.to_dict()["old_links"] == ["http://b"]
    for answer, code in [
        ({"status": "partial"}, ErrorCode.UNSUPPORTED),
        ({"status": "no_link"}, ErrorCode.CONFLICT_NOT_FOUND),
        ({"status": "changed", "current": ["u"]}, ErrorCode.CONFLICT_CHANGED),
        ({"status": "untracked", "reason": "r"}, ErrorCode.UNSUPPORTED),
        ({"status": "unsupported", "reason": "r"}, ErrorCode.UNSUPPORTED),
        ({"status": "tracking_off"}, ErrorCode.TRACKING_OFF),
        ({"status": "no_match", "matches": []}, ErrorCode.CONFLICT_NOT_FOUND),
        ({"status": "unmappable", "reason": "r"}, ErrorCode.UNSUPPORTED),
    ]:
        with pytest.raises(OfficeError) as info:
            set_link_outcome("d", t, "http://b", True, answer)
        assert info.value.code is code, answer
    with pytest.raises(OfficeError) as info:
        set_link_outcome("d", SelectionTarget(), None, True, {"status": "empty"})
    assert info.value.code is ErrorCode.CONFLICT_NOT_FOUND
