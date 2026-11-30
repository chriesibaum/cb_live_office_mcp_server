// Run: npm test (from addin/). L1 links: the OOXML reader, the plan, and set_link, replace_text
// and insert_paragraphs against a fake Word object model that keeps links per character.
import test from "node:test";
import assert from "node:assert/strict";
import { commands } from "../../src/cb_live_office_mcp_server/word_addin/commands.mjs";
import {
  charLinks, checkBlocks, checkLinkUrl, hyperlinkField, hyperlinkInstr, linkOoxml, planLink, rawRunsFromOoxml,
  runsFromOoxml, searchStarts,
} from "../../src/cb_live_office_mcp_server/word_addin/text.mjs";

const Office = { context: { document: { url: "" } } };
const MARKER = "[Calvin & Hobbes] edited";

function pkg(body, rels = "") {
  return `<pkg:package><pkg:part pkg:name="/word/_rels/document.xml.rels"><pkg:xmlData><Relationships>${rels}</Relationships></pkg:xmlData></pkg:part>`
    + `<pkg:part pkg:name="/word/document.xml"><pkg:xmlData><w:document><w:body><w:p>${body}</w:p></w:body></w:document></pkg:xmlData></pkg:part></pkg:package>`;
}
const REL = (id, target) =>
  `<Relationship Id="${id}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="${target}" TargetMode="External"/>`;
const r = (text, props = "") => `<w:r>${props ? `<w:rPr>${props}</w:rPr>` : ""}<w:t xml:space="preserve">${text}</w:t></w:r>`;

// --- reading links ---------------------------------------------------------------------------

test("runsFromOoxml: w:hyperlink through the package's relationships, anchors, formats", () => {
  const xml = pkg(
    `${r("Read ")}<w:hyperlink r:id="rId5" w:history="1">${r("the ")}${r("docs", "<w:b/>")}</w:hyperlink>${r(" and ")}`
      + `<w:hyperlink w:anchor="top">${r("top")}</w:hyperlink><w:hyperlink r:id="rId6" w:anchor="s">${r("x")}</w:hyperlink>`,
    REL("rId5", "https://example.com/a?b=1&amp;c=2") + REL("rId6", "https://e.org/"),
  );
  assert.deepEqual(runsFromOoxml(xml), [
    { text: "Read ", bold: false, italic: false },
    { text: "the ", bold: false, italic: false, link: "https://example.com/a?b=1&c=2" },
    { text: "docs", bold: true, italic: false, link: "https://example.com/a?b=1&c=2" },
    { text: " and ", bold: false, italic: false },
    { text: "top", bold: false, italic: false, link: "#top" },
    { text: "x", bold: false, italic: false, link: "https://e.org/#s" },
  ]);
});

test("runsFromOoxml: HYPERLINK fields, simple and complex; the field code is not text", () => {
  const simple = pkg(`<w:fldSimple w:instr=" HYPERLINK &quot;https://a.org/&quot; ">${r("A")}</w:fldSimple>${r(".")}`);
  assert.deepEqual(runsFromOoxml(simple), [
    { text: "A", bold: false, italic: false, link: "https://a.org/" }, { text: ".", bold: false, italic: false },
  ]);
  const complex = pkg(
    `${r("See ")}<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> HYPERLINK \\l "intro" </w:instrText></w:r>`
      + `<w:r><w:fldChar w:fldCharType="separate"/></w:r>${r("intro", "<w:i/>")}<w:r><w:fldChar w:fldCharType="end"/></w:r>${r(" now")}`,
  );
  assert.deepEqual(runsFromOoxml(complex), [
    { text: "See ", bold: false, italic: false },
    { text: "intro", bold: false, italic: true, link: "#intro" },
    { text: " now", bold: false, italic: false },
  ]);
  assert.equal(hyperlinkField(' HYPERLINK "mailto:a@b.c" \\o "tip"'), "mailto:a@b.c");
  assert.equal(hyperlinkField(" PAGE "), null);
});

test("runsFromOoxml: text inside a deleted field is not linked (a tracked removal, live Word 16.115)", () => {
  const del = (inner) => `<w:del w:id="1" w:author="A">${inner}</w:del>`;
  const xml = pkg(
    `${del('<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:delInstrText> HYPERLINK "mailto:a@b" </w:delInstrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>')}`
      + `${del('<w:r><w:delText>mail us</w:delText></w:r>')}<w:ins w:id="2" w:author="A">${r("mail us")}</w:ins>`
      + `${del('<w:r><w:fldChar w:fldCharType="end"/></w:r>')}${r(".")}`,
  );
  assert.deepEqual(runsFromOoxml(xml), [{ text: "mail us", bold: false, italic: false }, { text: ".", bold: false, italic: false }]);
});

test("planLink = model.plan_link", () => {
  const L = [null, null, "u", "u", "u", null, "v", null];
  assert.deepEqual(planLink(L, 0, 2, "w", null), []);
  assert.deepEqual(planLink(L, 2, 5, "w", null), ["u"]);
  assert.deepEqual(planLink(L, 0, 8, null, null), ["u", "v"]);
  assert.deepEqual(planLink(L, 3, 5, "w", null), { status: "partial" });
  assert.deepEqual(planLink(L, 1, 4, null, null), { status: "partial" });
  assert.deepEqual(planLink(L, 0, 2, null, null), { status: "no_link" });
  assert.deepEqual(planLink(L, 2, 5, "w", "u"), ["u"]);
  assert.deepEqual(planLink(L, 2, 5, "w", "x"), { status: "changed", current: ["u"] });
  assert.deepEqual(planLink(L, 3, 5, "w", "u"), { status: "changed", current: ["u"] });
  assert.deepEqual(planLink(L, 2, 7, null, "u"), { status: "changed", current: ["u", "v"] });
  assert.deepEqual(charLinks([{ text: "ab", link: "u" }, { text: "c" }]), ["u", "u", null]);
});

test("link URLs: only http(s), mailto and #bookmark, in blocks too", () => {
  for (const ok of ["http://a", "HTTPS://a", "mailto:x@y", "#top"]) assert.equal(checkLinkUrl(ok), ok);
  for (const bad of ["javascript:alert(1)", "file:///a", "#", "http://a b", "", 3]) assert.throws(() => checkLinkUrl(bad));
  const [b] = checkBlocks([{ text: "ab", runs: [{ text: "a", link: "http://x" }, { text: "b" }] }]);
  assert.deepEqual(b.runs, [{ text: "a", bold: false, italic: false, link: "http://x" }, { text: "b", bold: false, italic: false }]);
  assert.throws(() => checkBlocks([{ text: "a", runs: [{ text: "a", link: "javascript:x" }] }]));
});

// --- a fake Word that keeps links ----------------------------------------------------------------

/** Paragraphs as [[text, link|null], ...] pieces. Range.hyperlink = url sets every character's link
 * ("" removes); insertText("Replace") gives new text no link, as a whole-link replace does in Word. */
function fakeWord(specs, { mode = "TrackAll" } = {}) {
  const state = { syncs: 0, writes: [], comments: [], ooxml: [] };
  const write = (op) => state.writes.push({ op, sync: state.syncs });
  const paragraphs = specs.map((pieces, i) => ({
    chars: pieces.flatMap(([t, link]) => [...t].map((ch) => ({ ch, link }))),
    get text() { return this.chars.map((c) => c.ch).join(""); },
    style: "Normal", styleBuiltIn: "Normal", uniqueLocalId: `P${i}`, load() {},
  }));
  function range(para, start, end) {
    return {
      get text() { return para.text.slice(start, end); },
      load() {},
      getRange() { return range(para, start, end); },
      getHyperlinkRanges() { return { items: para.chars.some((c) => c.link) ? [{}] : [], load() {} }; },
      set hyperlink(url) {
        write(`hyperlink=${url}`);
        for (let k = start; k < end; k++) para.chars[k].link = url || null;
      },
      insertOoxml(xml, where) {
        assert.equal(where, "Replace");
        write("insertOoxml");
        const chars = runsFromOoxml(xml).flatMap((x) => [...x.text].map((ch) => ({ ch, link: x.link ?? null })));
        para.chars.splice(start, end - start, ...chars);
        state.ooxml.push(xml);
        return range(para, start, start + chars.length);
      },
      insertText(value, where) {
        assert.equal(where, "Replace");
        write("insertText");
        para.chars.splice(start, end - start, ...[...value].map((ch) => ({ ch, link: null })));
        return range(para, start, start + value.length);
      },
      insertComment(text) {
        write("insertComment");
        const c = { id: `C${state.comments.length + 1}`, text, anchor: para.text.slice(start, end), load() {} };
        state.comments.push(c);
        return c;
      },
    };
  }
  paragraphs.forEach((para) => {
    para.getRange = (where) => (where === "Start"
      ? { expandToOrNullObject: (to) => ({ text: para.text.slice(0, to.pos), isNullObject: false, load() {} }) }
      : range(para, 0, para.text.length));
    para.font = { bold: false, italic: false, load() {} };
    para.isListItem = false;
    para.getOoxml = () => {
      const ids = [...new Set(para.chars.map((c) => c.link).filter(Boolean))];
      let body = "";
      for (let k = 0; k < para.chars.length;) {
        const link = para.chars[k].link;
        let text = "";
        for (; k < para.chars.length && para.chars[k].link === link; k++) text += para.chars[k].ch;
        body += link ? `<w:hyperlink r:id="rId${ids.indexOf(link)}">${r(text)}</w:hyperlink>` : r(text);
      }
      const rels = ids.map((l, n) => REL(`rId${n}`, l)).join("");
      return { value: pkg(body, rels) };
    };
    para.search = (needle) => ({ items: searchStarts(para.text, needle).map((s) => range(para, s, s + needle.length)), load() {} });
  });
  const doc = {
    changeTrackingMode: mode,
    body: { paragraphs: { items: paragraphs, load() {} }, getTrackedChanges: () => ({ items: [], load() {} }) },
    load() {},
  };
  const links = (i) => runsFromOoxml(paragraphs[i].getOoxml().value).map((x) => (x.link ? [x.text, x.link] : [x.text]));
  return { state, paragraphs, links, run: async (fn) => fn({ document: doc, sync: async () => { state.syncs++; } }) };
}

const DOC = [[["Read ", null], ["the docs", "https://example.com/docs"], [" and plain words.", null]]];
const setLink = (Word, params) => commands.set_link({ Word, Office }, { marker: MARKER, ...params });

test("linkOoxml rewrites the target's runs inside or outside one HYPERLINK field", () => {
  const runs = rawRunsFromOoxml(pkg(`${r("A ")}${r("bold", "<w:b/><w:color w:val=\"FF0000\"/>")}${r(" b&lt;c")}`));
  const linked = linkOoxml(runs, 2, 10, "https://n.org/?a=\"1\"");
  assert.match(linked, /<w:fldSimple w:instr=" HYPERLINK &quot;https:\/\/n.org\/\?a=%221%22&quot; ">/);
  assert.match(linked, /<w:rPr><w:rStyle w:val="Hyperlink"\/><w:b\/><w:color w:val="FF0000"\/><\/w:rPr><w:t xml:space="preserve">bold<\/w:t>/);
  assert.deepEqual(runsFromOoxml(linked), [
    { text: "bold", bold: true, italic: false, link: "https://n.org/?a=%221%22" },
    { text: " b<c", bold: false, italic: false, link: "https://n.org/?a=%221%22" },
  ]);
  const plain = linkOoxml(rawRunsFromOoxml(linked), 0, 8, null);
  assert.doesNotMatch(plain, /fldSimple|Hyperlink/);
  assert.equal(hyperlinkInstr("#top"), ' HYPERLINK \\l "top" ');
  assert.deepEqual(runsFromOoxml(linkOoxml([{ text: "a\tb\vc", bold: false, italic: false, rPr: "" }], 0, 5, "#top")),
    [{ text: "a\tb\vc", bold: false, italic: false, link: "#top" }]);
});

test("set_link with tracking on: a new link rewrites the plain text; changing or removing is refused", async () => {
  const docs = "https://example.com/docs";
  const Word = fakeWord(DOC);
  const out = await setLink(Word, { target: { type: "text", text: "words" }, url: "https://n.org/" });
  assert.equal(out.status, "ok");
  assert.equal(out.tracked, true);
  assert.deepEqual(out.old_links, []);
  assert.deepEqual(out.runs.map((x) => x.link ?? null), [null, docs, null, "https://n.org/", null]);
  const last = Word.state.writes[0].sync;
  assert.deepEqual(Word.state.writes, [{ op: "insertOoxml", sync: last }, { op: "insertComment", sync: last }]);
  assert.deepEqual(Word.state.comments.map((c) => c.anchor), ["words"]);
  for (const params of [{ url: "#top" }, { url: null }]) {
    assert.equal((await setLink(Word, { target: { type: "text", text: "the docs" }, ...params })).status, "unsupported");
  }
  assert.equal(Word.state.writes.length, 2);
});

test("set_link with tracking off: Range.hyperlink adds, changes and removes", async () => {
  const docs = "https://example.com/docs";
  const Word = fakeWord(DOC, { mode: "Off" });
  const changed = await setLink(Word, { target: { type: "text", text: "the docs" }, url: "#top", expect_url: docs, track: false });
  assert.deepEqual([changed.old_links, changed.tracked], [[docs], false]);
  const removed = await setLink(Word, { target: { type: "text", text: "the docs" }, url: null, track: false });
  assert.deepEqual(removed.old_links, ["#top"]);
  await setLink(Word, { target: { type: "text", text: "words" }, url: "https://n.org/", track: false });
  assert.deepEqual(Word.links(0), [["Read the docs and plain "], ["words", "https://n.org/"], ["."]]);
  assert.deepEqual(Word.state.writes.map((w) => w.op),
    ["hyperlink=#top", "insertComment", "hyperlink=", "insertComment", "hyperlink=https://n.org/", "insertComment"]);
});

test("set_link refusals write nothing", async () => {
  const docs = "https://example.com/docs";
  const Word = fakeWord(DOC);
  for (const [params, answer] of [
    [{ target: { type: "text", text: "docs" }, url: "#a" }, { status: "partial" }],
    [{ target: { type: "text", text: "plain" }, url: null }, { status: "no_link" }],
    [{ target: { type: "text", text: "the docs" }, url: "#a", expect_url: "https://other/" }, { status: "changed", current: [docs] }],
    [{ target: { type: "text", text: "nothing" }, url: "#a" }, { status: "no_match", matches: [] }],
  ]) {
    assert.deepEqual(await setLink(Word, params), answer);
  }
  assert.deepEqual(await setLink(fakeWord(DOC, { mode: "Off" }), { target: { type: "text", text: "the docs" }, url: null }),
    { status: "tracking_off" });
  assert.deepEqual(Word.state.writes, []);
});

test("set_link refuses bad URLs and targets as BAD_REQUEST", async () => {
  for (const params of [{ target: { type: "text", text: "x" }, url: "javascript:x" }, { target: { type: "paragraph" }, url: "#a" },
    { target: { type: "text", text: "x" }, url: "#a", expect_url: "" }]) {
    await assert.rejects(setLink(fakeWord(DOC), params), (e) => e.code === "BAD_REQUEST");
  }
});

test("replace_text keeps a link: inside it, and over its whole text", async () => {
  const Word = fakeWord(DOC);
  await commands.replace_text({ Word, Office }, { text: "docs", new: "manual", marker: null });
  assert.deepEqual(Word.state.writes.map((w) => w.op), ["insertText"]); // inside: Word keeps the link itself
  const whole = fakeWord(DOC);
  await commands.replace_text({ Word: whole, Office }, { text: "the docs", new: "the manual", marker: MARKER });
  assert.deepEqual(whole.state.writes.map((w) => w.op), ["insertText", "hyperlink=https://example.com/docs", "insertComment"]);
  assert.equal(new Set(whole.state.writes.map((w) => w.sync)).size, 1, "one final sync");
  assert.deepEqual(whole.links(0), [["Read "], ["the manual", "https://example.com/docs"], [" and plain words."]]);
});
