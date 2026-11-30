// Run: npm test (from addin/). replace_text (A10) against a fake Word object model.
//
// The fake records the sync count at which every write is queued, so the
// tests can check that all writes go into the single final sync (S1, D33:
// Word groups undo per sync) and that a refused edit queues no write at all.
import test from "node:test";
import assert from "node:assert/strict";
import { commands, dispatch } from "../../src/cb_live_office_mcp_server/word_addin/commands.mjs";
import {
  deletionSpan, findText, normalizeSpans, searchStarts, selectMatch, toFullOffset, visibleText, wordSearchString,
} from "../../src/cb_live_office_mcp_server/word_addin/text.mjs";

const forbiddenSettings = new Proxy({}, {
  get(_, prop) { throw new Error(`document.settings.${String(prop)} touched`); },
  set(_, prop) { throw new Error(`document.settings.${String(prop)} written`); },
});
const Office = { context: { document: { url: "", settings: forbiddenSettings } } };

/** Undo Word's search escapes, as Word would read the search string. */
function unescape(search) {
  return search.replace(/\^(\^|l|t)/g, (_, c) => ({ "^": "^", l: "\v", t: "\t" })[c]);
}

/** Word as observed live (16.115): Paragraph.text and search include tracked deletions.
 * A paragraph is `text` or `[text, [[start, end], ...]]` with deleted spans in text coordinates. */
function fakeWord(texts, { mode = "TrackAll", searchSees = null, misreport = false } = {}) {
  const state = { syncs: 0, writes: [], comments: [], revisions: [], searches: [], modeWrites: 0 };
  const write = (op) => state.writes.push({ op, sync: state.syncs });
  const paragraphs = texts.map((item, i) => {
    const [text, hidden] = typeof item === "string" ? [item, []] : item;
    return { text, hidden: hidden.map((s) => [...s]), style: "Normal", styleBuiltIn: "Normal", uniqueLocalId: `P${i}`, load() {} };
  });

  function range(para, start, end) {
    return {
      get text() { return para.text.slice(start, end); },
      load() {},
      paragraphs: { items: [para], load() {} },
      getRange(where) { return { pos: where === "Start" ? start : end }; },
      getHyperlinkRanges() { return { items: [], load() {} }; },
      intersectWithOrNullObject() { return { ...range(para, start, end), isNullObject: false }; },
      insertText(value, where) {
        assert.equal(where, "Replace");
        write("insertText");
        const old = para.text.slice(start, end);
        const shift = (by, from) => para.hidden.forEach((s) => { if (s[0] >= from) { s[0] += by; s[1] += by; } });
        if (doc.changeTrackingMode !== "Off" && old) {
          // Tracked: the old text stays as a deletion, the new text follows it.
          para.text = para.text.slice(0, end) + value + para.text.slice(end);
          shift(value.length, end);
          para.hidden.push([start, end]);
          state.revisions.push({ deleted: old, added: value });
          return range(para, end, end + value.length);
        }
        para.text = para.text.slice(0, start) + value + para.text.slice(end);
        shift(value.length - old.length, end);
        if (doc.changeTrackingMode !== "Off") state.revisions.push({ deleted: old, added: value });
        return range(para, start, start + value.length);
      },
      insertComment(text) {
        write("insertComment");
        const comment = { id: `C${state.comments.length + 1}`, text, anchor: para.text.slice(start, end), load() {} };
        state.comments.push(comment);
        return comment;
      },
    };
  }

  paragraphs.forEach((para, i) => {
    para.getRange = (where) => (where === "Start"
      ? { expandToOrNullObject: (to) => ({ text: para.text.slice(0, to.pos + (misreport ? 1 : 0)), isNullObject: false, load() {} }) }
      : range(para, 0, para.text.length));
    para.search = (search, options) => {
      assert.deepEqual(options, { matchCase: true, matchWildcards: false });
      state.searches.push(search);
      const seen = searchSees ? searchSees(i, para.text) : para.text;
      const needle = unescape(search);
      const items = searchStarts(seen, needle).map((s) => range(para, s, s + needle.length));
      return { items, load() {} };
    };
  });

  const doc = {
    _mode: mode,
    get changeTrackingMode() { return this._mode; },
    set changeTrackingMode(v) { state.modeWrites++; this._mode = v; },
    body: {
      paragraphs: { items: paragraphs, load() {} },
      getTrackedChanges() {
        const items = paragraphs.flatMap((para) => para.hidden.map(([a, b]) => ({
          type: "Deleted", text: para.text.slice(a, b), getRange: () => range(para, a, b),
        })));
        return { items, load() {} };
      },
    },
    load() {},
  };
  return {
    state,
    paragraphs,
    run: async (fn) => fn({ document: doc, sync: async () => { state.syncs++; } }),
  };
}

/** What the user sees in paragraph i of the fake. */
function shown(Word, i) {
  const p = Word.paragraphs[i];
  return visibleText(p.text, normalizeSpans(p.hidden));
}

const MARKER = "[Calvin & Hobbes] edited";

async function replace(Word, params) {
  return commands.replace_text({ Word, Office }, { marker: MARKER, ...params });
}

// --- the pane's copy of the matching rules ----------------------------------------

test("findText matches like addressing.find_text: exact, per paragraph, overlaps count", () => {
  assert.deepEqual(findText(["aaa b", "b aa"], "aa", null), [[0, 0, 2], [0, 1, 3], [1, 2, 4]]);
  assert.deepEqual(findText(["aaa b", "b aa"], "aa", 1), [[1, 2, 4]]);
  assert.deepEqual(findText(["Cat"], "cat", null), []);
  assert.deepEqual(findText(["a", "b"], "a\nb", null), []);
  assert.deepEqual(findText(["x"], "", null), []);
});

test("selectMatch: the single match, or the 1-based occurrence, else null", () => {
  const m = [[0, 0, 1], [1, 0, 1]];
  assert.equal(selectMatch(m, null), null);
  assert.deepEqual(selectMatch(m, 2), [1, 0, 1]);
  assert.equal(selectMatch(m, 3), null);
  assert.deepEqual(selectMatch([[0, 0, 1]], null), [0, 0, 1]);
  assert.equal(selectMatch([], null), null);
});

test("Word search strings escape ^, line breaks and tabs", () => {
  assert.equal(wordSearchString("a^b\vc\td"), "a^^b^lc^td");
  assert.deepEqual(searchStarts("aaaa", "aa"), [0, 2]);
});

// --- replace_text --------------------------------------------------------------------

test("tracked replace: edit and marker go into one final sync, nothing before it", async () => {
  const Word = fakeWord(["The cat sat.", "A dog."]);
  const result = await replace(Word, { text: "cat", new: "tiger" });
  assert.deepEqual(result, {
    status: "ok", paragraph: 0, old_text: "cat", text: "The tiger sat.", style: "Normal", level: 0,
    id: "P0", tracked: true, marker_id: "C1",
  });
  // read: paragraphs, tracked changes (none), search, hyperlinks (none); the write sync; the
  // read-back finds the new deletion: paragraphs, tracked changes, their paragraphs, their positions
  assert.equal(Word.state.syncs, 9);
  assert.deepEqual(Word.state.writes, [{ op: "insertText", sync: 4 }, { op: "insertComment", sync: 4 }]);
  assert.deepEqual(Word.state.comments.map((c) => [c.text, c.anchor]), [[MARKER, "tiger"]]);
  assert.deepEqual(Word.state.revisions, [{ deleted: "cat", added: "tiger" }]);
  assert.equal(Word.state.modeWrites, 0);
});

test("custom label and marking disabled", async () => {
  const custom = fakeWord(["The cat sat."]);
  await replace(custom, { text: "cat", new: "lion", marker: "[Hobbes] edited" });
  assert.deepEqual(custom.state.comments.map((c) => c.text), ["[Hobbes] edited"]);
  const none = fakeWord(["The cat sat."]);
  const result = await replace(none, { text: "cat", new: "lion", marker: null });
  assert.equal(result.marker_id, null);
  assert.deepEqual(none.state.writes.map((w) => w.op), ["insertText"]);
  assert.deepEqual(none.state.comments, []);
});

test("default track=true on an untracked document writes nothing and never toggles", async () => {
  const Word = fakeWord(["The cat sat."], { mode: "Off" });
  assert.deepEqual(await replace(Word, { text: "cat", new: "tiger" }), { status: "tracking_off" });
  assert.deepEqual(Word.state.writes, []);
  assert.equal(Word.paragraphs[0].text, "The cat sat.");
  const allowed = await replace(Word, { text: "cat", new: "tiger", track: false });
  assert.equal(allowed.tracked, false);
  assert.deepEqual(Word.state.revisions, []);
  assert.equal(Word.state.modeWrites, 0);
});

test("no single match: return every match and write nothing", async () => {
  const Word = fakeWord(["one cat", "two cat", "dog"]);
  assert.deepEqual(await replace(Word, { text: "cat", new: "x" }),
    { status: "no_match", matches: [[0, 4, 7], [1, 4, 7]] });
  assert.deepEqual(await replace(Word, { text: "bird", new: "x" }), { status: "no_match", matches: [] });
  assert.deepEqual(await replace(Word, { text: "cat", new: "x", occurrence: 3 }),
    { status: "no_match", matches: [[0, 4, 7], [1, 4, 7]] });
  assert.deepEqual(Word.state.writes, []);
  assert.equal(Word.state.syncs, 6, "paragraphs and tracked changes each time, no search");
});

test("occurrence and within_paragraph pick the match in document order", async () => {
  const Word = fakeWord(["cat cat", "cat"]);
  assert.equal((await replace(Word, { text: "cat", new: "A", occurrence: 2 })).text, "cat A");
  assert.equal((await replace(Word, { text: "cat", new: "B", within_paragraph: 1 })).text, "B");
  assert.deepEqual([shown(Word, 0), shown(Word, 1)], ["cat A", "B"]);
});

test("refuse when Word's search sees different text, or the match overlaps another", async () => {
  const hidden = fakeWord(["The cat sat."], { searchSees: () => "The c-at sat." });
  const r1 = await replace(hidden, { text: "cat", new: "x" });
  assert.equal(r1.status, "unmappable");
  const overlap = fakeWord(["aaa"]);
  const r2 = await replace(overlap, { text: "aa", new: "x", occurrence: 2 });
  assert.equal(r2.status, "unmappable");
  assert.match(r2.reason, /overlaps/);
  const unique = "a" + "x".repeat(255);
  const long = fakeWord([`${unique} end`]);
  const r3 = await replace(long, { text: unique, new: "y" });
  assert.equal(r3.status, "unmappable");
  assert.match(r3.reason, /255/);
  for (const w of [hidden, overlap, long]) assert.deepEqual(w.state.writes, []);
});

test("search string is escaped for Word", async () => {
  const Word = fakeWord(["a^b\tc"]);
  const result = await replace(Word, { text: "^b\t", new: "-" });
  assert.equal(result.text, "a-c");
  assert.deepEqual(Word.state.searches, ["^^b^t"]);
});

test("an empty replacement comments the removed text, still in one sync", async () => {
  const Word = fakeWord(["The cat sat."]);
  const result = await replace(Word, { text: "cat ", new: "" });
  assert.equal(result.text, "The sat.");
  assert.deepEqual(Word.state.writes, [{ op: "insertComment", sync: 3 }, { op: "insertText", sync: 3 }]);
  assert.deepEqual(Word.state.comments.map((c) => c.anchor), ["cat "]);
});

test("bad parameters are BAD_REQUEST and write nothing", async () => {
  const Word = fakeWord(["The cat sat."]);
  const env = { Word, Office };
  for (const params of [{ new: "x" }, { text: "", new: "x" }, { text: "cat" }, { text: "cat", new: 1 },
    { text: "cat", new: "x", occurrence: -1 }, { text: "cat", new: "x", marker: "" }]) {
    const reply = await dispatch(env, "replace_text", params);
    assert.equal(reply.error.code, "BAD_REQUEST", JSON.stringify(params));
  }
  assert.deepEqual(Word.state.writes, []);
});


// --- tracked deletions (D35; live Word puts them into Paragraph.text) -----------------

test("visible-text helpers", () => {
  assert.deepEqual(deletionSpan("The quick brown", 4, "quick "), [4, 10]);
  assert.equal(deletionSpan("The brown", 4, "quick "), null, "Paragraph.text without the deletion: remove nothing");
  assert.deepEqual(normalizeSpans([[8, 9], [1, 3], [2, 4]]), [[1, 4], [8, 9]]);
  assert.equal(visibleText("aXXbYc", [[1, 3], [4, 5]]), "abc");
  const spans = [[1, 3], [4, 5]]; // "aXXbYc" -> "abc"
  assert.equal(toFullOffset(spans, 0, true), 0);
  assert.equal(toFullOffset(spans, 1, false), 1, "before the deletion");
  assert.equal(toFullOffset(spans, 1, true), 3, "after the deletion");
  assert.equal(toFullOffset(spans, 2, true), 5);
  assert.equal(toFullOffset(spans, 3, false), 6);
});

test("read leaves out tracked deletions", async () => {
  const Word = fakeWord([["The quick brown fox.", [[4, 10]]], "Plain."]);
  const result = await commands.get_paragraphs({ Word, Office }, {});
  assert.deepEqual(result.paragraphs.map((p) => p.text), ["The brown fox.", "Plain."]);
});

test("deleted text cannot be targeted, and a match across a deletion is refused", async () => {
  const Word = fakeWord([["The quick brown fox.", [[4, 10]]]]);
  assert.deepEqual(await replace(Word, { text: "quick", new: "x" }), { status: "no_match", matches: [] });
  const across = await replace(Word, { text: "The brown", new: "x" });
  assert.equal(across.status, "unmappable");
  assert.match(across.reason, /deletion/);
  assert.deepEqual(Word.state.writes, []);
});

test("an edit next to a deletion hits the visible occurrence, not the deleted one", async () => {
  // Visible "The cat sat."; "cat" also sits in the deleted "cat " before it.
  const Word = fakeWord([["The cat cat sat.", [[4, 8]]]]);
  const result = await replace(Word, { text: "cat", new: "dog" });
  assert.equal(result.status, "ok");
  assert.equal(result.text, "The dog sat.");
  assert.equal(shown(Word, 0), "The dog sat.");
  assert.deepEqual(Word.state.revisions, [{ deleted: "cat", added: "dog" }]);
});

test("a paragraph whose deletions Word reports inconsistently is not edited", async () => {
  const Word = fakeWord([["The quick brown fox.", [[4, 10]]]], { misreport: true });
  const result = await replace(Word, { text: "fox", new: "cat" });
  assert.equal(result.status, "unmappable");
  assert.deepEqual(Word.state.writes, []);
});
