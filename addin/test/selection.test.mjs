// Run: npm test (from addin/). replace_selection (B3) against a fake Word object model.
//
// Like live Word 16.115, Paragraph.text includes tracked deletions; a paragraph
// lists its deleted spans in Paragraph.text coordinates. The selection is
// [[paragraph, offset], [paragraph, offset]] in the same coordinates and can be
// moved between calls, as the user would.
import test from "node:test";
import assert from "node:assert/strict";
import { commands } from "../../src/cb_live_office_mcp_server/word_addin/commands.mjs";
import { normalizeSpans, visibleText } from "../../src/cb_live_office_mcp_server/word_addin/text.mjs";

const forbiddenSettings = new Proxy({}, {
  get(_, prop) { throw new Error(`document.settings.${String(prop)} touched`); },
  set(_, prop) { throw new Error(`document.settings.${String(prop)} written`); },
});
const Office = { context: { document: { url: "", settings: forbiddenSettings } } };
const MARKER = "[Calvin & Hobbes] edited";

function fakeWord(texts, { mode = "TrackAll", selection = [[0, 0], [0, 0]], outside = false } = {}) {
  const state = { syncs: 0, writes: [], comments: [], revisions: [], selection, modeWrites: 0 };
  const write = (op) => state.writes.push({ op, sync: state.syncs });
  const paragraphs = texts.map((item, i) => {
    const [text, hidden] = typeof item === "string" ? [item, []] : item;
    return { text, hidden: hidden.map((s) => [...s]), style: "Normal", styleBuiltIn: "Normal", uniqueLocalId: `P${i}`, load() {} };
  });
  const pos = (para, off) => range(para, off, off);

  // A range [start, end) in one paragraph; `end` may pass the text (the paragraph mark).
  function range(para, start, end) {
    return {
      para, start, end, off: start,
      get text() { return para.text.slice(start, end) + (end > para.text.length ? "\r" : ""); },
      load() {},
      paragraphs: { items: [para], load() {} },
      getRange(where) { return pos(para, where === "Start" ? start : end); },
      getHyperlinkRanges() { return { items: [], load() {} }; },
      expandTo(to) { assert.equal(to.para, para); return range(para, start, to.end); },
      intersectWithOrNullObject() { return { ...range(para, start, end), isNullObject: false }; },
      insertText(value, where) {
        assert.equal(where, "Replace");
        assert.ok(end <= para.text.length, "the paragraph mark is never replaced");
        write("insertText");
        const old = para.text.slice(start, end);
        const shift = (by, from) => para.hidden.forEach((s) => { if (s[0] >= from) { s[0] += by; s[1] += by; } });
        if (doc.changeTrackingMode !== "Off" && old) {
          para.text = para.text.slice(0, end) + value + para.text.slice(end);
          shift(value.length, end);
          para.hidden.push([start, end]);
          state.revisions.push({ deleted: old, added: value });
          return range(para, end, end + value.length);
        }
        para.text = para.text.slice(0, start) + value + para.text.slice(end);
        shift(value.length - old.length, end);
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

  paragraphs.forEach((para) => {
    para.getRange = (where) => {
      if (where === "Start") {
        return {
          expandToOrNullObject(to) {
            assert.equal(to.para, para, "measured inside its own paragraph");
            const mark = to.off > para.text.length ? "\r" : ""; // the paragraph mark is selected
            return { text: para.text.slice(0, to.off) + mark, isNullObject: false, load() {} };
          },
        };
      }
      if (where === "Content") return range(para, 0, para.text.length);
      return range(para, 0, para.text.length + 1);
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
    getSelection() {
      const [[p1, o1], [p2, o2]] = state.selection;
      const a = paragraphs[p1];
      const b = paragraphs[p2];
      const sel = p1 === p2 ? range(a, o1, o2) : { ...range(a, o1, a.text.length + 1) };
      sel.paragraphs = { items: outside ? [{ uniqueLocalId: "X" }] : paragraphs.slice(p1, p2 + 1), load() {} };
      sel.getRange = (where) => (where === "Start" ? pos(a, o1) : pos(b, o2));
      sel.select = () => write("select");
      return sel;
    },
    load() {},
  };
  return { state, paragraphs, run: async (fn) => fn({ document: doc, sync: async () => { state.syncs++; } }) };
}

const shown = (Word, i) => visibleText(Word.paragraphs[i].text, normalizeSpans(Word.paragraphs[i].hidden));
const replace = (Word, params) => commands.replace_selection({ Word, Office }, { marker: MARKER, ...params });

test("replaces the selection; edit and marker in one final sync", async () => {
  const Word = fakeWord(["Title", "The quick brown fox."], { selection: [[1, 10], [1, 15]] });
  const r = await replace(Word, { new: "red" });
  assert.deepEqual(r, {
    status: "ok", paragraph: 1, old_text: "brown", text: "The quick red fox.", style: "Normal", level: 0,
    id: "P1", tracked: true, marker_id: "C1",
  });
  const writeSync = Word.state.writes[0].sync;
  assert.deepEqual(Word.state.writes, [{ op: "insertText", sync: writeSync }, { op: "insertComment", sync: writeSync }]);
  assert.deepEqual(Word.state.comments.map((c) => [c.text, c.anchor]), [[MARKER, "red"]]);
  assert.deepEqual(Word.state.revisions, [{ deleted: "brown", added: "red" }]);
  assert.equal(Word.state.modeWrites, 0);
});

test("reads the selection when it runs, not before", async () => {
  const Word = fakeWord(["The quick brown fox."], { selection: [[0, 4], [0, 9]] });
  Word.state.selection = [[0, 16], [0, 19]]; // the user moved it while the call was queued
  assert.equal((await replace(Word, { new: "cat" })).old_text, "fox");
  assert.equal(shown(Word, 0), "The quick brown cat.");
});

test("a selection up to the next paragraph, or over the mark, keeps the mark", async () => {
  const next = fakeWord(["One two.", "Three."], { selection: [[0, 4], [1, 0]] });
  const r = await replace(next, { new: "2.", marker: null });
  assert.equal(r.old_text, "two.");
  assert.deepEqual([shown(next, 0), shown(next, 1)], ["One 2.", "Three."]);
  const mark = fakeWord(["One two."], { selection: [[0, 0], [0, 9]] });
  assert.equal((await replace(mark, { new: "Uno" })).old_text, "One two.");
  assert.equal(shown(mark, 0), "Uno");
});

test("offsets skip tracked deletions before the selection", async () => {
  // "The lazy fox." with "lazy " deleted: the user sees "The fox."
  const Word = fakeWord([["The lazy fox.", [[4, 9]]]], { selection: [[0, 9], [0, 12]] });
  const r = await replace(Word, { new: "cat" });
  assert.equal(r.old_text, "fox");
  assert.equal(r.text, "The cat.");
});

test("refusals write nothing", async () => {
  const cases = [
    [{ selection: [[0, 3], [0, 3]] }, { status: "empty" }],
    [{ selection: [[0, 1], [1, 2]] }, { status: "multi" }],
    [{ selection: [[0, 1], [2, 0]] }, { status: "multi" }],
    [{ selection: [[0, 1], [0, 3]], mode: "Off" }, { status: "tracking_off" }],
    [{ selection: [[0, 1], [0, 3]], outside: true }, { status: "outside" }],
  ];
  for (const [opts, expected] of cases) {
    const Word = fakeWord(["Alpha.", "Beta.", "Gamma."], opts);
    const r = await replace(Word, { new: "x" });
    assert.equal(r.status, expected.status, JSON.stringify(opts));
    assert.deepEqual(Word.state.writes, []);
  }
  const deletion = fakeWord([["The lazy fox.", [[4, 9]]]], { selection: [[0, 2], [0, 11]] });
  assert.deepEqual(await replace(deletion, { new: "x" }), { status: "unmappable", reason: "the selection spans a tracked deletion" });
  assert.deepEqual(deletion.state.writes, []);
});

test("track=false on an untracked document; breaks in new are refused", async () => {
  const Word = fakeWord(["Alpha beta."], { mode: "Off", selection: [[0, 6], [0, 10]] });
  const r = await replace(Word, { new: "gamma", track: false, marker: null });
  assert.equal(r.tracked, false);
  assert.equal(shown(Word, 0), "Alpha gamma.");
  assert.equal(Word.state.modeWrites, 0);
  await assert.rejects(replace(Word, { new: "a\rb" }), /line or paragraph breaks/);
});
