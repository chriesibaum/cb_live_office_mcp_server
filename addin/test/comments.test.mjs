// Run: npm test (from addin/). B7 in the pane: list_comments and add_comment against a fake Word.
//
// The fake records the sync count of every write, so the tests check that the
// comment is the only write, in the final sync (one undo step, D33), that a
// refused call writes nothing, and that no author or setting is written.
import test from "node:test";
import assert from "node:assert/strict";
import { commands, dispatch } from "../../src/cb_live_office_mcp_server/word_addin/commands.mjs";
import { paragraphHash, searchStarts } from "../../src/cb_live_office_mcp_server/word_addin/text.mjs";

const forbiddenSettings = new Proxy({}, {
  get(_, prop) { throw new Error(`document.settings.${String(prop)} touched`); },
  set(_, prop) { throw new Error(`document.settings.${String(prop)} written`); },
});
const Office = { context: { document: { url: "", settings: forbiddenSettings } } };
const WHEN = new Date("2026-11-29T10:00:00Z");

/** A Word comment as Office.js shows it; writes to it fail the test (F13). */
function wordComment({ id, author, content, resolved = false, anchor = "", para = null, replies = [] }) {
  return Object.freeze({
    id, authorName: author, content, resolved, creationDate: WHEN,
    load() {},
    getRange: () => ({
      text: anchor, load() {},
      paragraphs: { getFirstOrNullObject: () => ({ uniqueLocalId: para ?? "", isNullObject: para == null, load() {} }) },
    }),
    replies: { items: replies.map((r) => Object.freeze({ ...r, creationDate: WHEN })), load() {} },
  });
}

function fakeWord(texts, existing = []) {
  const state = { syncs: 0, writes: [], comments: [] };
  const paragraphs = texts.map((text, i) => ({ text, uniqueLocalId: `P${i}`, load() {} }));
  function range(para, start, end) {
    return {
      get text() { return para.text.slice(start, end); },
      load() {},
      insertComment(content) {
        state.writes.push({ op: `comment:${para.uniqueLocalId}:${start}-${end}`, sync: state.syncs });
        const c = { id: `C${state.comments.length + 1}`, authorName: "Word User", content, resolved: false,
                    creationDate: WHEN, load() {} };
        state.comments.push(c);
        return c;
      },
    };
  }
  for (const p of paragraphs) {
    p.getRange = (part) => (part === "Whole" ? range(p, 0, p.text.length + 1) : range(p, 0, p.text.length));
    p.search = (needle) => ({ items: searchStarts(p.text, needle).map((s) => range(p, s, s + needle.length)), load() {} });
  }
  const doc = {
    body: {
      paragraphs: { items: paragraphs, load() {} },
      getTrackedChanges: () => ({ items: [], load() {} }),
      getComments: () => ({ items: existing.map((c) => wordComment(c)), load() {} }),
    },
    load() {},
  };
  return { state, run: async (fn) => fn({ document: doc, sync: async () => { state.syncs++; } }) };
}

const TEXTS = ["Title", "The cat sat.", "The cat ran.", ""];

test("list_comments: author, anchor, resolved, replies, document order; reads only", async () => {
  const Word = fakeWord(TEXTS, [
    { id: "C2", author: "Tom", content: "Later", anchor: "ran", para: "P2" },
    { id: "C1", author: "Susan", content: "Why?", anchor: "cat", para: "P1", resolved: true,
      replies: [{ id: "C1R", authorName: "Tom", content: "Because." }] },
    { id: "C3", author: "Ann", content: "Elsewhere", anchor: "x", para: null },
  ]);
  const r = await commands.list_comments({ Word, Office }, {});
  assert.deepEqual(r.comments.map((c) => [c.id, c.paragraph]), [["C1", 1], ["C2", 2], ["C3", null]]);
  assert.deepEqual(r.comments[0], {
    id: "C1", author: "Susan", text: "Why?", anchor_text: "cat", resolved: true, paragraph: 1,
    date: WHEN.toISOString(),
    replies: [{ id: "C1R", author: "Tom", text: "Because.", anchor_text: "", resolved: false, paragraph: 1,
                date: WHEN.toISOString(), replies: [] }],
  });
  assert.equal(Word.state.writes.length, 0);
});

test("add_comment on text: one write in the final sync, Word's author", async () => {
  const Word = fakeWord(TEXTS);
  const r = await commands.add_comment({ Word, Office }, {
    target: { type: "text", text: "cat", occurrence: 2 }, text: "[Calvin & Hobbes] Look.", label: "Calvin & Hobbes",
  });
  assert.equal(r.status, "ok");
  assert.deepEqual(r.comment, {
    id: "C1", author: "Word User", text: "[Calvin & Hobbes] Look.", anchor_text: "cat", resolved: false,
    paragraph: 2, date: WHEN.toISOString(), replies: [],
  });
  assert.deepEqual(Word.state.writes, [{ op: "comment:P2:4-7", sync: Word.state.syncs - 1 }]);
});

test("add_comment on a paragraph: its content, or the whole empty paragraph", async () => {
  const Word = fakeWord(TEXTS);
  const r = await commands.add_comment({ Word, Office }, {
    target: { type: "paragraph", paragraph: 1, expect_hash: await paragraphHash("The cat sat."), id: "P1" }, text: "x",
  });
  assert.equal(r.comment.anchor_text, "The cat sat.");
  await commands.add_comment({ Word, Office }, {
    target: { type: "paragraph", paragraph: 3, expect_hash: await paragraphHash("") }, text: "y",
  });
  assert.deepEqual(Word.state.writes.map((w) => w.op), ["comment:P1:0-12", "comment:P3:0-1"]);
});

test("add_comment refusals write nothing", async () => {
  const Word = fakeWord(TEXTS);
  const env = { Word, Office };
  const ambiguous = await commands.add_comment(env, { target: { type: "text", text: "cat" }, text: "x" });
  assert.deepEqual(ambiguous, { status: "no_match", matches: [[1, 4, 7], [2, 4, 7]] });
  const missing = await commands.add_comment(env, { target: { type: "text", text: "dog" }, text: "x" });
  assert.deepEqual(missing, { status: "no_match", matches: [] });
  const changed = await commands.add_comment(env, { target: { type: "paragraph", paragraph: 1, expect_hash: "abcdabcd" }, text: "x" });
  assert.equal(changed.status, "changed");
  assert.equal(Word.state.writes.length, 0);
  for (const params of [{ target: { type: "text", text: "cat" } }, { text: "x", target: { type: "selection" } }]) {
    assert.equal((await dispatch(env, "add_comment", params)).error.code, "BAD_REQUEST");
  }
});
