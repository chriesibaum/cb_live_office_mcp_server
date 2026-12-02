// Run: npm test (from addin/). B2 in the pane: paragraph and range guard (D36) against a fake Word.
//
// Like live Word 16.115, Paragraph.text in the fake includes tracked deletions;
// the guard hashes the visible text, as the daemon does.
import test from "node:test";
import assert from "node:assert/strict";
import { commands, dispatch } from "../../src/cb_live_office_mcp_server/word_addin/commands.mjs";
import { checkRows, paragraphHash } from "../../src/cb_live_office_mcp_server/word_addin/text.mjs";

const forbiddenSettings = new Proxy({}, {
  get(_, prop) { throw new Error(`document.settings.${String(prop)} touched`); },
  set(_, prop) { throw new Error(`document.settings.${String(prop)} written`); },
});
const Office = { context: { document: { url: "", settings: forbiddenSettings } } };

/** paras: {text, id, hidden?: [[a, b], ...]} in Paragraph.text coordinates. Records any write. */
function fakeWord(paras) {
  const state = { syncs: 0, writes: [] };
  const items = paras.map((p) => {
    const para = {
      text: p.text, hidden: p.hidden || [], uniqueLocalId: p.id,
      getRange: (where) => ({
        expandToOrNullObject: (to) => ({ text: para.text.slice(0, to.off), isNullObject: false, load() {} }),
        where,
      }),
      insertText() { state.writes.push("insertText"); },
      delete() { state.writes.push("delete"); },
    };
    return para;
  });
  const doc = {
    body: {
      paragraphs: { items, load() {} },
      getTrackedChanges() {
        const changes = items.flatMap((para) => para.hidden.map(([a, b]) => ({
          type: "Deleted",
          text: para.text.slice(a, b),
          getRange: () => ({
            paragraphs: { items: [para], load() {} },
            intersectWithOrNullObject: () => ({
              text: para.text.slice(a, b), isNullObject: false, load() {},
              getRange: () => ({ para, off: a }),
            }),
          }),
        })));
        return { items: changes, load() {} };
      },
    },
    load() {},
  };
  return { state, run: async (fn) => fn({ document: doc, sync: async () => { state.syncs++; } }) };
}

const env = (Word) => ({ Word, Office });
const h = paragraphHash;

test("paragraphHash = model.paragraph_hash (SHA-1 over UTF-8, 8 hex digits)", async () => {
  // Values from Python's paragraph_hash.
  assert.equal(await h(""), "da39a3ee");
  assert.equal(await h("Hello"), "f7ff9e8b");
  assert.equal(await h("Grüße 🎉 – ok"), "9a29059d");
});

test("checkRows: use id or index, always verify hash", () => {
  const rows = [{ id: "A", hash: "h0" }, { id: "B", hash: "h1" }, { id: "C", hash: "h2" }];
  const para = (paragraph, expect_hash, id) => ({ type: "paragraph", paragraph, expect_hash, ...(id ? { id } : {}) });
  assert.deepEqual(checkRows(rows, para(0, "h2", "C")), { status: "ok", start: 2, end: 2 }, "moved: id wins");
  assert.deepEqual(checkRows(rows, para(1, "h1", "A")), { status: "changed", current_hash: "h0" });
  assert.deepEqual(checkRows(rows, para(1, "h1", "gone")), { status: "changed", current_hash: null });
  assert.deepEqual(checkRows(rows, para(1, "h1")), { status: "ok", start: 1, end: 1 });
  assert.deepEqual(checkRows(rows, para(1, "zz", "B")), { status: "changed", current_hash: "h1" });
  assert.deepEqual(checkRows(rows, para(7, "h1")), { status: "changed", current_hash: null });
  const range = (start, end, expect_hashes) => ({ type: "paragraph_range", start, end, expect_hashes });
  assert.deepEqual(checkRows(rows, range(0, 2, { 0: "h0", 1: "h1", 2: "h2" })), { status: "ok", start: 0, end: 2 });
  assert.deepEqual(checkRows(rows, range(0, 2, { 0: "h0", 1: "x", 2: "h2" })), { status: "changed", changed: [1] });
  assert.deepEqual(checkRows(rows, range(2, 3, { 2: "h2", 3: "h3" })), { status: "changed", changed: [3] });
  for (const bad of [null, { type: "text", text: "x" }, para(-1, "h0"), para(0, 5), range(2, 1, {}), range(0, 1, null)]) {
    assert.throws(() => checkRows(rows, bad), /target/);
  }
});

test("check_target: a moved paragraph is found by its id", async () => {
  // Read: [Intro (A), Target (B), Other (C)]; the user moved Target to the end.
  const Word = fakeWord([{ text: "Intro", id: "A" }, { text: "Other", id: "C" }, { text: "Target", id: "B" }]);
  const r = await commands.check_target(env(Word), { target: { type: "paragraph", paragraph: 1, expect_hash: await h("Target"), id: "B" } });
  assert.deepEqual(r, { status: "ok", start: 2, end: 2 });
  assert.deepEqual(Word.state.writes, []);
});

test("check_target: Enter at the end requires a fresh target", async () => {
  // Read: [Intro (A), Target (B)]. Enter at the end of Target: its id B now names the new empty paragraph.
  const Word = fakeWord([{ text: "Intro", id: "A" }, { text: "Target", id: "X" }, { text: "", id: "B" }]);
  const r = await commands.check_target(env(Word), { target: { type: "paragraph", paragraph: 1, expect_hash: await h("Target"), id: "B" } });
  assert.deepEqual(r, { status: "changed", current_hash: await h("") });
});

test("check_target: the hash is over the visible text, tracked deletions left out", async () => {
  const Word = fakeWord([{ text: "Kept gone text.", id: "A", hidden: [[5, 10]] }]);
  const ok = await commands.check_target(env(Word), { target: { type: "paragraph", paragraph: 0, expect_hash: await h("Kept text.") } });
  assert.deepEqual(ok, { status: "ok", start: 0, end: 0 });
  const raw = await commands.check_target(env(Word), { target: { type: "paragraph", paragraph: 0, expect_hash: await h("Kept gone text.") } });
  assert.equal(raw.status, "changed");
});

test("check_target: one changed paragraph rejects the whole range, writing nothing", async () => {
  const Word = fakeWord([{ text: "a", id: "A" }, { text: "b, typed", id: "B" }, { text: "c", id: "C" }]);
  const expect_hashes = { 0: await h("a"), 1: await h("b"), 2: await h("c") };
  const r = await commands.check_target(env(Word), { target: { type: "paragraph_range", start: 0, end: 2, expect_hashes } });
  assert.deepEqual(r, { status: "changed", changed: [1] });
  assert.deepEqual(Word.state.writes, []);
  const bad = await dispatch(env(Word), "check_target", { target: { type: "selection" } });
  assert.equal(bad.error.code, "BAD_REQUEST");
});
