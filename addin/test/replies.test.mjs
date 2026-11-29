// Run: npm test (from addin/). B8 in the pane: add_comment(reply_to) and resolve_comment against a fake Word.
//
// The fake records the sync of every write, so the tests check that the reply
// or resolution is the only write, in the final sync (one undo step, D33),
// that a refusal writes nothing, and that no author or setting is written.
import test from "node:test";
import assert from "node:assert/strict";
import { commands, dispatch } from "../../src/cb_live_office_mcp_server/word_addin/commands.mjs";

const forbiddenSettings = new Proxy({}, {
  get(_, prop) { throw new Error(`document.settings.${String(prop)} touched`); },
  set(_, prop) { throw new Error(`document.settings.${String(prop)} written`); },
});
const Office = { context: { document: { url: "", settings: forbiddenSettings } } };
const WHEN = new Date("2026-11-29T10:00:00Z");

/** Body comments C1 (on P1, reply R1) and C2 (on P2). Only `resolved` and `reply()` may be written. */
function fakeWord() {
  const state = { syncs: 0, writes: [] };
  const paragraphs = ["Title", "The cat sat.", "The cat ran."].map((text, i) => ({ text, uniqueLocalId: `P${i}`, load() {} }));
  function comment(id, author, content, anchor, para, replies) {
    let resolved = false;
    const c = {
      id, content, creationDate: WHEN, load() {},
      get authorName() { return author; },
      set authorName(_) { throw new Error("authorName written"); },
      get resolved() { return resolved; },
      set resolved(v) { state.writes.push({ op: `resolve:${id}:${v}`, sync: state.syncs }); resolved = v; },
      getRange: () => ({
        text: anchor, load() {},
        paragraphs: { getFirstOrNullObject: () => ({ uniqueLocalId: para, isNullObject: false, load() {} }) },
      }),
      replies: { items: replies.map((r) => ({ ...r, creationDate: WHEN })), load() {} },
      reply(text) {
        state.writes.push({ op: `reply:${id}`, sync: state.syncs });
        const r = { id: `${id}R${c.replies.items.length + 1}`, authorName: "Word User", content: text, creationDate: WHEN, load() {} };
        c.replies.items.push(r);
        return r;
      },
    };
    return c;
  }
  const comments = [
    comment("C1", "Susan", "Why?", "cat", "P1", [{ id: "R1", authorName: "Tom", content: "Because." }]),
    comment("C2", "Tom", "Later", "ran", "P2", []),
  ];
  const doc = {
    body: { paragraphs: { items: paragraphs, load() {} }, getComments: () => ({ items: comments, load() {} }) },
    load() {},
  };
  return { state, comments, run: async (fn) => fn({ document: doc, sync: async () => { state.syncs++; } }) };
}

test("reply: nests under the thread, one write in the final sync, Word's author", async () => {
  const Word = fakeWord();
  const r = await commands.add_comment({ Word, Office }, { reply_to: "C1", text: "[Calvin & Hobbes] Agreed.", label: "Calvin & Hobbes" });
  assert.deepEqual(r, {
    status: "ok",
    comment: { id: "C1R2", author: "Word User", text: "[Calvin & Hobbes] Agreed.", anchor_text: "", resolved: false,
               paragraph: 1, date: WHEN.toISOString(), replies: [], parent_id: "C1" },
  });
  assert.deepEqual(Word.state.writes, [{ op: "reply:C1", sync: Word.state.syncs - 1 }]);
  assert.equal(Word.comments[1].replies.items.length, 0);
});

test("reply to a reply joins the root's thread", async () => {
  const Word = fakeWord();
  const r = await commands.add_comment({ Word, Office }, { reply_to: "R1", text: "x" });
  assert.equal(r.comment.parent_id, "C1");
  assert.deepEqual(Word.state.writes.map((w) => w.op), ["reply:C1"]);
});

test("resolve and reopen: one write in the final sync, other comments untouched", async () => {
  const Word = fakeWord();
  const r = await commands.resolve_comment({ Word, Office }, { comment_id: "C2", resolved: true });
  assert.deepEqual(r, {
    status: "ok",
    comment: { id: "C2", author: "Tom", text: "Later", anchor_text: "ran", resolved: true, paragraph: 2,
               date: WHEN.toISOString(), replies: [] },
  });
  assert.deepEqual(Word.state.writes, [{ op: "resolve:C2:true", sync: Word.state.syncs - 1 }]);
  assert.equal(Word.comments[0].resolved, false);
  const back = await commands.resolve_comment({ Word, Office }, { comment_id: "C2", resolved: false });
  assert.equal(back.comment.resolved, false);
});

test("refusals write nothing", async () => {
  const Word = fakeWord();
  const env = { Word, Office };
  assert.deepEqual(await commands.add_comment(env, { reply_to: "C9", text: "x" }), { status: "not_found", id: "C9" });
  assert.deepEqual(await commands.resolve_comment(env, { comment_id: "C9", resolved: true }), { status: "not_found", id: "C9" });
  assert.deepEqual(await commands.resolve_comment(env, { comment_id: "R1", resolved: true }), { status: "is_reply", root: "C1" });
  for (const params of [{ comment_id: "C1" }, { comment_id: "C1", resolved: "yes" }, { resolved: true }]) {
    assert.equal((await dispatch(env, "resolve_comment", params)).error.code, "BAD_REQUEST");
  }
  assert.equal((await dispatch(env, "add_comment", { reply_to: "", text: "x" })).error.code, "BAD_REQUEST");
  assert.equal(Word.state.writes.length, 0);
});
