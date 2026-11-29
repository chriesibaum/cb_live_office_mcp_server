// Run: npm test (from addin/). B10: the agent cursor in the task pane (spec §5.2).
//
// cursor_show / cursor_clear must change the pane DOM only: the Word and Office
// globals here throw on any access. Only jumpTo (the user's Jump to click)
// runs Word, and its only call that is not a read is one select().
import test from "node:test";
import assert from "node:assert/strict";
import { commands, dispatch, jumpTo } from "../../src/cb_live_office_mcp_server/word_addin/commands.mjs";
import { CursorView, jumpIndex, parseCursor } from "../../src/cb_live_office_mcp_server/word_addin/cursor.mjs";
import { paragraphHash } from "../../src/cb_live_office_mcp_server/word_addin/text.mjs";

const untouchable = (name) => new Proxy({}, {
  get(_, prop) { throw new Error(`${name}.${String(prop)} touched`); },
  set(_, prop) { throw new Error(`${name}.${String(prop)} written`); },
});

function view() {
  const el = { box: { hidden: true }, text: { textContent: "" }, jump: { hidden: true } };
  return { el, ui: new CursorView(el) };
}

const SHOW = {
  text: "Calvin & Hobbes is editing: Setup › Run the installer…",
  label: "Calvin & Hobbes", action: "edit", state: "running",
  paragraph: 2, id: "P2", hash: "abcd1234", heading: "Setup", preview: "Run the installer…",
};

test("cursor_show and cursor_clear change the pane only, never Word or the document", async () => {
  const { el, ui } = view();
  const env = { Word: untouchable("Word"), Office: untouchable("Office"), ui };
  assert.deepEqual(await dispatch(env, "cursor_show", SHOW), { result: { shown: true } });
  assert.equal(el.box.hidden, false);
  assert.equal(el.text.textContent, SHOW.text);
  assert.equal(el.jump.hidden, false);
  assert.equal(ui.current.id, "P2");
  // A queued edit elsewhere replaces the line.
  await dispatch(env, "cursor_show", { ...SHOW, text: "Hobbes is waiting to edit…", state: "queued", paragraph: null, id: null });
  assert.equal(el.text.textContent, "Hobbes is waiting to edit…");
  assert.equal(el.jump.hidden, true, "nothing to jump to without a location");
  assert.deepEqual(await dispatch(env, "cursor_clear", {}), { result: { cleared: true } });
  assert.deepEqual([el.box.hidden, el.text.textContent, el.jump.hidden, ui.current], [true, "", true, null]);
});

test("malformed cursor_show is BAD_REQUEST and leaves the pane as it was", async () => {
  const { el, ui } = view();
  const env = { Word: untouchable("Word"), Office: untouchable("Office"), ui };
  for (const params of [{}, { text: "" }, { text: 3 }]) {
    assert.equal((await dispatch(env, "cursor_show", params)).error.code, "BAD_REQUEST", JSON.stringify(params));
  }
  assert.equal(el.box.hidden, true);
});

test("without a pane UI the cursor commands are UNSUPPORTED", async () => {
  const env = { Word: untouchable("Word"), Office: untouchable("Office") };
  assert.equal((await dispatch(env, "cursor_show", SHOW)).error.code, "UNSUPPORTED");
  assert.equal((await dispatch(env, "cursor_clear", {})).error.code, "UNSUPPORTED");
});

test("parseCursor keeps only well-formed location fields", () => {
  const c = parseCursor({ text: "x", paragraph: -1, id: 7, hash: "", heading: null });
  assert.deepEqual([c.paragraph, c.id, c.hash, c.heading, c.preview, c.state], [null, null, null, null, null, "running"]);
  assert.equal(parseCursor({ text: "x", paragraph: 0 }).paragraph, 0);
  assert.equal(parseCursor({ text: "x", paragraph: 1.5 }).paragraph, null);
});

test("jumpIndex: id + hash, then index + hash, then id, then index", () => {
  const rows = [{ id: "A", hash: "h0" }, { id: "B", hash: "h1" }, { id: "C", hash: "h2" }];
  const info = (paragraph, id, hash) => ({ ...parseCursor({ text: "x" }), paragraph, id, hash });
  assert.equal(jumpIndex(rows, info(0, "C", "h2")), 2, "moved paragraph: its id and hash win");
  assert.equal(jumpIndex(rows, info(1, "Z", "h1")), 1, "unknown id: index with matching hash");
  assert.equal(jumpIndex(rows, info(0, "C", "zz")), 2, "both changed: id");
  assert.equal(jumpIndex(rows, info(1, null, "zz")), 1, "no id: index");
  assert.equal(jumpIndex(rows, info(5, "Z", "zz")), null, "gone");
  assert.equal(jumpIndex([], info(0, null, null)), null);
});

/** Paragraphs with ids; records every call that is not a read. */
function fakeWord(texts) {
  const state = { runs: 0, syncs: 0, writes: [], selected: [] };
  const items = texts.map((text, i) => ({
    text, uniqueLocalId: `P${i}`,
    select(mode) { state.writes.push("select"); state.selected.push([i, mode]); },
    insertText() { state.writes.push("insertText"); },
  }));
  const document = {
    body: { paragraphs: { items, load() {} }, getTrackedChanges: () => ({ items: [], load() {} }) },
    settings: untouchable("settings"),
    load() {},
  };
  return {
    state,
    run: async (fn) => { state.runs++; return fn({ document, sync: async () => { state.syncs++; } }); },
  };
}

test("jumpTo selects the cursor's paragraph with one select() and nothing else", async () => {
  const Word = fakeWord(["Guide", "Setup", "Run the installer."]);
  const info = { ...parseCursor(SHOW), paragraph: 2, id: "P2", hash: await paragraphHash("Run the installer.") };
  assert.deepEqual(await jumpTo({ Word, Office: untouchable("Office") }, info), { selected: 2 });
  assert.deepEqual(Word.state.writes, ["select"]);
  assert.deepEqual(Word.state.selected, [[2, "Select"]]);
  assert.equal(Word.state.runs, 1);
});

test("jumpTo follows a moved paragraph and selects nothing when it is gone", async () => {
  const hash = await paragraphHash("Run the installer.");
  // The user inserted a paragraph above: index 2 is now another paragraph, P2 is at index 3.
  const moved = fakeWord(["Guide", "Setup", "New", "Run the installer."]);
  const items = [];
  await moved.run(async (ctx) => items.push(...ctx.document.body.paragraphs.items));
  items[2].uniqueLocalId = "PX";
  items[3].uniqueLocalId = "P2";
  const info = { ...parseCursor(SHOW), paragraph: 2, id: "P2", hash };
  assert.deepEqual(await jumpTo({ Word: moved }, info), { selected: 3 });
  const gone = fakeWord(["Guide"]);
  assert.deepEqual(await jumpTo({ Word: gone }, { ...info, id: "nope" }), { selected: null });
  assert.deepEqual(gone.state.writes, []);
});

test("showing the cursor never runs jumpTo: only the explicit click selects", async () => {
  const Word = fakeWord(["Guide", "Setup", "Run the installer."]);
  const { ui } = view();
  await dispatch({ Word, Office: untouchable("Office"), ui }, "cursor_show", SHOW);
  await dispatch({ Word, Office: untouchable("Office"), ui }, "cursor_clear", {});
  assert.deepEqual([Word.state.runs, Word.state.writes], [0, []]);
  assert.ok(commands.cursor_show && commands.cursor_clear);
});
