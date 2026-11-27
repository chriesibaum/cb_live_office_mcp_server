// Run: node --test tests/js
// S3 commands against a small fake Word model with stable paragraph IDs.
const test = require("node:test");
const assert = require("node:assert/strict");
const path = require("node:path");
require(path.join(__dirname, "../../s1spike/static/s3commands.js"));
const { dispatch } = require(path.join(__dirname, "../../s1spike/static/commands.js"));

function fakeWord(texts, { idApi = true } = {}) {
  let seq = 0;
  const st = {
    paras: texts.map((text) => ({ id: `u${++seq}`, text, style: "Normal" })),
    comments: [], runs: 0, selection: { start: 0, end: 0, text: "" }, saved: true,
  };
  const queue = [];
  const flush = () => { while (queue.length) queue.shift()(); };
  const ctx = {
    sync: async () => flush(),
    document: {
      saved: true, changeTrackingMode: "TrackAll", load() { this.saved = st.saved; },
      properties: { author: "A", lastAuthor: "B", load() {} },
      getSelection: () => ({ text: st.selection.text, load() {}, getRange: (w) => w }),
      body: {
        getOoxml: () => ({ get value() { return JSON.stringify(st.paras.map((p) => [p.text, p.style])); } }),
        getRange: () => ({ expandTo: (w) => ({ load() {}, get text() { return "x".repeat(w === "Start" ? st.selection.start : st.selection.end); } }) }),
        getComments: () => ({ load() {}, items: st.comments.map((c) => ({ ...c, load() {}, set resolved(v) { queue.push(() => { c.resolved = v; }); }, get resolved() { return c.resolved; } })) }),
        getTrackedChanges: () => ({ load() {}, items: [] }),
        search: () => ({ load() {}, items: [] }),
        paragraphs: {
          load() {},
          get items() {
            return st.paras.map((p) => ({
              get text() { return p.text; }, get style() { return p.style; }, set style(v) { queue.push(() => { p.style = v; }); },
              uniqueLocalId: p.id,
              insertParagraph(text, where) {
                const np = { id: `u${++seq}`, text, style: "Normal" };
                queue.push(() => { const i = st.paras.indexOf(p); st.paras.splice(where === "Before" ? i : i + 1, 0, np); });
                return { set style(v) { queue.push(() => { np.style = v; }); } };
              },
              delete() { queue.push(() => { st.paras.splice(st.paras.indexOf(p), 1); }); },
              insertText(t, where) { assert.equal(where, "End"); queue.push(() => { p.text += t; }); },
              search(needle) {
                const i = p.text.indexOf(needle);
                return { load() {}, items: i < 0 ? [] : [{ select() { queue.push(() => { st.selection = { start: i, end: i + needle.length, text: needle }; }); } }] };
              },
            }));
          },
        },
      },
    },
  };
  if (idApi) {
    ctx.document.getParagraphByUniqueLocalId = (id) => {
      const p = st.paras.find((x) => x.id === id);
      return { load() {}, get text() { if (!p) throw Object.assign(new Error("not found"), { code: "ItemNotFound" }); return p.text; } };
    };
  }
  const Word = { async run(cb) { st.runs++; const r = await cb(ctx); flush(); return r; } };
  const Office = { context: { requirements: { isSetSupported: () => true } } };
  return { Word, Office, st };
}

const TEXTS = ["Heading", "Alpha", "Bravo", "Target", "Echo"];

test("IDs survive insertions, deletions and moves before the target", async () => {
  const env = fakeWord(TEXTS);
  const ids = (await dispatch(env, "s3_paragraph_ids")).result;
  const target = ids[3].id;
  await dispatch(env, "s3_mutate", { op: "insert_before", index: 1, text: "New" });
  assert.equal((await dispatch(env, "s3_resolve_id", { id: target })).result.index, 4);
  await dispatch(env, "s3_mutate", { op: "delete", index: 1 });
  assert.equal((await dispatch(env, "s3_resolve_id", { id: target })).result.index, 3);
  const moved = await dispatch(env, "s3_mutate", { op: "move_after", index: 1, after: 3 });
  assert.deepEqual(moved.result, ["Heading", "Bravo", "Target", "Alpha", "Echo"]);
  const r = (await dispatch(env, "s3_resolve_id", { id: target })).result;
  assert.equal(r.index, 2);
  assert.equal(r.api.text, "Target");
  // the moved paragraph is a new paragraph with a new ID
  assert.equal((await dispatch(env, "s3_resolve_id", { id: ids[1].id })).error.code, "CONFLICT_NOT_FOUND");
});

test("resolve works without getParagraphByUniqueLocalId (scan only)", async () => {
  const env = fakeWord(TEXTS, { idApi: false });
  const ids = (await dispatch(env, "s3_paragraph_ids")).result;
  const r = (await dispatch(env, "s3_resolve_id", { id: ids[2].id })).result;
  assert.equal(r.apiAvailable, false);
  assert.equal(r.index, 2);
});

test("cursor commands touch only the pane UI, never Word", async () => {
  const env = fakeWord(TEXTS);
  const seen = [];
  env.ui = { showCursor: (i) => seen.push(["show", i.preview]), clearCursor: () => seen.push(["clear"]) };
  const before = (await dispatch(env, "s3_state")).result;
  const runs = env.st.runs;
  assert.ok((await dispatch(env, "cursor_show", { label: "C&H", heading: "Heading", preview: "Target…", paragraphId: "u4" })).result.shown);
  assert.ok((await dispatch(env, "cursor_clear")).result.cleared);
  assert.equal(env.st.runs, runs, "no Word.run for the cursor");
  assert.deepEqual(seen, [["show", "Target…"], ["clear"]]);
  assert.deepEqual((await dispatch(env, "s3_state")).result, before);
});

test("cursor without a pane UI is UNSUPPORTED", async () => {
  assert.equal((await dispatch(fakeWord(TEXTS), "cursor_show", {})).error.code, "UNSUPPORTED");
});

test("s3_state reports selection offsets and saved flag", async () => {
  const env = fakeWord(TEXTS);
  await dispatch(env, "s3_select", { paragraph: 3, text: "rge" });
  const s = (await dispatch(env, "s3_state")).result;
  assert.deepEqual(s.selection, { text: "rge", start: 2, end: 5 });
  assert.equal(s.saved, true);
});

test("resolve and reply look up comments by id", async () => {
  const env = fakeWord(TEXTS);
  env.st.comments.push({ id: "c1", content: "x", resolved: false });
  assert.deepEqual((await dispatch(env, "s3_resolve", { commentId: "c1" })).result, { id: "c1", resolved: true });
  assert.equal((await dispatch(env, "s3_resolve", { commentId: "nope" })).error.code, "CONFLICT_NOT_FOUND");
});
