// Run: node --test tests/js
// Exercises the task pane's Word commands against a small fake Word object model.
const test = require("node:test");
const assert = require("node:assert/strict");
const path = require("node:path");
const { dispatch, fnv1a } = require(path.join(__dirname, "../../s1spike/static/commands.js"));

function fakeWord({ paragraphs, tracking = "TrackAll", apiSets = { WordApi: "1.9" } }) {
  const state = { paragraphs: [...paragraphs], tracking, comments: [], tracked: [], syncs: 0, runs: 0 };
  const queue = [];

  function rangeOf(pi, start, len) {
    return {
      text: state.paragraphs[pi].slice(start, start + len),
      load() {},
      insertText(newText, where) {
        assert.equal(where, "Replace");
        const r = { pi, start, len: newText.length, text: newText, load() {} };
        queue.push(() => {
          const p = state.paragraphs[pi];
          if (state.tracking !== "Off") state.tracked.push({ type: "Deleted", text: p.slice(start, start + len) }, { type: "Added", text: newText });
          state.paragraphs[pi] = p.slice(0, start) + newText + p.slice(start + len);
        });
        r.insertComment = (content) => {
          const c = { id: null, content, load() {} };
          queue.push(() => {
            c.id = `c${state.comments.length + 1}`;
            state.comments.push({ id: c.id, content, anchor: newText, authorName: "User", resolved: false });
          });
          return c;
        };
        return r;
      },
    };
  }

  function searchIn(pis, needle) {
    const items = [];
    for (const pi of pis) {
      let i = state.paragraphs[pi].indexOf(needle);
      while (i !== -1) {
        items.push(rangeOf(pi, i, needle.length));
        i = state.paragraphs[pi].indexOf(needle, i + 1);
      }
    }
    return { items, load() {} };
  }

  const Word = {
    async run(cb) {
      state.runs++;
      let mode = state.tracking;
      const document = {
        get changeTrackingMode() { return mode; },
        set changeTrackingMode(v) { mode = v; queue.push(() => { state.tracking = v; }); },
        saved: false,
        load() {},
        body: {
          load() {},
          get text() { return state.paragraphs.join("\n"); },
          insertText(text, where) {
            assert.equal(where, "Start");
            queue.push(() => {
              state.insertedWithTracking = state.tracking;
              state.paragraphs = text.split("\n").concat(state.paragraphs.filter((p) => p !== ""));
            });
          },
          paragraphs: {
            load() {},
            get items() {
              return state.paragraphs.map((text, i) => ({ text, style: "Normal", uniqueLocalId: `id-${i}`, search: (n) => searchIn([i], n) }));
            },
          },
          search: (n) => searchIn(state.paragraphs.map((_, i) => i), n),
          getComments: () => ({
            load() {},
            items: state.comments.map((c) => ({ ...c, creationDate: "now", getRange: () => ({ text: c.anchor, load() {} }) })),
          }),
          getTrackedChanges: () => ({ load() {}, items: state.tracked.map((t) => ({ ...t, author: "User", date: "now" })) }),
        },
      };
      const ctx = {
        document,
        async sync() {
          state.syncs++;
          while (queue.length) queue.shift()();
        },
      };
      return cb(ctx);
    },
  };
  const versionLE = (a, b) => {
    const [a1, a2] = a.split(".").map(Number);
    const [b1, b2] = b.split(".").map(Number);
    return a1 < b1 || (a1 === b1 && a2 <= b2);
  };
  const Office = {
    context: {
      diagnostics: { host: "Word", platform: "Mac", version: "16.115" },
      document: { url: "" },
      requirements: { isSetSupported: (name, v) => name in apiSets && versionLE(v, apiSets[name]) },
    },
  };
  return { env: { Word, Office }, state };
}

const FIXTURE = ["Title", "The quick brown fox jumps.", "A fox and another fox."];

test("info reports API sets and requirement", async () => {
  const { env } = fakeWord({ paragraphs: FIXTURE });
  const { result } = await dispatch(env, "info", {});
  assert.deepEqual(result.apiSets.WordApi, ["1.1", "1.2", "1.3", "1.4", "1.5", "1.6", "1.7", "1.8", "1.9"]);
  assert.equal(result.requiredSupported, true);
  assert.equal(result.documentUrl, "");
});

test("info flags Word that is too old", async () => {
  const { env } = fakeWord({ paragraphs: FIXTURE, apiSets: { WordApi: "1.3" } });
  assert.equal((await dispatch(env, "info", {})).result.requiredSupported, false);
});

test("get_paragraphs returns index, id, hash", async () => {
  const { env } = fakeWord({ paragraphs: FIXTURE });
  const { result } = await dispatch(env, "get_paragraphs", { start: 1, end: 2 });
  assert.equal(result.count, 3);
  assert.deepEqual(result.paragraphs, [{ index: 1, id: "id-1", style: "Normal", text: FIXTURE[1], hash: fnv1a(FIXTURE[1]) }]);
});

test("get_paragraphs omits ids below WordApi 1.6", async () => {
  const { env } = fakeWord({ paragraphs: FIXTURE, apiSets: { WordApi: "1.5" } });
  assert.equal((await dispatch(env, "get_paragraphs", {})).result.paragraphs[0].id, null);
});

test("replace_text replaces, tracks and anchors the marker comment on the new text in one Word.run", async () => {
  const { env, state } = fakeWord({ paragraphs: FIXTURE });
  const { result, error } = await dispatch(env, "replace_text", { old: "quick brown", new: "slow green", comment: "[Calvin & Hobbes] edited" });
  assert.equal(error, undefined);
  assert.equal(state.paragraphs[1], "The slow green fox jumps.");
  assert.deepEqual(state.tracked.map((t) => t.type), ["Deleted", "Added"]);
  assert.equal(state.comments[0].anchor, "slow green");
  assert.equal(result.commentId, "c1");
  assert.equal(state.runs, 1);
  assert.equal(result.syncs, 2); // one read sync + one write sync
});

test("split_sync writes the comment in a separate sync", async () => {
  const { env } = fakeWord({ paragraphs: FIXTURE });
  const { result } = await dispatch(env, "replace_text", { old: "quick", new: "slow", comment: "x", split_sync: true });
  assert.equal(result.syncs, 3);
});

test("TRACKING_OFF when tracking is off and track=true; nothing written", async () => {
  const { env, state } = fakeWord({ paragraphs: FIXTURE, tracking: "Off" });
  const { error } = await dispatch(env, "replace_text", { old: "quick", new: "slow" });
  assert.equal(error.code, "TRACKING_OFF");
  assert.equal(state.paragraphs[1], FIXTURE[1]);
});

test("track=false edits without toggling tracking", async () => {
  const { env, state } = fakeWord({ paragraphs: FIXTURE, tracking: "Off" });
  await dispatch(env, "replace_text", { old: "quick", new: "slow", track: false });
  assert.equal(state.paragraphs[1], "The slow brown fox jumps.");
  assert.equal(state.tracking, "Off");
  assert.equal(state.tracked.length, 0);
});

test("not found, ambiguous, occurrence and within_paragraph", async () => {
  const { env, state } = fakeWord({ paragraphs: FIXTURE });
  assert.equal((await dispatch(env, "replace_text", { old: "zebra", new: "x" })).error.code, "CONFLICT_NOT_FOUND");
  assert.equal((await dispatch(env, "replace_text", { old: "fox", new: "x" })).error.code, "AMBIGUOUS");
  assert.equal((await dispatch(env, "replace_text", { old: "fox", new: "x", occurrence: 9 })).error.code, "CONFLICT_NOT_FOUND");
  assert.equal((await dispatch(env, "replace_text", { old: "fox", new: "x", within_paragraph: 2 })).error.code, "AMBIGUOUS");
  assert.deepEqual(state.paragraphs, FIXTURE); // failures write nothing
  await dispatch(env, "replace_text", { old: "fox", new: "cat", within_paragraph: 2, occurrence: 2 });
  assert.equal(state.paragraphs[2], "A fox and another cat.");
  await dispatch(env, "replace_text", { old: "fox", new: "wolf", occurrence: 1 });
  assert.equal(state.paragraphs[1], "The quick brown wolf jumps.");
});

test("bad requests and unknown methods", async () => {
  const { env } = fakeWord({ paragraphs: FIXTURE });
  assert.equal((await dispatch(env, "replace_text", { old: "", new: "x" })).error.code, "BAD_REQUEST");
  assert.equal((await dispatch(env, "replace_text", { old: "x" })).error.code, "BAD_REQUEST");
  assert.equal((await dispatch(env, "toString", {})).error.code, "UNKNOWN_METHOD");
});

test("prepare_fixture only fills an empty document and restores tracking", async () => {
  const { env, state } = fakeWord({ paragraphs: [""], tracking: "TrackAll" });
  const { result } = await dispatch(env, "prepare_fixture", { paragraphs: ["a", "b"] });
  assert.deepEqual(result, { inserted: true, previousMode: "TrackAll" });
  assert.deepEqual(state.paragraphs, ["a", "b"]);
  assert.equal(state.insertedWithTracking, "Off");
  const again = await dispatch(env, "prepare_fixture", { paragraphs: ["c"] });
  assert.equal(again.result.inserted, false);
  assert.equal(state.tracking, "TrackAll");
});

test("snapshot combines tracking, paragraphs, comments and revisions", async () => {
  const { env } = fakeWord({ paragraphs: FIXTURE });
  await dispatch(env, "replace_text", { old: "quick", new: "slow", comment: "m" });
  const { result } = await dispatch(env, "snapshot", {});
  assert.equal(result.tracking, "TrackAll");
  assert.equal(result.comments[0].content, "m");
  assert.equal(result.trackedChanges.length, 2);
});
