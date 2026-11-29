// Run: npm test (from addin/). Tests the *built* pane modules the daemon serves.
import test from "node:test";
import assert from "node:assert/strict";
import { commands, dispatch, paneInfo, titleOf } from "../../src/cb_live_office_mcp_server/word_addin/commands.mjs";
import { REQUIRED_API } from "../../src/cb_live_office_mcp_server/word_addin/protocol.mjs";

const ALL = ["1.1", "1.2", "1.3", "1.4", "1.5", "1.6", "1.7", "1.8", "1.9"];

/** Any access to document settings fails the test: the pane must store nothing in the document (D19). */
const forbiddenSettings = new Proxy({}, {
  get(_, prop) { throw new Error(`document.settings.${String(prop)} touched`); },
  set(_, prop) { throw new Error(`document.settings.${String(prop)} written`); },
});

function fakeOffice({ api = ALL, url = "", version = "16.115.1122.2" } = {}) {
  return {
    context: {
      diagnostics: { host: "Word", platform: "Mac", version },
      requirements: { isSetSupported: (name, v) => name === "WordApi" && api.includes(v) },
      document: { url, settings: forbiddenSettings },
    },
  };
}

function fakeWord({ paragraphs = [], mode = "TrackAll", title = "", failSync = null } = {}) {
  const state = { runs: 0, syncs: 0, writes: [] };
  const document = new Proxy({
    changeTrackingMode: mode,
    properties: { title, load() {} },
    body: {
      paragraphs: {
        items: paragraphs.map(([text, style, uniqueLocalId]) => ({ text, style, uniqueLocalId })),
        load() {},
      },
      getTrackedChanges() { return { items: [], load() {} }; },
    },
    load() {},
  }, {
    set(target, prop, value) { state.writes.push(prop); target[prop] = value; return true; },
  });
  return {
    state,
    run: async (fn) => {
      state.runs++;
      return fn({
        document,
        sync: async () => {
          state.syncs++;
          if (failSync) throw failSync;
        },
      });
    },
  };
}

test("required API is WordApi 1.6 (S1)", () => {
  assert.deepEqual({ ...REQUIRED_API }, { name: "WordApi", version: "1.6" });
});

test("info reports version, API sets and whether Word is supported", async () => {
  const ok = paneInfo(fakeOffice());
  assert.equal(ok.supported, true);
  assert.equal(ok.required, "WordApi 1.6");
  assert.equal(ok.version, "16.115.1122.2");
  assert.deepEqual(ok.api, ALL);
  const old = paneInfo(fakeOffice({ api: ["1.1", "1.2", "1.3", "1.4", "1.5"], version: "16.40" }));
  assert.equal(old.supported, false);
  const broken = paneInfo({ context: { requirements: { isSetSupported() { throw new Error("x"); } } } });
  assert.equal(broken.supported, false);
  assert.deepEqual(broken.api, []);
});

test("titleOf: file name of a saved document, else Title property, else Untitled", () => {
  assert.equal(titleOf("https://d.docs.live.net/abc/Folder/My%20Report.docx", ""), "My Report.docx");
  assert.equal(titleOf("/Users/me/Docs/notes.docx?web=1", ""), "notes.docx");
  assert.equal(titleOf("C:\\Users\\me\\Plan.docx", ""), "Plan.docx");
  assert.equal(titleOf("/x/bad%zz.docx", ""), "bad%zz.docx");
  assert.equal(titleOf("", "  Quarterly plan "), "Quarterly plan");
  assert.equal(titleOf(null, ""), "Untitled");
});

test("doc_info reads title and tracking without writing anything", async () => {
  const Word = fakeWord({ mode: "TrackMineOnly", title: "Prop title" });
  const reply = await dispatch({ Word, Office: fakeOffice({ url: "/a/Draft.docx" }) }, "doc_info", {});
  assert.deepEqual(reply, { result: { title: "Draft.docx", track_changes: true, tracking_mode: "TrackMineOnly" } });
  const off = await commands.doc_info({ Word: fakeWord({ mode: "Off" }), Office: fakeOffice() }, {});
  assert.deepEqual(off, { title: "Untitled", track_changes: false, tracking_mode: "Off" });
  assert.deepEqual(Word.state.writes, []);
});

test("get_track_changes never toggles the switch", async () => {
  const Word = fakeWord({ mode: "Off" });
  assert.deepEqual(await commands.get_track_changes({ Word, Office: fakeOffice() }, {}),
    { track_changes: false, tracking_mode: "Off" });
  assert.deepEqual(Word.state.writes, []);
});

test("get_paragraphs returns text, style and uniqueLocalId for an interval", async () => {
  const Word = fakeWord({ paragraphs: [["Title", "Heading 1", "A"], ["One", "Normal", "B"], ["Two", "Normal", ""]] });
  const env = { Word, Office: fakeOffice() };
  assert.deepEqual(await commands.get_paragraphs(env, {}), {
    count: 3,
    paragraphs: [
      { index: 0, text: "Title", style: "Heading 1", id: "A" },
      { index: 1, text: "One", style: "Normal", id: "B" },
      { index: 2, text: "Two", style: "Normal", id: null },
    ],
  });
  const part = await commands.get_paragraphs(env, { start: 1, end: 2 });
  assert.deepEqual(part.paragraphs.map((p) => p.text), ["One"]);
  assert.deepEqual((await commands.get_paragraphs(env, { start: 2, end: 99 })).paragraphs.map((p) => p.index), [2]);
  assert.equal(Word.state.syncs, 6, "per read: paragraphs, then tracked changes (none here)");
});

test("bad parameters are BAD_REQUEST, Office errors PANE_ERROR, unknown methods UNKNOWN_METHOD", async () => {
  const env = { Word: fakeWord(), Office: fakeOffice() };
  for (const params of [{ start: -1 }, { start: 2, end: 1 }, { end: "3" }, { start: 1.5 }]) {
    const reply = await dispatch(env, "get_paragraphs", params);
    assert.equal(reply.error.code, "BAD_REQUEST", JSON.stringify(params));
  }
  const err = Object.assign(new Error("GeneralException"), { debugInfo: { code: "GeneralException" } });
  const failing = await dispatch({ Word: fakeWord({ failSync: err }), Office: fakeOffice() }, "doc_info", {});
  assert.equal(failing.error.code, "PANE_ERROR");
  assert.match(failing.error.message, /GeneralException.*debugInfo|GeneralException/);
  assert.deepEqual(await dispatch(env, "set_tracking", {}), { error: { code: "UNKNOWN_METHOD", message: "unknown method set_tracking" } });
  assert.equal((await dispatch(env, "toString", {})).error.code, "UNKNOWN_METHOD");
});

test("no read command touches document settings", async () => {
  // replace_text has its own settings check in replace.test.mjs.
  const env = { Word: fakeWord({ paragraphs: [["x", "Normal", "A"]] }), Office: fakeOffice() };
  for (const name of Object.keys(commands).filter((n) => n !== "replace_text")) {
    const reply = await dispatch(env, name, {});
    assert.ok("result" in reply, `${name}: ${JSON.stringify(reply)}`);
  }
});
