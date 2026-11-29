// Run: npm test (from addin/). B6 in the pane: delete_paragraphs and set_style against a fake Word.
//
// The fake records the sync count of every write, so the tests check that the
// marker and the edit go into one final sync (one undo step, D33), that the
// marker is queued before a deletion, and that a refused edit writes nothing.
import test from "node:test";
import assert from "node:assert/strict";
import { commands } from "../../src/cb_live_office_mcp_server/word_addin/commands.mjs";
import { deletionSpan, paragraphHash } from "../../src/cb_live_office_mcp_server/word_addin/text.mjs";

const forbiddenSettings = new Proxy({}, {
  get(_, prop) { throw new Error(`document.settings.${String(prop)} touched`); },
  set(_, prop) { throw new Error(`document.settings.${String(prop)} written`); },
});
const Office = { context: { document: { url: "", settings: forbiddenSettings } } };
const MARKER = "[Calvin & Hobbes] edited";
const STYLES = [["Normal", "Paragraph"], ["Heading 1", "Paragraph"], ["Zitat", "Paragraph"], ["Strong", "Character"]];
let seq = 0;

function fakeWord(specs, { mode = "TrackAll" } = {}) {
  const state = { syncs: 0, writes: [], comments: [], deleted: [] };
  const write = (op) => state.writes.push({ op, sync: state.syncs });
  const items = [];

  class Para {
    constructor({ text = "", style = "Normal", table = 0 }) {
      this.text = text;
      this._style = style;
      this._styleBuiltIn = style === "Normal" ? "Normal" : "Other";
      this.tableNestingLevel = table;
      this.uniqueLocalId = `P${++seq}`;
    }
    get style() { return this._style; }
    set style(v) { write(`style=${v}`); this._style = v; this._styleBuiltIn = "Other"; }
    get styleBuiltIn() { return this._styleBuiltIn; }
    set styleBuiltIn(v) { write(`styleBuiltIn=${v}`); this._styleBuiltIn = v; this._style = `builtin:${v}`; }
    get font() { return { bold: false, italic: false, load() {} }; }
    get isListItem() { return false; }
    load() {}
    getRange(part) { return range(this, part, this, part); }
  }

  function range(from, fromPart, to, toPart) {
    return {
      from, fromPart, to, toPart,
      expandTo(other) { return range(from, fromPart, other.to, other.toPart); },
      insertComment(text) {
        write(`comment:${items.indexOf(from)}${fromPart}-${items.indexOf(to)}${toPart}`);
        const c = { id: `C${state.comments.length + 1}`, text, load() {} };
        state.comments.push(c);
        return c;
      },
      delete() {
        write(`delete:${items.indexOf(from)}${fromPart}-${items.indexOf(to)}${toPart}`);
        const a = items.indexOf(from);
        const b = items.indexOf(to);
        state.deleted.push(...items.slice(a, b + 1).map((p) => p.text));
        if (a === 0 && b === items.length - 1) { // Word keeps the final paragraph mark
          items.splice(1);
          items[0].text = "";
        } else {
          items.splice(a, b - a + 1);
        }
      },
    };
  }

  for (const s of specs) items.push(new Para(typeof s === "string" ? { text: s } : s));
  const doc = {
    changeTrackingMode: mode,
    body: {
      paragraphs: { items, load() {} },
      getTrackedChanges: () => ({ items: [], load() {} }),
      getRange: (part) => ({ insertComment(text) {
        write(`comment:body${part}`);
        const c = { id: `C${state.comments.length + 1}`, text, load() {} };
        state.comments.push(c);
        return c;
      } }),
    },
    getStyles: () => ({ items: STYLES.map(([nameLocal, type]) => ({ nameLocal, type })), load() {} }),
    load() {},
  };
  return { state, items, run: async (fn) => fn({ document: doc, sync: async () => { state.syncs++; } }) };
}

async function range(texts, start, end) {
  const hashes = {};
  for (let i = start; i <= end; i++) hashes[String(i)] = await paragraphHash(texts[i]);
  return { type: "paragraph_range", start, end, expect_hashes: hashes };
}

function onlyFinalSync(state) {
  assert.ok(state.writes.length > 0);
  assert.equal(new Set(state.writes.map((w) => w.sync)).size, 1, JSON.stringify(state.writes));
}

const TEXTS = ["Title", "Keep.", "Drop one.", "Drop two.", "End."];

async function del(Word, params) {
  return commands.delete_paragraphs({ Word, Office }, { marker: MARKER, track: true, ...params });
}

async function style(Word, params) {
  return commands.set_style({ Word, Office }, { marker: MARKER, track: true, ...params });
}

// --- delete_paragraphs ------------------------------------------------------------------

test("deletionSpan: a deletion that takes the paragraph mark reports it as a trailing \\r (live Word)", () => {
  assert.deepEqual(deletionSpan("Install", 0, "Install\r"), [0, 7]);
  assert.deepEqual(deletionSpan("Run it", 4, "it\r"), [4, 6]);
  assert.deepEqual(deletionSpan("Notes", 5, "\r"), [5, 5], "a deleted mark alone hides nothing");
  assert.equal(deletionSpan("Other", 0, "Install\r"), null);
});

test("tracked delete: marker on the deleted text, queued first, all in one sync", async () => {
  const Word = fakeWord(TEXTS);
  const r = await del(Word, { target: await range(TEXTS, 2, 3) });
  assert.deepEqual(r, { status: "ok", old_text: ["Drop one.", "Drop two."], tracked: true, marker_id: "C1" });
  assert.deepEqual(Word.state.writes.map((w) => w.op), ["comment:2Content-3Content", "delete:2Whole-3Whole"]);
  onlyFinalSync(Word.state);
  assert.deepEqual(Word.items.map((p) => p.text), ["Title", "Keep.", "End."]);
});

test("untracked delete: point marker at the next paragraph, or the previous one at the end", async () => {
  let Word = fakeWord(TEXTS, { mode: "Off" });
  let r = await del(Word, { target: await range(TEXTS, 1, 2), track: false });
  assert.equal(r.tracked, false);
  assert.deepEqual(Word.state.writes.map((w) => w.op), ["comment:3Start-3Start", "delete:1Whole-2Whole"]);
  onlyFinalSync(Word.state);

  Word = fakeWord(TEXTS, { mode: "Off" });
  await del(Word, { target: await range(TEXTS, 3, 4), track: false });
  assert.deepEqual(Word.state.writes.map((w) => w.op), ["comment:2End-2End", "delete:3Whole-4Whole"]);
  assert.deepEqual(Word.items.map((p) => p.text), ["Title", "Keep.", "Drop one."]);

  Word = fakeWord(TEXTS, { mode: "Off" });
  await del(Word, { target: await range(TEXTS, 0, 4), track: false });
  assert.deepEqual(Word.state.writes.map((w) => w.op), ["delete:0Whole-4Whole", "comment:bodyStart"]);
  onlyFinalSync(Word.state);
});

test("delete without marker, one paragraph by id after it moved", async () => {
  const Word = fakeWord(TEXTS);
  const id = Word.items[2].uniqueLocalId;
  Word.items.unshift(Word.items.splice(2, 1)[0]);
  const r = await del(Word, { marker: null,
    target: { type: "paragraph", paragraph: 2, expect_hash: await paragraphHash("Drop one."), id } });
  assert.deepEqual(r.old_text, ["Drop one."]);
  assert.equal(r.marker_id, null);
  assert.deepEqual(Word.state.writes.map((w) => w.op), ["delete:0Whole-0Whole"]);
});

test("refused deletes write nothing", async () => {
  const stale = fakeWord(TEXTS);
  stale.items[3].text = "Drop two, changed.";
  assert.deepEqual(await del(stale, { target: await range(TEXTS, 2, 3) }), { status: "changed", changed: [3] });

  const off = fakeWord(TEXTS, { mode: "Off" });
  assert.deepEqual(await del(off, { target: await range(TEXTS, 2, 3) }), { status: "tracking_off" });

  const table = fakeWord(["Title", { text: "cell", table: 1 }]);
  const r = await del(table, { target: await range(["Title", "cell"], 0, 1) });
  assert.deepEqual(r, { status: "unmappable", reason: "paragraph 1 is in a table" });

  for (const W of [stale, off, table]) assert.deepEqual(W.state.writes, []);
  await assert.rejects(del(fakeWord(TEXTS), { target: { type: "text", text: "x" } }), /target must be/);
});

// --- set_style ------------------------------------------------------------------------

test("set_style by localized name: styles and marker in one sync, paragraphs read back", async () => {
  const Word = fakeWord(TEXTS);
  const r = await style(Word, { style: "Zitat", target: await range(TEXTS, 1, 2) });
  assert.equal(r.status, "ok");
  assert.deepEqual(r.old_styles, ["Normal", "Normal"]);
  assert.deepEqual(r.paragraphs.map((p) => [p.index, p.style, p.text]), [[1, "Zitat", "Keep."], [2, "Zitat", "Drop one."]]);
  assert.deepEqual(Word.state.writes.map((w) => w.op), ["style=Zitat", "style=Zitat", "comment:1Content-2Content"]);
  onlyFinalSync(Word.state);
  assert.equal(r.marker_id, "C1");
  assert.equal(Word.items[0].style, "Normal");
  assert.equal(Word.items[3].style, "Normal");
});

test("set_style falls back to an English built-in name", async () => {
  const Word = fakeWord(TEXTS);
  await style(Word, { style: "Heading 2", marker: null, target: await range(TEXTS, 0, 0) });
  assert.deepEqual(Word.state.writes.map((w) => w.op), ["styleBuiltIn=Heading2"]);
});

test("unknown or character style: no_style with the paragraph styles, nothing written", async () => {
  for (const name of ["Fancy", "Strong"]) {
    const Word = fakeWord(TEXTS);
    const r = await style(Word, { style: name, target: await range(TEXTS, 0, 0) });
    assert.deepEqual(r, { status: "no_style", available: ["Normal", "Heading 1", "Zitat"] });
    assert.deepEqual(Word.state.writes, []);
  }
});

test("set_style on empty paragraphs comments the whole paragraphs", async () => {
  const texts = ["", ""];
  const Word = fakeWord(texts);
  await style(Word, { style: "Zitat", target: await range(texts, 0, 1) });
  assert.equal(Word.state.writes.at(-1).op, "comment:0Whole-1Whole");
});
