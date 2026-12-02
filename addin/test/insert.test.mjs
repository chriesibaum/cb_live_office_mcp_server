// Run: npm test (from addin/). B5 in the pane: insert_paragraphs and format reads against a fake Word.
//
// The fake copies style and list membership into a new paragraph, as Word
// does, and records the sync count of every write, so the tests check that
// all writes go into one final sync (one undo step, D33) and that a refused
// insert writes nothing.
import test from "node:test";
import assert from "node:assert/strict";
import { commands, dispatch } from "../../src/cb_live_office_mcp_server/word_addin/commands.mjs";
import {
  checkBlocks, listKindOf, paragraphHash, planLists, runsFromOoxml,
} from "../../src/cb_live_office_mcp_server/word_addin/text.mjs";

const forbiddenSettings = new Proxy({}, {
  get(_, prop) { throw new Error(`document.settings.${String(prop)} touched`); },
  set(_, prop) { throw new Error(`document.settings.${String(prop)} written`); },
});
const Office = { context: { document: { url: "", settings: forbiddenSettings } } };
const MARKER = "[Calvin & Hobbes] edited";
let seq = 0;

function fakeWord(specs, { mode = "TrackAll", onSync } = {}) {
  const state = { syncs: 0, writes: [], comments: [], lists: [] };
  const write = (op) => state.writes.push({ op, sync: state.syncs });
  const items = [];

  function xmlOf(p) {
    const runs = p.runs.map((r) => `<w:r>${r.bold || r.italic ? `<w:rPr>${r.bold ? "<w:b/>" : ""}${r.italic ? "<w:i/>" : ""}</w:rPr>` : ""}<w:t xml:space="preserve">${r.text.replace(/&/g, "&amp;").replace(/</g, "&lt;")}</w:t></w:r>`);
    return `<pkg:package><w:body><w:p><w:pPr><w:rPr><w:b/></w:rPr></w:pPr>${runs.join("")}</w:p></w:body></pkg:package>`;
  }

  class Para {
    constructor({ text = "", style = "Normal", styleBuiltIn = "Normal", list = null, runs = null, table = 0 }) {
      this.runs = runs || (text ? [{ text, bold: false, italic: false }] : []);
      this._style = style;
      this._styleBuiltIn = styleBuiltIn;
      this.list = list;
      this.tableNestingLevel = table;
      this.uniqueLocalId = `P${++seq}`;
    }
    get text() { return this.runs.map((r) => r.text).join(""); }
    get style() { return this._style; }
    // Live Word 16.115: applying a paragraph style removes the paragraph from its list.
    set style(v) { write(`style=${v}`); this._style = v; this._styleBuiltIn = "Other"; this.list = null; }
    get styleBuiltIn() { return this._styleBuiltIn; }
    set styleBuiltIn(v) { write(`styleBuiltIn=${v}`); this._styleBuiltIn = v; this._style = v; this.list = null; }
    get isListItem() { return !!this.list; }
    get font() {
      const all = (k) => (this.runs.every((r) => r[k]) ? true : this.runs.some((r) => r[k]) ? null : false);
      return { bold: all("bold"), italic: all("italic"), load() {} };
    }
    get listItem() {
      const p = this;
      if (!p.list) throw new Error("ItemNotFound: Paragraph.listItem"); // as live Word
      return { set level(v) { write(`level=${v}`); p.list.level = v; } };
    }
    get listItemOrNullObject() { return { level: this.list?.level ?? 0, isNullObject: !this.list, load() {} }; }
    get listOrNullObject() { return { levelTypes: this.list?.L.types ?? [], isNullObject: !this.list, load() {} }; }
    load() {}
    getOoxml() { return { value: xmlOf(this) }; }
    insertParagraph(text, where) {
      write(`insertParagraph:${where}`);
      const p = new Para({ text, style: this._style, styleBuiltIn: this._styleBuiltIn,
        list: this.list ? { L: this.list.L, level: this.list.level } : null });
      items.splice(items.indexOf(this) + (where === "After" ? 1 : 0), 0, p);
      return p;
    }
    detachFromList() {
      write("detachFromList");
      if (!this.list) throw new Error("ItemNotFound");
      this.list = null;
    }
    startNewList() {
      write("startNewList");
      if (this.list) throw new Error("already a list item");
      const L = {
        types: Array(9).fill("Number"),
        setLevelBullet(l) { write(`bullet:${l}`); L.types[l] = "Bullet"; },
        setLevelNumbering(l) { write(`number:${l}`); L.types[l] = "Number"; },
        insertParagraph(text, where) {
          assert.equal(where, "End");
          const last = items.filter((p) => p.list && p.list.L === L).pop();
          return last.insertParagraph(text, "After");
        },
      };
      state.lists.push(L);
      this.list = { L, level: 0 };
      return L;
    }
    insertText(text, where) {
      assert.equal(where, "End");
      write("insertText");
      const prev = this.runs[this.runs.length - 1];
      const run = { text, bold: prev ? prev.bold : false, italic: prev ? prev.italic : false }; // Word extends formats
      this.runs.push(run);
      const runs = [run];
      const rangeOf = (rs) => ({
        font: { set bold(v) { write(`bold=${v}`); run.bold = v; }, set italic(v) { write(`italic=${v}`); run.italic = v; } },
        set hyperlink(url) { write(`hyperlink=${url}:${rs.map((x) => x.text).join("")}`); rs.forEach((x) => { x.link = url; }); },
        expandTo(other) { return rangeOf([...rs, ...other.runs]); },
        runs: rs,
      });
      return rangeOf(runs);
    }
    getRange(part) {
      const p = this;
      return {
        para: p,
        getHyperlinkRanges() { return { items: [], load() {} }; },
        expandTo(other) {
          return {
            insertComment(text) {
              write("insertComment");
              const c = { id: `C${state.comments.length + 1}`, text, from: p, to: other.para, part, load() {} };
              state.comments.push(c);
              return c;
            },
          };
        },
      };
    }
  }

  for (const s of specs) items.push(new Para(typeof s === "string" ? { text: s } : s));
  const doc = {
    changeTrackingMode: mode,
    body: { paragraphs: { items, load() {} }, getTrackedChanges: () => ({ items: [], load() {} }) },
    load() {},
  };
  return { state, items, run: async (fn) => fn({ document: doc, sync: async () => { onSync?.(state); state.syncs++; } }) };
}

const block = (text, { level = 0, list = null, runs = null } = {}) => ({
  text, level, list, runs: runs || (text ? [{ text, bold: false, italic: false }] : []),
});

async function insert(Word, params) {
  return commands.insert_paragraphs({ Word, Office }, { marker: MARKER, track: true, ...params });
}

function onlyFinalSync(state) {
  assert.ok(state.writes.length > 0);
  assert.equal(new Set(state.writes.map((w) => w.sync)).size, 1, JSON.stringify(state.writes));
}

// --- pure helpers ------------------------------------------------------------------

test("runsFromOoxml reads direct bold/italic, tabs, breaks and entities; deletions drop out", () => {
  const xml = `<w:document><w:body><w:p><w:pPr><w:rPr><w:b/></w:rPr></w:pPr>`
    + `<w:r><w:t>A &amp; </w:t></w:r><w:r><w:rPr><w:b/><w:bCs/></w:rPr><w:t>bold</w:t></w:r>`
    + `<w:del><w:r><w:delText>gone</w:delText></w:r></w:del>`
    + `<w:ins><w:r><w:rPr><w:i w:val="1"/><w:b w:val="0"/></w:rPr><w:tab/><w:t>it</w:t><w:br/></w:r></w:ins>`
    + `</w:p></w:body></w:document>`;
  assert.deepEqual(runsFromOoxml(xml), [
    { text: "A & ", bold: false, italic: false },
    { text: "bold", bold: true, italic: false },
    { text: "\tit\v", bold: false, italic: true },
  ]);
  assert.equal(runsFromOoxml("<w:body/>"), null);
  // Live Word 16.115 with tracking on: bold switched off keeps the old <w:b/> in w:rPrChange.
  const tracked = `<w:p><w:r><w:rPr><w:b/><w:rPrChange w:id="1" w:author="A"><w:rPr/></w:rPrChange></w:rPr><w:t>every</w:t></w:r>`
    + `<w:r><w:rPr><w:rPrChange w:id="2" w:author="A"><w:rPr><w:b/><w:i/></w:rPr></w:rPrChange></w:rPr><w:t> system:</w:t></w:r></w:p>`;
  assert.deepEqual(runsFromOoxml(tracked), [
    { text: "every", bold: true, italic: false }, { text: " system:", bold: false, italic: false },
  ]);
});

test("listKindOf and planLists: one Word list per run of list items, a new one where a level changes kind", () => {
  assert.equal(listKindOf(["Bullet", "Number"], 0), "bullet");
  assert.equal(listKindOf(["Bullet", "Number"], 1), "number");
  assert.equal(listKindOf(["Picture"], 0), "bullet");
  const b = (kind, level) => block("x", { list: { kind, level } });
  assert.deepEqual(planLists([b("bullet", 1), b("number", 2), b("bullet", 1), block("p"), b("number", 1), b("bullet", 1)]), [
    { start: true, kinds: { 1: "bullet", 2: "number" } }, { start: false }, { start: false }, null,
    { start: true, kinds: { 1: "number" } }, { start: true, kinds: { 1: "bullet" } },
  ]);
  assert.deepEqual(planLists([block("# h", { level: 1, list: { kind: "bullet", level: 1 } })]), [null]);
});

test("checkBlocks refuses malformed blocks", () => {
  assert.throws(() => checkBlocks([]), /non-empty/);
  assert.throws(() => checkBlocks([{ text: "ab", runs: [{ text: "a" }] }]), /add up/);
  assert.throws(() => checkBlocks([block("x", { level: 7 })]), /level/);
  assert.throws(() => checkBlocks([block("a b")]), /paragraph break/);
  assert.deepEqual(checkBlocks([block("h", { level: 2, list: { kind: "bullet", level: 1 } })])[0].list, null);
});

// --- insert_paragraphs -----------------------------------------------------------------

for (const [phase, code] of [
  ["preflight", "PANE_ERROR"], ["write", "EDIT_OUTCOME_UNKNOWN"], ["readback", "EDIT_APPLIED_RESULT_UNAVAILABLE"],
]) {
  test(`insertion reports the right outcome when ${phase} fails`, async () => {
    const Word = fakeWord(["Anchor"], { onSync({ writes, syncs }) {
      const current = !writes.length ? "preflight" : writes.at(-1).sync === syncs ? "write" : "readback";
      if (current === phase) throw new Error(`failed during ${phase}`);
    } });
    const { error } = await dispatch({ Word, Office }, "insert_paragraphs", {
      anchor: { type: "text", text: "Anchor" }, where: "after", blocks: [block("New")], marker: MARKER,
    });
    assert.equal(error.code, code);
    assert.match(error.message, new RegExp(`failed during ${phase}`));
    if (phase === "readback") assert.deepEqual(Word.items.map((p) => p.text), ["Anchor", "New"]);
  });
}

test("an expired insertion queues neither paragraphs nor a marker", async () => {
  const Word = fakeWord(["Anchor"]);
  await assert.rejects(commands.insert_paragraphs({ Word, deadline: Date.now() - 1 }, {
    anchor: { type: "text", text: "Anchor" }, where: "after", blocks: [block("Late")], marker: MARKER,
  }), { code: "EDITOR_BUSY" });
  assert.deepEqual(Word.state.writes, []);
});

test("inserts headings, nested lists and emphasis after a heading in one final sync", async () => {
  const Word = fakeWord([{ text: "Intro", styleBuiltIn: "Heading1", style: "Heading 1" }, "Body text."]);
  const blocks = [
    block("Steps for every system:", { runs: [
      { text: "Steps for ", bold: false, italic: false }, { text: "every", bold: true, italic: false },
      { text: " system:", bold: false, italic: false }] }),
    block("first", { list: { kind: "bullet", level: 1 } }),
    block("nested", { list: { kind: "number", level: 2 } }),
    block("second", { list: { kind: "bullet", level: 1 } }),
    block("Next", { level: 2 }),
  ];
  const r = await insert(Word, { anchor: { type: "text", text: "Intro" }, where: "after", blocks });
  onlyFinalSync(Word.state);
  assert.ok(!Word.state.writes.some((w) => w.op === "detachFromList"));
  assert.equal(r.status, "ok");
  assert.equal(r.tracked, true);
  assert.equal(r.marker_id, "C1");
  assert.deepEqual(Word.items.map((p) => p.text), ["Intro", "Steps for every system:", "first", "nested", "second", "Next", "Body text."]);
  assert.deepEqual(r.paragraphs.map((p) => [p.index, p.text, p.level]), [
    [1, "Steps for every system:", 0], [2, "first", 0], [3, "nested", 0], [4, "second", 0], [5, "Next", 2],
  ]);
  // Body text after a heading: Normal, not the heading's style.
  assert.equal(Word.items[1].styleBuiltIn, "Normal");
  assert.deepEqual(r.paragraphs[0].runs, [
    { text: "Steps for ", bold: false, italic: false }, { text: "every", bold: true, italic: false },
    { text: " system:", bold: false, italic: false },
  ]);
  // One list, levels and kinds as written; the heading after it left the list.
  assert.equal(Word.state.lists.length, 1);
  assert.deepEqual(r.paragraphs.slice(1, 4).map((p) => p.list), [
    { kind: "bullet", level: 1 }, { kind: "number", level: 2 }, { kind: "bullet", level: 1 },
  ]);
  assert.equal(Word.items[5].list, null);
  assert.equal(r.paragraphs[4].list, undefined);
  const [c] = Word.state.comments;
  assert.equal(c.text, MARKER);
  assert.equal(c.from, Word.items[1]);
  assert.equal(c.to, Word.items[5]);
});

test("before a paragraph anchor; body text takes the anchor's style; a list anchor is left", async () => {
  const Word = fakeWord([
    "Title", { text: "Quote", style: "Zitat", styleBuiltIn: "Other" },
    { text: "item", style: "List Paragraph", styleBuiltIn: "ListParagraph" },
  ]);
  Word.items[2].list = { L: { types: ["Bullet"] }, level: 0 };
  const hash = await paragraphHash("Quote");
  const r = await insert(Word, { anchor: { type: "paragraph", paragraph: 1, expect_hash: hash }, where: "before",
    blocks: [block("one"), block("two")] });
  assert.deepEqual(Word.items.map((p) => p.text), ["Title", "one", "two", "Quote", "item"]);
  assert.deepEqual(r.paragraphs.map((p) => [p.index, p.style]), [[1, "Zitat"], [2, "Zitat"]]);

  const r2 = await insert(Word, { anchor: { type: "text", text: "item" }, where: "after", blocks: [block("plain")] });
  assert.equal(r2.paragraphs[0].index, 5);
  assert.equal(Word.items[5].list, null, "applying Normal dropped the copied list membership");
  assert.equal(Word.items[5].styleBuiltIn, "Normal");
});

test("a plain run after a bold one switches bold off; line breaks become \\v", async () => {
  const Word = fakeWord(["A"]);
  await insert(Word, { anchor: { type: "text", text: "A" }, where: "after", marker: null, blocks: [
    block("xy\nz", { runs: [{ text: "x", bold: true, italic: false }, { text: "y\nz", bold: false, italic: false }] }),
  ] });
  assert.deepEqual(Word.items[1].runs, [{ text: "x", bold: true, italic: false }, { text: "y\vz", bold: false, italic: false }]);
  assert.ok(!Word.state.writes.some((w) => w.op === "insertComment"));
});

test("neighbouring runs with one link get one hyperlink, in the final sync (L1)", async () => {
  const Word = fakeWord(["A"]);
  await insert(Word, { anchor: { type: "text", text: "A" }, where: "after", blocks: [
    block("New linked text, top.", { runs: [
      { text: "New ", bold: false, italic: false }, { text: "linked ", bold: false, italic: false, link: "https://x.org/" },
      { text: "text", bold: true, italic: false, link: "https://x.org/" }, { text: ", ", bold: false, italic: false },
      { text: "top", bold: false, italic: false, link: "#top" }, { text: ".", bold: false, italic: false }] }),
  ] });
  onlyFinalSync(Word.state);
  assert.deepEqual(Word.state.writes.filter((w) => w.op.startsWith("hyperlink")).map((w) => w.op),
    ["hyperlink=https://x.org/:linked text", "hyperlink=#top:top"]);
});

test("refusals write nothing", async () => {
  const Word = fakeWord(["one", "one", { text: "cell", table: 1 }]);
  assert.deepEqual(await insert(Word, { anchor: { type: "text", text: "one" }, where: "after", blocks: [block("x")] }),
    { status: "no_match", matches: [[0, 0, 3], [1, 0, 3]] });
  const r = await insert(Word, { anchor: { type: "paragraph", paragraph: 0, expect_hash: "00000000" }, where: "after",
    blocks: [block("x")] });
  assert.equal(r.status, "changed");
  assert.equal(r.current_hash, await paragraphHash("one"));
  assert.equal((await insert(Word, { anchor: { type: "text", text: "cell" }, where: "after", blocks: [block("x")] })).status,
    "unmappable");
  const off = fakeWord(["one"], { mode: "Off" });
  assert.deepEqual(await insert(off, { anchor: { type: "text", text: "one" }, where: "after", blocks: [block("x")] }),
    { status: "tracking_off" });
  assert.deepEqual([...Word.state.writes, ...off.state.writes], []);
  await assert.rejects(insert(Word, { anchor: { type: "selection" }, where: "after", blocks: [block("x")] }), /anchor/);
  await assert.rejects(insert(Word, { anchor: { type: "text", text: "one" }, where: "inside", blocks: [block("x")] }), /where/);
});

test("get_paragraphs with formats reports lists and direct runs; without, nothing extra", async () => {
  const Word = fakeWord([
    { text: "Head", styleBuiltIn: "Heading1", style: "Heading 1" },
    { runs: [{ text: "a ", bold: false, italic: false }, { text: "b", bold: false, italic: true }] },
    { text: "item", style: "List Paragraph", styleBuiltIn: "ListParagraph" },
  ]);
  Word.items[2].list = { L: { types: ["Number", "Bullet"] }, level: 1 };
  const plain = await commands.get_paragraphs({ Word, Office }, {});
  assert.ok(plain.paragraphs.every((p) => !("runs" in p) && !("list" in p)));
  const r = await commands.get_paragraphs({ Word, Office }, { formats: true });
  assert.equal(r.paragraphs[0].runs, undefined, "the paragraph mark's bold is not text");
  assert.deepEqual(r.paragraphs[1].runs, [{ text: "a ", bold: false, italic: false }, { text: "b", bold: false, italic: true }]);
  assert.deepEqual(r.paragraphs[2].list, { kind: "bullet", level: 2 });
});
