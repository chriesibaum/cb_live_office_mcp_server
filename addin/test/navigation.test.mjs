// Run: npm test (from addin/). B1 in the pane: outline levels and get_selection against a fake Word.
//
// Like live Word 16.115, Paragraph.text in the fake includes tracked deletions;
// a paragraph lists its deleted spans in Paragraph.text coordinates.
import test from "node:test";
import assert from "node:assert/strict";
import { commands } from "../../src/cb_live_office_mcp_server/word_addin/commands.mjs";
import { builtInLevel, outlineLevel, toVisibleOffset } from "../../src/cb_live_office_mcp_server/word_addin/text.mjs";

const forbiddenSettings = new Proxy({}, {
  get(_, prop) { throw new Error(`document.settings.${String(prop)} touched`); },
  set(_, prop) { throw new Error(`document.settings.${String(prop)} written`); },
});
const Office = { context: { document: { url: "", settings: forbiddenSettings } } };

/** paras: {text, style?, builtIn?, outline?, hidden?, id?, body?: false}. selection: [[p, off], [p, off]]
 * in Paragraph.text coordinates; body: false marks a paragraph outside the body (e.g. a comment). */
function fakeWord(paras, { selection = [[0, 0], [0, 0]], refuseOutline = false } = {}) {
  const state = { syncs: 0, writes: [], outlineLoads: 0, pendingOutline: false };
  const items = paras.map((p, i) => {
    const para = {
      text: p.text,
      hidden: p.hidden || [],
      style: p.style || "Normal",
      styleBuiltIn: p.builtIn || "Normal",
      uniqueLocalId: p.id || `P${i}`,
      load(what) {
        if (what === "outlineLevel") {
          state.outlineLoads++;
          state.pendingOutline = true;
        }
      },
      getRange(where) {
        if (where === "Start") {
          return {
            expandToOrNullObject(to) {
              assert.equal(to.para, para, "a prefix is measured inside its own paragraph");
              return { text: para.text.slice(0, to.off), isNullObject: false, load() {} };
            },
          };
        }
        return { whole: para };
      },
      select() { state.writes.push("select"); },
    };
    if (p.outline !== undefined) para.outlineLevel = p.outline;
    return para;
  });
  const body = items.filter((_, i) => paras[i].body !== false);
  const pos = ([p, off]) => ({ para: items[p], off });
  const doc = {
    body: {
      paragraphs: { items: body, load() {} },
      getTrackedChanges() {
        const changes = body.flatMap((para) => para.hidden.map(([a, b]) => ({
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
    getSelection() {
      const [from, to] = selection;
      return {
        paragraphs: { items: items.slice(from[0], to[0] + 1), load() {} },
        getRange: (where) => (where === "Start" ? pos(from) : pos(to)),
        insertText() { state.writes.push("insertText"); },
        select() { state.writes.push("select"); },
      };
    },
    load() {},
  };
  return {
    state,
    run: async (fn) => fn({
      document: doc,
      sync: async () => {
        state.syncs++;
        if (state.pendingOutline && refuseOutline) {
          state.pendingOutline = false;
          throw new Error("GeneralException: outlineLevel");
        }
        state.pendingOutline = false;
      },
    }),
  };
}

const env = (Word) => ({ Word, Office });

test("helpers: built-in heading names, outline levels, visible offsets", () => {
  assert.equal(builtInLevel("Heading1"), 1);
  assert.equal(builtInLevel("Heading9"), 9);
  assert.equal(builtInLevel("Normal"), 0);
  assert.equal(builtInLevel("Other"), 0);
  assert.equal(builtInLevel(undefined), 0);
  assert.deepEqual([outlineLevel(3), outlineLevel(10), outlineLevel(0), outlineLevel("2")], [3, 0, 0, 0]);
  // "ab[cd]ef": deletion [2, 4)
  assert.deepEqual([0, 2, 3, 4, 6].map((o) => toVisibleOffset([[2, 4]], o)), [0, 2, 2, 2, 4]);
});

test("levels: built-in headings without an extra sync, localized names still count", async () => {
  const Word = fakeWord([
    { text: "Einleitung", style: "Überschrift 1", builtIn: "Heading1" },
    { text: "Detail", style: "Überschrift 3", builtIn: "Heading3" },
    { text: "Body." },
  ]);
  const { paragraphs } = await commands.get_paragraphs(env(Word), {});
  assert.deepEqual(paragraphs.map((p) => [p.style, p.level]), [["Überschrift 1", 1], ["Überschrift 3", 3], ["Normal", 0]]);
  assert.equal(Word.state.outlineLoads, 0);
  assert.equal(Word.state.syncs, 2, "paragraphs, tracked changes");
});

test("levels: custom styles use outlineLevel; a Word that refuses it gives body text", async () => {
  const paras = [
    { text: "Chapter", style: "My Chapter", builtIn: "Other", outline: 1 },
    { text: "Quote", style: "Quote", builtIn: "Other", outline: 10 },
    { text: "Sub", style: "Heading 2", builtIn: "Heading2" },
  ];
  const ok = await commands.get_paragraphs(env(fakeWord(paras)), {});
  assert.deepEqual(ok.paragraphs.map((p) => p.level), [1, 0, 2]);
  const refused = await commands.get_paragraphs(env(fakeWord(paras, { refuseOutline: true })), {});
  assert.deepEqual(refused.paragraphs.map((p) => p.level), [0, 0, 2]);
  assert.deepEqual(refused.paragraphs.map((p) => p.text), ["Chapter", "Quote", "Sub"]);
});

const DOC = [
  { text: "Title", style: "Heading 1", builtIn: "Heading1" },
  { text: "The quick brown fox." },
  { text: "Jumps over the dog." },
];

test("get_selection: a selection inside one paragraph", async () => {
  const Word = fakeWord(DOC, { selection: [[1, 4], [1, 9]] });
  const sel = await commands.get_selection(env(Word), {});
  assert.deepEqual(sel, {
    status: "ok", start_paragraph: 1, end_paragraph: 1, before: "The ", after: " brown fox.",
    paragraphs: [{ index: 1, text: "The quick brown fox.", style: "Normal", level: 0, id: "P1" }],
  });
  assert.deepEqual(Word.state.writes, [], "reading the selection never selects or writes");
});

test("get_selection: a cursor, and a selection across paragraphs", async () => {
  const cursor = await commands.get_selection(env(fakeWord(DOC, { selection: [[2, 6], [2, 6]] })), {});
  assert.equal(cursor.before, "Jumps ");
  assert.equal(cursor.after, "over the dog.");
  const multi = await commands.get_selection(env(fakeWord(DOC, { selection: [[0, 2], [2, 5]] })), {});
  assert.equal(multi.start_paragraph, 0);
  assert.equal(multi.end_paragraph, 2);
  assert.equal(multi.before, "Ti");
  assert.equal(multi.after, " over the dog.");
  assert.deepEqual(multi.paragraphs.map((p) => [p.index, p.level]), [[0, 1], [1, 0], [2, 0]]);
});

test("get_selection: offsets skip tracked deletions; a selection past the paragraph mark is clamped", async () => {
  // Paragraph.text "The lazy dog." shows as "The dog." ("lazy " deleted at [4, 9)).
  const doc = [{ text: "The lazy dog.", hidden: [[4, 9]] }, { text: "End." }];
  const sel = await commands.get_selection(env(fakeWord(doc, { selection: [[0, 9], [0, 12]] })), {});
  assert.equal(sel.paragraphs[0].text, "The dog.");
  assert.equal(sel.before, "The ");
  assert.equal(sel.after, ".");
  const inside = await commands.get_selection(env(fakeWord(doc, { selection: [[0, 6], [0, 6]] })), {});
  assert.equal(inside.before, "The ", "a cursor inside deleted text sits at the deletion's start");
  const whole = await commands.get_selection(env(fakeWord(doc, { selection: [[1, 0], [1, 5]] })), {});
  assert.equal(whole.before, "");
  assert.equal(whole.after, "", "End. plus its paragraph mark");
});

test("get_selection: outside the body is reported, not guessed", async () => {
  const doc = [...DOC, { text: "A comment.", body: false, id: "C1" }];
  const sel = await commands.get_selection(env(fakeWord(doc, { selection: [[3, 0], [3, 2]] })), {});
  assert.equal(sel.status, "outside");
  assert.match(sel.reason, /not in a body paragraph/);
});
