/* Text targets, the pane's half (spec §5 rule 1, A8, A10).
 *
 * The same rules as the daemon's `addressing.find_text`: exact,
 * case-sensitive, never across paragraphs, overlapping matches count. The
 * pane uses them inside its Word.run to pick the match to edit. When there is
 * not exactly one, it writes nothing and returns all matches, and the daemon
 * builds the error (`addressing.select_match`), so the messages are defined
 * once, in Python.
 */

/** [paragraph, start, end) in document order; offsets in UTF-16 code units. */
export type TextMatch = [number, number, number];

export function findText(texts: readonly string[], needle: string, withinParagraph: number | null): TextMatch[] {
  const out: TextMatch[] = [];
  if (!needle) return out;
  texts.forEach((text, index) => {
    if (withinParagraph != null && index !== withinParagraph) return;
    for (let pos = text.indexOf(needle); pos !== -1; pos = text.indexOf(needle, pos + 1)) {
      out.push([index, pos, pos + needle.length]);
    }
  });
  return out;
}

/** The match the target names, or null when the daemon must report CONFLICT_NOT_FOUND/AMBIGUOUS. */
export function selectMatch(matches: readonly TextMatch[], occurrence: number | null): TextMatch | null {
  if (occurrence != null) return occurrence >= 1 && occurrence <= matches.length ? matches[occurrence - 1] : null;
  return matches.length === 1 ? matches[0] : null;
}

/** Starts of the matches Word's search returns: left to right, never overlapping. */
export function searchStarts(text: string, needle: string): number[] {
  const out: number[] = [];
  if (!needle) return out;
  for (let pos = text.indexOf(needle); pos !== -1; pos = text.indexOf(needle, pos + needle.length)) out.push(pos);
  return out;
}

/** Word's search treats `^` as an escape (^p, ^t, ^l, ...); a line break in Paragraph.text is \v. */
export function wordSearchString(text: string): string {
  return text.replace(/\^/g, "^^").replace(/\v/g, "^l").replace(/\t/g, "^t");
}

/** Word rejects longer search strings. */
export const MAX_WORD_SEARCH = 255;

/* Visible text (D35). Live Word 16.115: Paragraph.text and Range.text include
 * tracked deletions (a deleted word, a deleted sentence, a deleted paragraph),
 * and so does Word's search. The pane therefore removes each tracked deletion
 * from Paragraph.text itself. A deletion is a span [start, end) in
 * Paragraph.text coordinates. */
export type Span = [number, number];

/** The span a deletion occupies in `text`, or null when `text` does not hold it there.
 *
 * A deletion that takes the paragraph mark reports it as a trailing "\r"
 * (B6: tracked deletion of whole paragraphs), which Paragraph.text does not
 * hold: the mark is dropped before matching, and a deleted mark alone hides
 * nothing. */
export function deletionSpan(text: string, prefixLength: number, deleted: string): Span | null {
  if (!deleted) return null;
  for (const part of [deleted, deleted.replace(/[\r\n]+$/, "")]) {
    if (text.substr(prefixLength, part.length) === part) return [prefixLength, prefixLength + part.length];
  }
  return null;
}

/** Sorted, merged spans. */
export function normalizeSpans(spans: readonly Span[]): Span[] {
  const out: Span[] = [];
  for (const [a, b] of [...spans].sort((x, y) => x[0] - y[0])) {
    const last = out[out.length - 1];
    if (last && a <= last[1]) last[1] = Math.max(last[1], b);
    else out.push([a, b]);
  }
  return out;
}

export function visibleText(text: string, spans: readonly Span[]): string {
  let out = "";
  let pos = 0;
  for (const [a, b] of spans) {
    out += text.slice(pos, a);
    pos = b;
  }
  return out + text.slice(pos);
}

/** Visible offset -> Paragraph.text offset. At a deletion boundary, `afterHidden` picks the side. */
export function toFullOffset(spans: readonly Span[], visible: number, afterHidden: boolean): number {
  let shift = 0;
  for (const [a, b] of spans) {
    const at = a - shift; // the span's position in visible coordinates
    if (at < visible || (at === visible && afterHidden)) shift += b - a;
    else break;
  }
  return visible + shift;
}

/** Paragraph.text offset -> visible offset; an offset inside a deletion moves to its start. */
export function toVisibleOffset(spans: readonly Span[], full: number): number {
  let hidden = 0;
  for (const [a, b] of spans) {
    if (full >= b) hidden += b - a;
    else if (full > a) hidden += full - a;
    else break;
  }
  return full - hidden;
}

/* Outline levels (B1). A heading is a paragraph at outline level 1-9; the
 * daemon treats anything else as body text. Word reports built-in heading
 * styles language-independently in Paragraph.styleBuiltIn ("Heading1" ...
 * "Heading9"); custom styles ("Other") need Paragraph.outlineLevel. */
export function builtInLevel(styleBuiltIn: unknown): number {
  const m = /^Heading([1-9])$/.exec(String(styleBuiltIn ?? ""));
  return m ? Number(m[1]) : 0;
}

export function outlineLevel(value: unknown): number {
  return typeof value === "number" && Number.isInteger(value) && value >= 1 && value <= 9 ? value : 0;
}

/* Paragraph and range targets (B2, D36). The same rules as the daemon's
 * `addressing.locate_paragraph` / `changed_in_range`: a uniqueLocalId only
 * locates a paragraph, its visible-text hash decides, then index + hash; a
 * range needs every hash. Answers per `backend.target_outcome`. */

/** = model.paragraph_hash: first 8 hex digits of SHA-1 over the UTF-8 visible text. */
export async function paragraphHash(text: string): Promise<string> {
  const digest = await crypto.subtle.digest("SHA-1", new TextEncoder().encode(text));
  return Array.from(new Uint8Array(digest).slice(0, 4), (b) => b.toString(16).padStart(2, "0")).join("");
}

/** One body paragraph as the guard sees it. */
export interface Row {
  id: string | null;
  hash: string;
}

export type TargetCheck =
  | { status: "ok"; start: number; end: number }
  | { status: "changed"; current_hash: string | null }
  | { status: "changed"; changed: number[] };

export class BadTarget extends Error {}

const isIndex = (v: unknown): v is number => typeof v === "number" && Number.isInteger(v) && v >= 0;

export function checkRows(rows: readonly Row[], target: unknown): TargetCheck {
  const t = (target && typeof target === "object" ? target : {}) as Record<string, unknown>;
  if (t.type === "paragraph") {
    const { paragraph: index, expect_hash: expect, id } = t;
    if (!isIndex(index) || typeof expect !== "string") throw new BadTarget("bad paragraph target");
    if (typeof id === "string") {
      const i = rows.findIndex((r) => r.id === id && r.hash === expect);
      if (i >= 0) return { status: "ok", start: i, end: i };
    }
    if (index < rows.length && rows[index].hash === expect) return { status: "ok", start: index, end: index };
    return { status: "changed", current_hash: index < rows.length ? rows[index].hash : null };
  }
  if (t.type === "paragraph_range") {
    const { start, end, expect_hashes: hashes } = t;
    if (!isIndex(start) || !isIndex(end) || end < start || !hashes || typeof hashes !== "object") {
      throw new BadTarget("bad paragraph_range target");
    }
    const expected = hashes as Record<string, unknown>;
    const changed: number[] = [];
    for (let i = start; i <= end; i++) if (i >= rows.length || rows[i].hash !== expected[String(i)]) changed.push(i);
    return changed.length ? { status: "changed", changed } : { status: "ok", start, end };
  }
  throw new BadTarget(`not a checked paragraph target: ${JSON.stringify(t.type ?? null)}`);
}

/* Lists and inline formats (B5). Reads report a paragraph's list membership
 * and its runs; insert_paragraphs writes them with Word's own list and style
 * objects. Runs come from the paragraph's OOXML: only *direct* bold/italic
 * (w:b, w:i in a run's w:rPr) counts, so a bold heading style reads as plain
 * heading text, as in Writer, where formats are read relative to the style. */

export interface Run {
  text: string;
  bold: boolean;
  italic: boolean;
}

export type ListKind = "bullet" | "number";

export interface ListInfo {
  kind: ListKind;
  level: number;
}

export interface Block {
  text: string;
  level: number;
  list: ListInfo | null;
  runs: Run[];
}

const ENTITIES: Record<string, string> = { amp: "&", lt: "<", gt: ">", quot: '"', apos: "'" };

function unescapeXml(s: string): string {
  return s.replace(/&(#x[0-9a-fA-F]+|#[0-9]+|amp|lt|gt|quot|apos);/g, (_, e: string) =>
    e[0] === "#" ? String.fromCodePoint(e[1] === "x" ? parseInt(e.slice(2), 16) : parseInt(e.slice(1), 10)) : ENTITIES[e],
  );
}

/** On unless w:val is 0/false/off. `tag` is "b" or "i" (never matches w:bCs, w:iCs, w:bdr). */
function toggle(rPr: string, tag: string): boolean {
  const m = new RegExp(`<w:${tag}(?=[\\s/>])([^>]*)>`).exec(rPr);
  if (!m) return false;
  const val = /w:val="([^"]*)"/.exec(m[1]);
  return !val || !["0", "false", "off"].includes(val[1]);
}

/** The runs of the first paragraph in `xml` (a Paragraph.getOoxml() package), or null if it holds none.
 *
 * Old properties of a tracked format change (w:rPrChange) are ignored.
 * Text comes from w:t (tracked deletions are w:delText, so they drop out),
 * w:tab (\t) and w:br/w:cr (\v, as in Paragraph.text). The caller checks
 * that the runs add up to the visible text and otherwise reports none. */
export function runsFromOoxml(xml: string): Run[] | null {
  const p = /<w:p[\s>][\s\S]*?<\/w:p>/.exec(xml);
  if (!p) return null;
  const out: Run[] = [];
  const runRe = /<w:r(?:\s[^>]*)?>([\s\S]*?)<\/w:r>/g;
  for (let m = runRe.exec(p[0]); m; m = runRe.exec(p[0])) {
    // A tracked format change keeps the *old* properties in w:rPrChange inside w:rPr (live Word
    // 16.115: switching bold off after a bold run); only the current ones count.
    const inner = m[1].replace(/<w:rPrChange[\s>][\s\S]*?<\/w:rPrChange>/g, "");
    const rPr = /<w:rPr>([\s\S]*?)<\/w:rPr>/.exec(inner);
    const bold = rPr ? toggle(rPr[1], "b") : false;
    const italic = rPr ? toggle(rPr[1], "i") : false;
    let text = "";
    const partRe = /<w:t(?:\s[^>]*)?>([\s\S]*?)<\/w:t>|<w:t(?:\s[^>]*)?\/>|<w:(tab|br|cr)(?:\s[^>]*)?\/>/g;
    for (let q = partRe.exec(inner); q; q = partRe.exec(inner)) {
      if (q[1] !== undefined) text += unescapeXml(q[1]);
      else if (q[2] === "tab") text += "\t";
      else if (q[2] === "br" || q[2] === "cr") text += "\v";
    }
    if (text) out.push({ text, bold, italic });
  }
  return out;
}

/** List kind from Word.List.levelTypes at a 0-based level: "Bullet" and "Picture" are bullets. */
export function listKindOf(levelTypes: readonly unknown[] | null | undefined, level: number): ListKind {
  const t = levelTypes && level >= 0 && level < levelTypes.length ? String(levelTypes[level]) : "Number";
  return t === "Bullet" || t === "Picture" ? "bullet" : "number";
}

/** One step per block: null = not a list item; start = begin a new Word list, with the kind
 * of each 1-based level it uses. A run of list blocks is one list unless a level is used with
 * both kinds; then a new list starts where the kind changes. */
export type ListStep = { start: true; kinds: Record<number, ListKind> } | { start: false } | null;

export function planLists(blocks: readonly Block[]): ListStep[] {
  const out: ListStep[] = [];
  let kinds: Record<number, ListKind> | null = null;
  for (const b of blocks) {
    if (!b.list || b.level) {
      out.push(null);
      kinds = null;
      continue;
    }
    const { kind, level } = b.list;
    if (kinds && (kinds[level] === undefined || kinds[level] === kind)) {
      kinds[level] = kind;
      out.push({ start: false });
    } else {
      kinds = { [level]: kind };
      out.push({ start: true, kinds });
    }
  }
  return out;
}

/** Validate blocks from the daemon (backend.block_to_wire); throws BadTarget-like errors as strings. */
export function checkBlocks(raw: unknown): Block[] {
  if (!Array.isArray(raw) || !raw.length) throw new Error("blocks must be a non-empty list");
  return raw.map((b) => {
    const o = (b && typeof b === "object" ? b : {}) as Record<string, unknown>;
    if (typeof o.text !== "string") throw new Error("bad block");
    const level = o.level == null ? 0 : o.level;
    if (typeof level !== "number" || !Number.isInteger(level) || level < 0 || level > 6) throw new Error("block level must be 0..6");
    let list: ListInfo | null = null;
    if (o.list != null) {
      const l = o.list as Record<string, unknown>;
      if ((l.kind !== "bullet" && l.kind !== "number") || typeof l.level !== "number" || !Number.isInteger(l.level) || l.level < 1 || l.level > 9) {
        throw new Error("bad block list");
      }
      list = { kind: l.kind, level: l.level };
    }
    const runs = (Array.isArray(o.runs) ? o.runs : []).map((r) => {
      const x = (r && typeof r === "object" ? r : {}) as Record<string, unknown>;
      if (typeof x.text !== "string") throw new Error("bad run");
      return { text: x.text, bold: x.bold === true, italic: x.italic === true };
    });
    if (runs.map((r) => r.text).join("") !== o.text) throw new Error("runs do not add up to the block text");
    if (/[\f\x1c-\x1e\x85\u2028\u2029]/.test(o.text)) throw new Error("a block holds a paragraph break");
    return { text: o.text, level, list: level ? null : list, runs };
  });
}

/** Word's line break in inserted text is \v, as Paragraph.text shows it. */
export function wordLineBreaks(text: string): string {
  return text.replace(/\r\n|\r|\n/g, "\v");
}
