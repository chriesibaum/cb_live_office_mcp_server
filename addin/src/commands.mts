/* Word commands the daemon calls through the task pane.
 *
 * Every command is `async (env, params) => result`. `env` carries the Office
 * globals so tests can inject a fake object model (test/commands.test.mjs).
 * No command touches Office.context.document.settings or any other state
 * stored in the document (D19), toggles track changes (D18) or writes author
 * information (F13). `replace_text` (A10) is the only command that writes.
 *
 * Paragraph hashes are computed by the daemon from `text` (one hash function
 * for both editors, D35). `text` is the visible text: live Word 16.115 puts
 * tracked deletions into `Paragraph.text` (A10), so `visibleParagraphs`
 * removes them, using each deletion's position from body.getTrackedChanges().
 */

import { REQUIRED_API, type DocumentState, type PaneInfo, type Reply } from "./protocol.mjs";
import {
  MAX_WORD_SEARCH,
  deletionSpan,
  findText,
  normalizeSpans,
  searchStarts,
  selectMatch,
  toFullOffset,
  visibleText,
  wordSearchString,
  type Span,
} from "./text.mjs";

export interface Env {
  Word: typeof Word;
  Office: typeof Office;
}

export class CommandError extends Error {
  constructor(
    public code: string,
    message: string,
  ) {
    super(message);
  }
}

const WORD_API_VERSIONS = ["1.1", "1.2", "1.3", "1.4", "1.5", "1.6", "1.7", "1.8", "1.9", "1.10", "1.11", "1.12"];

function isSetSupported(Office: typeof globalThis.Office, name: string, version: string): boolean {
  try {
    return !!Office.context.requirements.isSetSupported(name, version);
  } catch {
    return false;
  }
}

export function paneInfo(Office: typeof globalThis.Office): PaneInfo {
  const diag = (Office.context && Office.context.diagnostics) || ({} as Office.ContextInformation);
  return {
    host: diag.host != null ? String(diag.host) : null,
    platform: diag.platform != null ? String(diag.platform) : null,
    version: diag.version ?? null,
    api: WORD_API_VERSIONS.filter((v) => isSetSupported(Office, "WordApi", v)),
    required: `${REQUIRED_API.name} ${REQUIRED_API.version}`,
    supported: isSetSupported(Office, REQUIRED_API.name, REQUIRED_API.version),
  };
}

/** Human title: file name of a saved document, else its Title property, else "Untitled". */
export function titleOf(url: string | null | undefined, propertyTitle: string | null | undefined): string {
  if (url) {
    const path = url.split(/[?#]/)[0];
    const last = path.split(/[/\\]/).filter(Boolean).pop();
    if (last) {
      try {
        return decodeURIComponent(last);
      } catch {
        return last;
      }
    }
  }
  const title = (propertyTitle || "").trim();
  return title || "Untitled";
}

function trackingOn(mode: string): boolean {
  return mode !== "Off";
}

function intParam(params: Record<string, unknown>, key: string, fallback: number | null): number | null {
  const value = params[key];
  if (value == null) return fallback;
  if (typeof value !== "number" || !Number.isInteger(value) || value < 0) {
    throw new CommandError("BAD_REQUEST", `${key} must be an integer >= 0`);
  }
  return value;
}

function strParam(params: Record<string, unknown>, key: string, allowEmpty: boolean): string {
  const value = params[key];
  if (typeof value !== "string" || (!allowEmpty && !value)) {
    throw new CommandError("BAD_REQUEST", `${key} must be a ${allowEmpty ? "" : "non-empty "}string`);
  }
  return value;
}

type Params = Record<string, unknown>;

interface Visible {
  /** Paragraph.text, tracked deletions included. */
  full: string[];
  /** What the user reads: tracked deletions removed. */
  text: string[];
  /** Per paragraph, the deletions as sorted spans in `full`. */
  hidden: Span[][];
  /** Paragraphs with a deletion whose position Word did not report consistently. */
  unsure: Set<number>;
}

/** Visible text of every paragraph (D35). `paras` must have items/text,items/uniqueLocalId loaded.
 *
 * Read syncs only: one when the body has no tracked deletion, three otherwise.
 * A deletion is removed only where Paragraph.text really holds its text, so a
 * Word that leaves deletions out of Paragraph.text loses nothing. */
async function visibleParagraphs(ctx: Word.RequestContext, paras: Word.ParagraphCollection): Promise<Visible> {
  const full = paras.items.map((p) => p.text);
  const hidden: Span[][] = full.map(() => []);
  const unsure = new Set<number>();
  const changes = ctx.document.body.getTrackedChanges();
  changes.load("items/type,items/text");
  await ctx.sync();
  const deletions = changes.items.filter((c) => String(c.type) === "Deleted");
  if (deletions.length) {
    const byId = new Map(paras.items.map((p, i) => [p.uniqueLocalId, i] as const));
    const located = deletions.map((c) => {
      const range = c.getRange();
      const inParas = range.paragraphs;
      inParas.load("items/uniqueLocalId");
      return { range, inParas };
    });
    await ctx.sync();
    const probes: { index: number; part: Word.Range; prefix: Word.Range }[] = [];
    for (const { range, inParas } of located) {
      for (const p of inParas.items) {
        const index = byId.get(p.uniqueLocalId);
        if (index === undefined) continue; // not a body paragraph we list
        const para = paras.items[index];
        const part = range.intersectWithOrNullObject(para.getRange("Whole"));
        part.load("text,isNullObject");
        const prefix = para.getRange("Start").expandToOrNullObject(part.getRange("Start"));
        prefix.load("text,isNullObject");
        probes.push({ index, part, prefix });
      }
    }
    await ctx.sync();
    for (const { index, part, prefix } of probes) {
      if (part.isNullObject || !part.text) continue;
      const span = prefix.isNullObject ? null : deletionSpan(full[index], prefix.text.length, part.text);
      if (span) hidden[index].push(span);
      else unsure.add(index);
    }
  }
  const spans = hidden.map(normalizeSpans);
  return { full, text: full.map((t, i) => visibleText(t, spans[i])), hidden: spans, unsure };
}
type Command = (env: Env, params: Params) => Promise<unknown>;

export const commands: Record<string, Command> = {
  async info({ Office }) {
    return paneInfo(Office);
  },

  /** Title and tracking state; the daemon polls this when it refreshes its registry. */
  async doc_info({ Word, Office }): Promise<DocumentState & { tracking_mode: string }> {
    return Word.run(async (ctx) => {
      const doc = ctx.document;
      doc.load("changeTrackingMode");
      doc.properties.load("title");
      await ctx.sync();
      const mode = String(doc.changeTrackingMode);
      return {
        title: titleOf(Office.context.document && Office.context.document.url, doc.properties.title),
        track_changes: trackingOn(mode),
        tracking_mode: mode,
      };
    });
  },

  async get_track_changes({ Word }) {
    return Word.run(async (ctx) => {
      ctx.document.load("changeTrackingMode");
      await ctx.sync();
      const mode = String(ctx.document.changeTrackingMode);
      return { track_changes: trackingOn(mode), tracking_mode: mode };
    });
  },

  /** Paragraphs start..end (end exclusive, null = to the end) with text, style and uniqueLocalId. */
  async get_paragraphs({ Word }, params) {
    const start = intParam(params, "start", 0) as number;
    const end = intParam(params, "end", null);
    if (end != null && end < start) throw new CommandError("BAD_REQUEST", `bad paragraph interval ${start}..${end}`);
    return Word.run(async (ctx) => {
      const paras = ctx.document.body.paragraphs;
      paras.load("items/text,items/style,items/uniqueLocalId");
      await ctx.sync();
      const visible = await visibleParagraphs(ctx, paras);
      const count = paras.items.length;
      const stop = end == null ? count : Math.min(end, count);
      const out = [];
      for (let i = start; i < stop; i++) {
        const p = paras.items[i];
        out.push({ index: i, text: visible.text[i], style: p.style, id: p.uniqueLocalId || null });
      }
      return { count, paragraphs: out };
    });
  },
};

/** Text-anchored replace (spec §5 rules 1, 4, 6; A10). Answers per backend.replace_outcome.
 *
 * One Word.run: read syncs first (paragraph text and tracking, the tracked
 * deletions, the search in the chosen paragraph), then every write, the
 * replacement and its marker comment, in one final sync, so one undo removes
 * both (S1, D33). Every check that fails returns before anything is written.
 * After the write, one more read gives the paragraph's new visible text. */
async function replaceText({ Word }: Env, params: Params) {
  const needle = strParam(params, "text", false);
  const replacement = strParam(params, "new", true);
  const occurrence = params.occurrence == null ? null : (intParam(params, "occurrence", null) as number);
  const within = intParam(params, "within_paragraph", null);
  const track = params.track !== false;
  const marker = params.marker == null ? null : strParam(params, "marker", false);
  return Word.run(async (ctx) => {
    const doc = ctx.document;
    doc.load("changeTrackingMode");
    const paras = doc.body.paragraphs;
    paras.load("items/text,items/uniqueLocalId");
    await ctx.sync();
    if (track && !trackingOn(String(doc.changeTrackingMode))) return { status: "tracking_off" };
    const visible = await visibleParagraphs(ctx, paras);
    const matches = findText(visible.text, needle, within);
    const chosen = selectMatch(matches, occurrence);
    if (!chosen) return { status: "no_match", matches };
    const [index, start, end] = chosen;
    if (visible.unsure.has(index)) {
      return { status: "unmappable", reason: "Word did not report where this paragraph's tracked deletions are" };
    }
    // Word's search sees Paragraph.text, deletions included: find the same match there.
    const spans = visible.hidden[index];
    const fullStart = toFullOffset(spans, start, true);
    if (toFullOffset(spans, end, false) - fullStart !== end - start) {
      return { status: "unmappable", reason: "the text spans a tracked deletion" };
    }
    const search = wordSearchString(needle);
    if (search.length > MAX_WORD_SEARCH) {
      return { status: "unmappable", reason: `Word searches at most ${MAX_WORD_SEARCH} characters` };
    }
    const para = paras.items[index];
    const found = para.search(search, { matchCase: true, matchWildcards: false });
    found.load("items/text");
    await ctx.sync();
    const starts = searchStarts(visible.full[index], needle);
    if (found.items.length !== starts.length || found.items.some((r) => r.text !== needle)) {
      return { status: "unmappable", reason: "Word's search does not see this text as it is shown" };
    }
    const k = starts.indexOf(fullStart);
    if (k < 0) return { status: "unmappable", reason: "the match overlaps another one" };
    const target = found.items[k];
    // --- writes: nothing below syncs until the single final sync ---
    let comment: Word.Comment | null = null;
    if (replacement === "") {
      // Nothing new to anchor on: comment the removed text, which stays visible as a tracked deletion.
      if (marker != null) comment = target.insertComment(marker);
      target.insertText("", "Replace");
    } else {
      const inserted = target.insertText(replacement, "Replace");
      if (marker != null) comment = inserted.insertComment(marker);
    }
    if (comment) comment.load("id");
    doc.load("changeTrackingMode");
    await ctx.sync();
    // --- reads only from here ---
    const after = doc.body.paragraphs;
    after.load("items/text,items/style,items/uniqueLocalId");
    await ctx.sync();
    const now = await visibleParagraphs(ctx, after);
    const p = after.items[index];
    return {
      status: "ok",
      paragraph: index,
      old_text: needle,
      text: now.text[index],
      style: p.style,
      id: p.uniqueLocalId || null,
      tracked: trackingOn(String(doc.changeTrackingMode)),
      marker_id: comment ? comment.id : null,
    };
  });
}

commands.replace_text = replaceText;


export async function dispatch(env: Env, method: string, params: unknown): Promise<Reply> {
  const fn = Object.prototype.hasOwnProperty.call(commands, method) ? commands[method] : undefined;
  if (!fn) return { error: { code: "UNKNOWN_METHOD", message: `unknown method ${method}` } };
  try {
    const p = params && typeof params === "object" ? (params as Params) : {};
    return { result: await fn(env, p) };
  } catch (e) {
    const err = e as { code?: unknown; message?: unknown; debugInfo?: unknown };
    const code = e instanceof CommandError ? e.code : "PANE_ERROR";
    const debug = err && err.debugInfo ? ` ${JSON.stringify(err.debugInfo)}` : "";
    return { error: { code, message: `${(err && err.message) || String(e)}${debug}` } };
  }
}
