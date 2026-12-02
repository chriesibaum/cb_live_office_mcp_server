/* Word commands the daemon calls through the task pane.
 *
 * Every command is `async (env, params) => result`. `env` carries the Office
 * globals so tests can inject a fake object model (test/commands.test.mjs).
 * No command touches Office.context.document.settings or any other state
 * stored in the document (D19), toggles track changes (D18) or writes author
 * information (F13). `replace_text` (A10), `replace_selection` (B3),
 * `insert_paragraphs` (B5), `delete_paragraphs`, `set_style` (B6), `set_link` (L1),
 * `add_comment` (B7, replies B8) and `resolve_comment` (B8) are the only
 * commands that write; `list_comments` (B7)
 * reads comments, replies and resolved state;
 * `get_selection` (B1) reads the selection and never moves it. `check_target`
 * (B2) checks a paragraph or range target on uniqueLocalId and visible-text
 * hash, as edits (B5, B6) do inside their Word.run. `cursor_show` and
 * `cursor_clear` (B10) change the pane DOM only and call no Word API;
 * `jumpTo` (not a daemon command) selects the cursor's paragraph and runs
 * only when the user clicks **Jump to**.
 *
 * Paragraph hashes are computed by the daemon from `text` (one hash function
 * for both editors, D35). `text` is the visible text: live Word 16.115 puts
 * tracked deletions into `Paragraph.text` (A10), so `visibleParagraphs`
 * removes them, using each deletion's position from body.getTrackedChanges().
 */
import { REQUIRED_API } from "./protocol.mjs";
import { BadTarget, charLinks, linkOoxml, rawRunsFromOoxml, checkLinkUrl, planLink, MAX_WORD_SEARCH, builtInLevel, checkBlocks, checkRows, deletionSpan, findText, listKindOf, normalizeSpans, outlineLevel, paragraphHash, planLists, runsFromOoxml, searchStarts, selectMatch, toFullOffset, toVisibleOffset, visibleText, wordLineBreaks, wordSearchString, } from "./text.mjs";
import { jumpIndex, parseCursor } from "./cursor.mjs";
export class CommandError extends Error {
    code;
    constructor(code, message) {
        super(message);
        this.code = code;
    }
}
const WORD_API_VERSIONS = ["1.1", "1.2", "1.3", "1.4", "1.5", "1.6", "1.7", "1.8", "1.9", "1.10", "1.11", "1.12"];
function isSetSupported(Office, name, version) {
    try {
        return !!Office.context.requirements.isSetSupported(name, version);
    }
    catch {
        return false;
    }
}
export function paneInfo(Office) {
    const diag = (Office.context && Office.context.diagnostics) || {};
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
export function titleOf(url, propertyTitle) {
    if (url) {
        const path = url.split(/[?#]/)[0];
        const last = path.split(/[/\\]/).filter(Boolean).pop();
        if (last) {
            try {
                return decodeURIComponent(last);
            }
            catch {
                return last;
            }
        }
    }
    const title = (propertyTitle || "").trim();
    return title || "Untitled";
}
function trackingOn(mode) {
    return mode !== "Off";
}
function intParam(params, key, fallback) {
    const value = params[key];
    if (value == null)
        return fallback;
    if (typeof value !== "number" || !Number.isInteger(value) || value < 0) {
        throw new CommandError("BAD_REQUEST", `${key} must be an integer >= 0`);
    }
    return value;
}
function strParam(params, key, allowEmpty) {
    const value = params[key];
    if (typeof value !== "string" || (!allowEmpty && !value)) {
        throw new CommandError("BAD_REQUEST", `${key} must be a ${allowEmpty ? "" : "non-empty "}string`);
    }
    return value;
}
async function syncWrite(ctx, progress) {
    if (progress)
        progress.phase = "sent";
    await ctx.sync();
    if (progress)
        progress.phase = "applied";
}
function checkDeadline(deadline) {
    if (deadline !== undefined && Date.now() >= deadline) {
        throw new CommandError("EDITOR_BUSY", "The Word edit expired before writing; nothing was changed.");
    }
}
/** Visible text of every paragraph (D35). `paras` must have items/text,items/uniqueLocalId loaded.
 *
 * Read syncs only: one when the body has no tracked deletion, three otherwise.
 * A deletion is removed only where Paragraph.text really holds its text, so a
 * Word that leaves deletions out of Paragraph.text loses nothing. */
async function visibleParagraphs(ctx, paras) {
    const full = paras.items.map((p) => p.text);
    const hidden = full.map(() => []);
    const unsure = new Set();
    const changes = ctx.document.body.getTrackedChanges();
    changes.load("items/type,items/text");
    await ctx.sync();
    const deletions = changes.items.filter((c) => String(c.type) === "Deleted");
    if (deletions.length) {
        const byId = new Map(paras.items.map((p, i) => [p.uniqueLocalId, i]));
        const located = deletions.map((c) => {
            const range = c.getRange();
            const inParas = range.paragraphs;
            inParas.load("items/uniqueLocalId");
            return { range, inParas };
        });
        await ctx.sync();
        const probes = [];
        for (const { range, inParas } of located) {
            for (const p of inParas.items) {
                const index = byId.get(p.uniqueLocalId);
                if (index === undefined)
                    continue; // not a body paragraph we list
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
            if (part.isNullObject || !part.text)
                continue;
            const span = prefix.isNullObject ? null : deletionSpan(full[index], prefix.text.length, part.text);
            if (span)
                hidden[index].push(span);
            else
                unsure.add(index);
        }
    }
    const spans = hidden.map(normalizeSpans);
    return { full, text: full.map((t, i) => visibleText(t, spans[i])), hidden: spans, unsure };
}
/** Outline level per paragraph (`paras` must have items/styleBuiltIn loaded).
 *
 * Built-in headings need no extra sync. Only when a custom style is present
 * is Paragraph.outlineLevel loaded, in its own sync: if this Word refuses it,
 * custom styles count as body text instead of failing the read. */
async function outlineLevels(ctx, paras) {
    const levels = paras.items.map((p) => builtInLevel(p.styleBuiltIn));
    const custom = paras.items.flatMap((p, i) => (String(p.styleBuiltIn) === "Other" ? [i] : []));
    if (custom.length) {
        try {
            for (const i of custom)
                paras.items[i].load("outlineLevel");
            await ctx.sync();
            for (const i of custom)
                levels[i] = outlineLevel(paras.items[i].outlineLevel);
        }
        catch {
            // keep 0 for custom styles
        }
    }
    return levels;
}
const PARA_FIELDS = "items/text,items/style,items/styleBuiltIn,items/uniqueLocalId";
export const commands = {
    async info({ Office }) {
        return paneInfo(Office);
    },
    /** Title and tracking state; the daemon polls this when it refreshes its registry. */
    async doc_info({ Word, Office }) {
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
    /** Paragraphs start..end (end exclusive, null = to the end) with text, style, outline level and uniqueLocalId. */
    async get_paragraphs({ Word }, params) {
        const start = intParam(params, "start", 0);
        const end = intParam(params, "end", null);
        if (end != null && end < start)
            throw new CommandError("BAD_REQUEST", `bad paragraph interval ${start}..${end}`);
        return Word.run(async (ctx) => {
            const paras = ctx.document.body.paragraphs;
            paras.load(PARA_FIELDS);
            await ctx.sync();
            const visible = await visibleParagraphs(ctx, paras);
            const levels = await outlineLevels(ctx, paras);
            const count = paras.items.length;
            const stop = end == null ? count : Math.min(end, count);
            const slice = [];
            for (let i = start; i < stop; i++)
                slice.push(i);
            const formats = params.formats === true ? await formatsOf(ctx, paras, slice, visible, levels) : null;
            return { count, paragraphs: slice.map((i) => describe(paras, visible, levels, i, formats)) };
        });
    },
    /** The selection or cursor as body paragraph indices plus the visible text around it
     * (answers per navigation.selection_outcome). Reads only: nothing is selected or written. */
    async get_selection({ Word }) {
        return Word.run(async (ctx) => {
            const paras = ctx.document.body.paragraphs;
            paras.load(PARA_FIELDS);
            const sel = ctx.document.getSelection();
            const inSel = sel.paragraphs;
            inSel.load("items/uniqueLocalId");
            await ctx.sync();
            const byId = new Map(paras.items.map((p, i) => [p.uniqueLocalId, i]));
            const ids = inSel.items.map((p) => byId.get(p.uniqueLocalId));
            const first = ids[0];
            const last = ids[ids.length - 1];
            if (first === undefined || last === undefined) {
                return { status: "outside", reason: "the selection is not in a body paragraph (header, footer, comment or text box)" };
            }
            const visible = await visibleParagraphs(ctx, paras);
            if (visible.unsure.has(first) || visible.unsure.has(last)) {
                return { status: "outside", reason: "Word did not report where this paragraph's tracked deletions are" };
            }
            const before = paras.items[first].getRange("Start").expandToOrNullObject(sel.getRange("Start"));
            before.load("text,isNullObject");
            const upto = paras.items[last].getRange("Start").expandToOrNullObject(sel.getRange("End"));
            upto.load("text,isNullObject");
            await ctx.sync();
            if (before.isNullObject || upto.isNullObject) {
                return { status: "outside", reason: "Word could not measure the selection in its paragraphs" };
            }
            const levels = await outlineLevels(ctx, paras);
            const firstText = visible.text[first];
            const lastText = visible.text[last];
            // A selection that takes the paragraph mark reaches past the text: clamp.
            const s = Math.min(toVisibleOffset(visible.hidden[first], before.text.length), firstText.length);
            const e = Math.min(toVisibleOffset(visible.hidden[last], upto.text.length), lastText.length);
            const out = [];
            for (let i = first; i <= last; i++)
                out.push(describe(paras, visible, levels, i));
            return {
                status: "ok",
                start_paragraph: first,
                end_paragraph: last,
                before: firstText.slice(0, s),
                after: lastText.slice(e),
                paragraphs: out,
            };
        });
    },
};
/** Word's tracked changes in the body (type, author, text). Read-only; for live checks of edits (B6). */
commands.tracked_changes = async ({ Word }) => Word.run(async (ctx) => {
    const changes = ctx.document.body.getTrackedChanges();
    changes.load("items/type,items/author,items/text");
    await ctx.sync();
    return { changes: changes.items.map((c) => ({ type: String(c.type), author: c.author, text: c.text })) };
});
/** (uniqueLocalId, visible-text hash) per body paragraph, for checkRows (B2).
 * `paras` must have items/text,items/uniqueLocalId loaded. Read syncs only. */
export async function targetRows(ctx, paras) {
    const visible = await visibleParagraphs(ctx, paras);
    return Promise.all(paras.items.map(async (p, i) => ({ id: p.uniqueLocalId || null, hash: await paragraphHash(visible.text[i]) })));
}
commands.check_target = async ({ Word }, params) => {
    const target = params.target;
    return Word.run(async (ctx) => {
        const paras = ctx.document.body.paragraphs;
        paras.load("items/text,items/uniqueLocalId");
        await ctx.sync();
        try {
            return checkRows(await targetRows(ctx, paras), target);
        }
        catch (e) {
            if (e instanceof BadTarget)
                throw new CommandError("BAD_REQUEST", e.message);
            throw e;
        }
    });
};
function describe(paras, visible, levels, i, formats) {
    const p = paras.items[i];
    const out = { index: i, text: visible.text[i], style: p.style, level: levels[i], id: p.uniqueLocalId || null };
    return formats && formats.has(i) ? { ...out, ...formats.get(i) } : out;
}
/** List membership and runs of paragraphs `indices` (B5). Read syncs only: one for isListItem,
 * the paragraph fonts and hyperlinks, one more for list levels and the OOXML of paragraphs that
 * have any bold, italic or link (L1). A Word that refuses any of it reads without formats
 * instead of failing. */
async function formatsOf(ctx, paras, indices, visible, levels) {
    const out = new Map();
    if (!indices.length)
        return out;
    try {
        const hyperlinks = new Map();
        for (const i of indices) {
            paras.items[i].load("isListItem");
            paras.items[i].font.load("bold,italic");
            const hl = paras.items[i].getRange("Whole").getHyperlinkRanges();
            hl.load("items/text");
            hyperlinks.set(i, hl);
        }
        await ctx.sync();
        const lists = [];
        const xml = [];
        for (const i of indices) {
            const p = paras.items[i];
            if (p.isListItem && !levels[i]) {
                const item = p.listItemOrNullObject;
                item.load("level,isNullObject");
                const list = p.listOrNullObject;
                list.load("levelTypes,isNullObject");
                lists.push({ i, item, list });
            }
            const linked = (hyperlinks.get(i)?.items.length ?? 0) > 0;
            if (visible.text[i] && (p.font.bold !== false || p.font.italic !== false || linked))
                xml.push({ i, ooxml: p.getOoxml() });
        }
        if (lists.length || xml.length)
            await ctx.sync();
        for (const { i, item, list } of lists) {
            if (item.isNullObject || list.isNullObject)
                continue;
            out.set(i, { list: { kind: listKindOf(list.levelTypes, item.level), level: Math.min(Math.max(item.level + 1, 1), 9) } });
        }
        for (const { i, ooxml } of xml) {
            const runs = runsFromOoxml(ooxml.value);
            if (!runs || runs.map((r) => r.text).join("") !== visible.text[i] || !runs.some((r) => r.bold || r.italic || r.link))
                continue;
            out.set(i, { ...out.get(i), runs });
        }
    }
    catch {
        out.clear();
    }
    return out;
}
/** The link (or null) of each visible character of `para` (L1), or null when Word's OOXML does
 * not add up to the visible text. Read syncs only: one for the hyperlink ranges, one more for
 * the OOXML when there are any. */
async function paragraphLinks(ctx, para, text) {
    const hl = para.getRange("Whole").getHyperlinkRanges();
    hl.load("items/text");
    await ctx.sync();
    if (!hl.items.length)
        return Array.from({ length: text.length }, () => null);
    const ooxml = para.getOoxml();
    await ctx.sync();
    const runs = runsFromOoxml(ooxml.value);
    if (!runs || runs.map((r) => r.text).join("") !== text)
        return null;
    return charLinks(runs);
}
/** Text-anchored replace (spec §5 rules 1, 4, 6; A10). Answers per backend.replace_outcome.
 *
 * One Word.run: read syncs first (paragraph text and tracking, the tracked
 * deletions, the search in the chosen paragraph), then every write, the
 * replacement and its marker comment, in one final sync, so one undo removes
 * both (S1, D33). Every check that fails returns before anything is written.
 * After the write, one more read gives the paragraph's new visible text. */
async function replaceText({ Word, deadline, writeProgress }, params) {
    const needle = strParam(params, "text", false);
    const replacement = strParam(params, "new", true);
    const occurrence = params.occurrence == null ? null : intParam(params, "occurrence", null);
    const within = intParam(params, "within_paragraph", null);
    const track = params.track !== false;
    const marker = params.marker == null ? null : strParam(params, "marker", false);
    return Word.run(async (ctx) => {
        const doc = ctx.document;
        doc.load("changeTrackingMode");
        const paras = doc.body.paragraphs;
        paras.load("items/text,items/uniqueLocalId");
        await ctx.sync();
        if (track && !trackingOn(String(doc.changeTrackingMode)))
            return { status: "tracking_off" };
        const visible = await visibleParagraphs(ctx, paras);
        const found = await locateText(ctx, paras, visible, needle, occurrence, within);
        if ("refusal" in found)
            return found.refusal;
        const relink = replacement ? await keptLink(ctx, paras.items[found.index], visible.text[found.index], found.start, found.end) : null;
        checkDeadline(deadline);
        return writeReplacement(ctx, found.range, found.index, needle, replacement, marker, relink, writeProgress);
    });
}
/** The link the new text of a replacement is given explicitly (L1), else null: the link of the
 * replaced text when the target is one whole link, which Range.insertText("Replace") does not
 * keep. Text replaced inside a link stays in it. Read syncs only. */
async function keptLink(ctx, para, text, start, end) {
    const links = await paragraphLinks(ctx, para, text);
    if (!links || !links[start])
        return null;
    const plan = planLink(links, start, end, "#", links[start] ?? null);
    return Array.isArray(plan) && plan.length === 1 ? plan[0] : null;
}
/** The Word range of the one visible-text match a text target names (A10), read syncs only.
 * Returns {index, range}, or a refusal answer ("no_match", "unmappable") when there is not
 * exactly one match or Word's search cannot reach it as shown. */
async function locateText(ctx, paras, visible, needle, occurrence, within) {
    const matches = findText(visible.text, needle, within);
    const chosen = selectMatch(matches, occurrence);
    if (!chosen)
        return { refusal: { status: "no_match", matches } };
    const [index, start, end] = chosen;
    if (visible.unsure.has(index)) {
        return { refusal: { status: "unmappable", reason: "Word did not report where this paragraph's tracked deletions are" } };
    }
    // Word's search sees Paragraph.text, deletions included: find the same match there.
    const spans = visible.hidden[index];
    const fullStart = toFullOffset(spans, start, true);
    if (toFullOffset(spans, end, false) - fullStart !== end - start) {
        return { refusal: { status: "unmappable", reason: "the text spans a tracked deletion" } };
    }
    const search = wordSearchString(needle);
    if (search.length > MAX_WORD_SEARCH) {
        return { refusal: { status: "unmappable", reason: `Word searches at most ${MAX_WORD_SEARCH} characters` } };
    }
    const found = paras.items[index].search(search, { matchCase: true, matchWildcards: false });
    found.load("items/text");
    await ctx.sync();
    const starts = searchStarts(visible.full[index], needle);
    if (found.items.length !== starts.length || found.items.some((r) => r.text !== needle)) {
        return { refusal: { status: "unmappable", reason: "Word's search does not see this text as it is shown" } };
    }
    const k = starts.indexOf(fullStart);
    if (k < 0)
        return { refusal: { status: "unmappable", reason: "the match overlaps another one" } };
    return { index, start, end, range: found.items[k] };
}
/** Replace `target` in body paragraph `index` and answer "ok" (backend._ok_result).
 *
 * Every write, the replacement and its marker comment, goes into one sync, so
 * one undo removes both (S1, D33). After it, one more read gives the
 * paragraph's new visible text. */
async function writeReplacement(ctx, target, index, oldText, replacement, marker, relink, progress) {
    const doc = ctx.document;
    // --- writes: nothing below syncs until the single final sync ---
    let comment = null;
    if (replacement === "") {
        // Nothing new to anchor on: comment the removed text, which stays visible as a tracked deletion.
        if (marker != null)
            comment = target.insertComment(marker);
        target.insertText("", "Replace");
    }
    else {
        const inserted = target.insertText(replacement, "Replace");
        if (relink)
            inserted.hyperlink = relink; // the replaced text was one whole link: keep it (L1)
        if (marker != null)
            comment = inserted.insertComment(marker);
    }
    if (comment)
        comment.load("id");
    doc.load("changeTrackingMode");
    await syncWrite(ctx, progress);
    // --- reads only from here ---
    const after = doc.body.paragraphs;
    after.load(PARA_FIELDS);
    await ctx.sync();
    const now = await visibleParagraphs(ctx, after);
    const levels = await outlineLevels(ctx, after);
    const p = after.items[index];
    return {
        status: "ok",
        paragraph: index,
        old_text: oldText,
        text: now.text[index],
        style: p.style,
        level: levels[index],
        id: p.uniqueLocalId || null,
        tracked: trackingOn(String(doc.changeTrackingMode)),
        marker_id: comment ? comment.id : null,
    };
}
commands.replace_text = replaceText;
/** Replace the selection as it is when this runs (B3). Answers per backend.replace_selection_outcome.
 *
 * One Word.run, like replace_text: read syncs (tracking, paragraphs, the
 * selection and where it starts and ends, the tracked deletions), then the
 * writes in one final sync. Nothing is selected by the pane; Word keeps the
 * new text selected itself. A selection that ends at the start of the next
 * paragraph, or takes the paragraph mark, is cut back to its paragraph's text,
 * so the mark is never replaced. */
async function replaceSelection({ Word, deadline, writeProgress }, params) {
    const replacement = strParam(params, "new", true);
    if (/[\n\r\v\f\u2028\u2029]/.test(replacement)) {
        throw new CommandError("BAD_REQUEST", "new must not contain line or paragraph breaks");
    }
    const track = params.track !== false;
    const marker = params.marker == null ? null : strParam(params, "marker", false);
    return Word.run(async (ctx) => {
        const doc = ctx.document;
        doc.load("changeTrackingMode");
        const paras = doc.body.paragraphs;
        paras.load("items/text,items/uniqueLocalId");
        const found = await locateSelection(ctx, paras, () => track && !trackingOn(String(doc.changeTrackingMode)));
        if ("refusal" in found)
            return found.refusal;
        const relink = replacement
            ? await keptLink(ctx, paras.items[found.index], found.visible.text[found.index], found.start, found.end)
            : null;
        checkDeadline(deadline);
        return writeReplacement(ctx, found.range, found.index, found.oldText, replacement, marker, relink, writeProgress);
    });
}
/** The selection as it is now, within one body paragraph (B3), read syncs only: its paragraph,
 * visible start and end, Word range and text, or a refusal answer ("tracking_off", "outside",
 * "multi", "empty", "unmappable"). `paras` must be queued with items/text,items/uniqueLocalId;
 * `trackingOff` runs after the first sync. A selection that ends at the start of the next
 * paragraph, or takes the paragraph mark, is cut back to its paragraph's text. */
async function locateSelection(ctx, paras, trackingOff) {
    const sel = ctx.document.getSelection();
    const inSel = sel.paragraphs;
    inSel.load("items/uniqueLocalId");
    await ctx.sync();
    if (trackingOff())
        return { refusal: { status: "tracking_off" } };
    const byId = new Map(paras.items.map((p, i) => [p.uniqueLocalId, i]));
    const ids = inSel.items.map((p) => byId.get(p.uniqueLocalId));
    const first = ids[0];
    let last = ids[ids.length - 1];
    if (first === undefined || last === undefined) {
        return { refusal: { status: "outside", reason: "the selection is not in a body paragraph (header, footer, comment or text box)" } };
    }
    if (last > first + 1)
        return { refusal: { status: "multi" } };
    const before = paras.items[first].getRange("Start").expandToOrNullObject(sel.getRange("Start"));
    before.load("text,isNullObject");
    const upto = paras.items[last].getRange("Start").expandToOrNullObject(sel.getRange("End"));
    upto.load("text,isNullObject");
    await ctx.sync();
    if (before.isNullObject || upto.isNullObject) {
        return { refusal: { status: "outside", reason: "Word could not measure the selection in its paragraphs" } };
    }
    const visible = await visibleParagraphs(ctx, paras);
    const full = visible.full[first];
    let end = upto.text.length;
    let cut = false;
    if (last === first + 1) {
        if (end !== 0)
            return { refusal: { status: "multi" } };
        last = first;
        end = full.length;
        cut = true;
    }
    else if (end >= full.length) {
        end = full.length; // up to the paragraph end, maybe with the mark: never replace the mark
        cut = true;
    }
    const start = before.text.length;
    if (end <= start)
        return { refusal: { status: "empty" } };
    if (visible.unsure.has(first)) {
        return { refusal: { status: "unmappable", reason: "Word did not report where this paragraph's tracked deletions are" } };
    }
    const hidden = visible.hidden[first];
    if (hidden.some(([a, b]) => a < end && b > start)) {
        return { refusal: { status: "unmappable", reason: "the selection spans a tracked deletion" } };
    }
    const oldText = full.slice(start, end);
    const para = paras.items[first];
    const range = cut ? sel.getRange("Start").expandTo(para.getRange("Content").getRange("End")) : sel;
    range.load("text");
    await ctx.sync();
    if (range.text !== oldText) {
        return { refusal: { status: "unmappable", reason: "Word's selection text differs from the shown text here" } };
    }
    const vStart = toVisibleOffset(hidden, start);
    return { index: first, start: vStart, end: vStart + oldText.length, range, oldText, visible };
}
commands.replace_selection = replaceSelection;
/** Insert blocks before/after an anchor paragraph (B5). Answers per backend.insert_outcome.
 *
 * One Word.run: read syncs (tracking, paragraphs, tracked deletions, the
 * anchor's list and table state), then every write, the paragraphs, their
 * styles, lists, formatted text and the marker comment, in one final sync,
 * so one undo removes all of it (S1, D33). Nothing is written unless the
 * anchor resolves. */
async function insertParagraphs({ Word, deadline, writeProgress }, params) {
    const where = params.where === "before" ? "Before" : params.where === "after" ? "After" : null;
    if (!where)
        throw new CommandError("BAD_REQUEST", "where must be 'before' or 'after'");
    let blocks;
    try {
        blocks = checkBlocks(params.blocks);
    }
    catch (e) {
        throw new CommandError("BAD_REQUEST", e.message);
    }
    const anchor = (params.anchor && typeof params.anchor === "object" ? params.anchor : {});
    if (anchor.type !== "text" && anchor.type !== "paragraph") {
        throw new CommandError("BAD_REQUEST", "anchor must be a text or paragraph target");
    }
    const track = params.track !== false;
    const marker = params.marker == null ? null : strParam(params, "marker", false);
    return Word.run(async (ctx) => {
        const doc = ctx.document;
        doc.load("changeTrackingMode");
        const paras = doc.body.paragraphs;
        paras.load(PARA_FIELDS);
        await ctx.sync();
        if (track && !trackingOn(String(doc.changeTrackingMode)))
            return { status: "tracking_off" };
        const visible = await visibleParagraphs(ctx, paras);
        let index;
        if (anchor.type === "text") {
            const needle = strParam(anchor, "text", false);
            const occurrence = anchor.occurrence == null ? null : intParam(anchor, "occurrence", null);
            const matches = findText(visible.text, needle, intParam(anchor, "within_paragraph", null));
            const chosen = selectMatch(matches, occurrence);
            if (!chosen)
                return { status: "no_match", matches };
            index = chosen[0];
        }
        else {
            const rows = await Promise.all(paras.items.map(async (p, i) => ({ id: p.uniqueLocalId || null, hash: await paragraphHash(visible.text[i]) })));
            let checked;
            try {
                checked = checkRows(rows, anchor);
            }
            catch (e) {
                if (e instanceof BadTarget)
                    throw new CommandError("BAD_REQUEST", e.message);
                throw e;
            }
            if (checked.status !== "ok")
                return checked;
            index = checked.start;
        }
        const a = paras.items[index];
        a.load("isListItem,tableNestingLevel");
        await ctx.sync();
        if (a.tableNestingLevel > 0)
            return { status: "unmappable", reason: "the anchor paragraph is in a table" };
        const levels = await outlineLevels(ctx, paras);
        const bodyStyle = !a.isListItem && !levels[index] ? a.style : null;
        // --- writes: nothing below syncs until the single final sync ---
        checkDeadline(deadline);
        const created = writeBlocks(a, where, blocks, bodyStyle);
        let comment = null;
        if (marker != null) {
            const first = created[0];
            const last = created[created.length - 1];
            const part = blocks.some((b) => b.text) ? "Content" : "Whole";
            comment = first.getRange(part).expandTo(last.getRange(part)).insertComment(marker);
            comment.load("id");
        }
        for (const p of created)
            p.load("uniqueLocalId");
        doc.load("changeTrackingMode");
        await syncWrite(ctx, writeProgress);
        // --- reads only from here ---
        const after = doc.body.paragraphs;
        after.load(PARA_FIELDS);
        await ctx.sync();
        const now = await visibleParagraphs(ctx, after);
        const nowLevels = await outlineLevels(ctx, after);
        const byId = new Map(after.items.map((p, i) => [p.uniqueLocalId, i]));
        const first = where === "After" ? index + 1 : index;
        const indices = created.map((p, k) => byId.get(p.uniqueLocalId) ?? first + k);
        const formats = await formatsOf(ctx, after, indices, now, nowLevels);
        return {
            status: "ok",
            paragraphs: indices.map((i) => describe(after, now, nowLevels, i, formats)),
            tracked: trackingOn(String(doc.changeTrackingMode)),
            marker_id: comment ? comment.id : null,
        };
    });
}
/** Queue the writes for `blocks` next to `anchor`; returns the new paragraphs in order.
 *
 * A new paragraph copies the one it is inserted from (style, list
 * membership). Live Word 16.115: setting a paragraph style also removes the
 * paragraph from its list, as applying a style does in Word's UI, and a
 * Paragraph.listItem of a non-list paragraph fails with ItemNotFound. So each
 * paragraph first gets its style (built-in Heading N, List Paragraph, the
 * anchor's body style, else Normal), which drops any copied list, and only
 * then list calls: a run of list blocks becomes one new Word list
 * (startNewList, level kinds via setLevelBullet/setLevelNumbering), whose
 * further items are added with List.insertParagraph at its end and keep the
 * style they copy. Bold and italic are set where a run has them, and
 * switched off only where the run before had them, so text keeps its
 * style's look otherwise. Neighbouring runs with one link get one hyperlink
 * over all of them (L1). */
function writeBlocks(anchor, where, blocks, bodyStyle) {
    const plan = planLists(blocks);
    const out = [];
    let list = null;
    blocks.forEach((b, k) => {
        const step = plan[k];
        const prev = out[k - 1];
        const continuing = !!(step && !step.start && list);
        const p = continuing && list
            ? list.insertParagraph("", "End")
            : prev ? prev.insertParagraph("", "After") : anchor.insertParagraph("", where);
        if (!continuing) {
            if (b.level)
                p.styleBuiltIn = `Heading${b.level}`;
            else if (b.list)
                p.styleBuiltIn = "ListParagraph";
            else if (bodyStyle)
                p.style = bodyStyle;
            else
                p.styleBuiltIn = "Normal";
        }
        if (step && b.list) {
            if (step.start) {
                list = p.startNewList();
                for (const [lvl, kind] of Object.entries(step.kinds)) {
                    if (kind === "bullet")
                        list.setLevelBullet(Number(lvl) - 1, "Solid");
                    else
                        list.setLevelNumbering(Number(lvl) - 1, "Arabic", [Number(lvl) - 1, "."]);
                }
            }
            p.listItem.level = b.list.level - 1;
        }
        else {
            list = null;
        }
        let bold = false;
        let italic = false;
        let link = null; // the link being written (L1)
        for (const r of b.runs) {
            if (!r.text)
                continue;
            const range = p.insertText(wordLineBreaks(r.text), "End");
            if (r.bold || bold)
                range.font.bold = r.bold;
            if (r.italic || italic)
                range.font.italic = r.italic;
            bold = r.bold;
            italic = r.italic;
            if (link && link.url !== r.link) {
                link.range.hyperlink = link.url;
                link = null;
            }
            if (r.link)
                link = link ? { url: link.url, range: link.range.expandTo(range) } : { url: r.link, range };
        }
        if (link)
            link.range.hyperlink = link.url;
        out.push(p);
    });
    return out;
}
commands.insert_paragraphs = insertParagraphs;
/** B6: tracking and target checks of a paragraph edit, read syncs only. Returns the checked
 * paragraphs first..last, or a refusal answer (backend._paragraph_edit_refusal). */
async function paragraphEdit(ctx, params) {
    const target = params.target;
    if (!target || typeof target !== "object" || (target.type !== "paragraph" && target.type !== "paragraph_range")) {
        throw new CommandError("BAD_REQUEST", "target must be a paragraph or paragraph_range target");
    }
    const doc = ctx.document;
    doc.load("changeTrackingMode");
    const paras = doc.body.paragraphs;
    paras.load(PARA_FIELDS);
    await ctx.sync();
    const tracked = trackingOn(String(doc.changeTrackingMode));
    if (params.track !== false && !tracked)
        return { refusal: { status: "tracking_off" } };
    const visible = await visibleParagraphs(ctx, paras);
    const rows = await Promise.all(paras.items.map(async (p, i) => ({ id: p.uniqueLocalId || null, hash: await paragraphHash(visible.text[i]) })));
    let checked;
    try {
        checked = checkRows(rows, target);
    }
    catch (e) {
        if (e instanceof BadTarget)
            throw new CommandError("BAD_REQUEST", e.message);
        throw e;
    }
    if (checked.status !== "ok")
        return { refusal: checked };
    const { start: first, end: last } = checked;
    for (let i = first; i <= last; i++)
        paras.items[i].load("tableNestingLevel");
    await ctx.sync();
    for (let i = first; i <= last; i++) {
        if (paras.items[i].tableNestingLevel > 0) {
            return { refusal: { status: "unmappable", reason: `paragraph ${i} is in a table` } };
        }
    }
    const hasText = visible.text.slice(first, last + 1).some((t) => t !== "");
    return { paras, visible, first, last, tracked, hasText };
}
/** Delete checked paragraphs (B6). Answers per backend.delete_outcome.
 *
 * One Word.run: read syncs (tracking, paragraphs, tracked deletions, table
 * state), then the marker and the deletion in one final sync, so one undo
 * removes both (S1, D33). The marker is queued before the deletion, so a
 * marker Word refuses fails the batch before anything is deleted. With
 * tracking on it comments the deleted text, which stays visible as a tracked
 * deletion (as an emptying replace_text does); without tracking it sits at
 * the start of the paragraph after the deletion. Live Word 16.115: deleting
 * through the last paragraph removes it; deleting every paragraph leaves one
 * empty paragraph (Word keeps the final mark). */
async function deleteParagraphs({ Word, deadline, writeProgress }, params) {
    const marker = params.marker == null ? null : strParam(params, "marker", false);
    return Word.run(async (ctx) => {
        const edit = await paragraphEdit(ctx, params);
        if ("refusal" in edit)
            return edit.refusal;
        const { paras, visible, first, last, tracked, hasText } = edit;
        const doc = ctx.document;
        const a = paras.items[first];
        const b = paras.items[last];
        // --- writes: nothing below syncs until the single final sync ---
        checkDeadline(deadline);
        let comment = null;
        if (marker != null) {
            if (tracked) {
                const part = hasText ? "Content" : "Whole";
                comment = a.getRange(part).expandTo(b.getRange(part)).insertComment(marker);
            }
            else if (last + 1 < paras.items.length) {
                comment = paras.items[last + 1].getRange("Start").insertComment(marker);
            }
            else if (first > 0) {
                comment = paras.items[first - 1].getRange("End").insertComment(marker);
            }
        }
        a.getRange("Whole").expandTo(b.getRange("Whole")).delete();
        if (marker != null && !comment)
            comment = doc.body.getRange("Start").insertComment(marker); // the whole body went
        if (comment)
            comment.load("id");
        doc.load("changeTrackingMode");
        await syncWrite(ctx, writeProgress);
        return {
            status: "ok",
            old_text: visible.text.slice(first, last + 1),
            tracked: trackingOn(String(doc.changeTrackingMode)),
            marker_id: comment ? comment.id : null,
        };
    });
}
commands.delete_paragraphs = deleteParagraphs;
/* Built-in paragraph styles by their English names without spaces (Word.BuiltInStyleName),
 * so "Heading 2" works in a localized Word, whose style is named e.g. "Überschrift 2". */
const BUILT_IN_PARAGRAPH_STYLES = [
    "Normal", "Title", "Subtitle", "Quote", "IntenseQuote", "ListParagraph", "NoSpacing", "Caption", "TocHeading",
    "Header", "Footer", "FootnoteText", "EndnoteText", "Bibliography",
    ...[1, 2, 3, 4, 5, 6, 7, 8, 9].flatMap((n) => [`Heading${n}`, `Toc${n}`]),
];
/** Apply a paragraph style to checked paragraphs (B6). Answers per backend.style_outcome.
 *
 * One Word.run: read syncs (as delete_paragraphs, plus the document's
 * styles), then every style write and the marker over the paragraphs in one
 * final sync. `style` is a paragraph style's localized name, else an English
 * built-in name (styleBuiltIn). Live Word 16.115: a paragraph style removes
 * list membership (D40). */
async function setStyle({ Word, deadline, writeProgress }, params) {
    const style = strParam(params, "style", false);
    const marker = params.marker == null ? null : strParam(params, "marker", false);
    return Word.run(async (ctx) => {
        const edit = await paragraphEdit(ctx, params);
        if ("refusal" in edit)
            return edit.refusal;
        const { paras, first, last, hasText } = edit;
        const doc = ctx.document;
        const styles = doc.getStyles();
        styles.load("items/nameLocal,items/type");
        await ctx.sync();
        const names = styles.items.filter((s) => String(s.type) === "Paragraph").map((s) => s.nameLocal);
        const key = style.replace(/\s+/g, "").toLowerCase();
        const builtIn = names.includes(style) ? null : BUILT_IN_PARAGRAPH_STYLES.find((n) => n.toLowerCase() === key);
        if (!names.includes(style) && !builtIn)
            return { status: "no_style", available: names };
        const oldStyles = [];
        for (let i = first; i <= last; i++)
            oldStyles.push(paras.items[i].style);
        // --- writes: nothing below syncs until the single final sync ---
        checkDeadline(deadline);
        for (let i = first; i <= last; i++) {
            if (builtIn)
                paras.items[i].styleBuiltIn = builtIn;
            else
                paras.items[i].style = style;
        }
        let comment = null;
        if (marker != null) {
            const part = hasText ? "Content" : "Whole";
            comment = paras.items[first].getRange(part).expandTo(paras.items[last].getRange(part)).insertComment(marker);
            comment.load("id");
        }
        doc.load("changeTrackingMode");
        await syncWrite(ctx, writeProgress);
        // --- reads only from here ---
        const after = doc.body.paragraphs;
        after.load(PARA_FIELDS);
        await ctx.sync();
        const now = await visibleParagraphs(ctx, after);
        const levels = await outlineLevels(ctx, after);
        const indices = [];
        for (let i = first; i <= last && i < after.items.length; i++)
            indices.push(i);
        const formats = await formatsOf(ctx, after, indices, now, levels);
        return {
            status: "ok",
            paragraphs: indices.map((i) => describe(after, now, levels, i, formats)),
            old_styles: oldStyles,
            tracked: trackingOn(String(doc.changeTrackingMode)),
            marker_id: comment ? comment.id : null,
        };
    });
}
commands.set_style = setStyle;
/* --- links (L1) ------------------------------------------------------------------------ */
/** Make a text or selection target one link, or remove the links in it (answers per
 * backend.set_link_outcome).
 *
 * One Word.run: read syncs resolve the target (a text target as replace_text,
 * the selection as replace_selection) and read its paragraph's links from the
 * OOXML; model.plan_link's rules (planLink) refuse before anything is written.
 * Then the hyperlink write and the marker comment in one final sync, so one
 * undo removes both. With tracking on, only adding a link to plain text (see below). */
async function setLink({ Word, deadline, writeProgress }, params) {
    let url;
    try {
        url = params.url == null ? null : checkLinkUrl(params.url);
    }
    catch (e) {
        throw new CommandError("BAD_REQUEST", e.message);
    }
    const expect = params.expect_url == null ? null : strParam(params, "expect_url", false);
    const target = (params.target && typeof params.target === "object" ? params.target : {});
    if (target.type !== "text" && target.type !== "selection") {
        throw new CommandError("BAD_REQUEST", "target must be a text or selection target");
    }
    const track = params.track !== false;
    const marker = params.marker == null ? null : strParam(params, "marker", false);
    return Word.run(async (ctx) => {
        const doc = ctx.document;
        doc.load("changeTrackingMode");
        const paras = doc.body.paragraphs;
        paras.load("items/text,items/uniqueLocalId");
        const off = () => track && !trackingOn(String(doc.changeTrackingMode));
        let found;
        if (target.type === "text") {
            await ctx.sync();
            if (off())
                return { status: "tracking_off" };
            const visible = await visibleParagraphs(ctx, paras);
            const needle = strParam(target, "text", false);
            const occurrence = target.occurrence == null ? null : intParam(target, "occurrence", null);
            const located = await locateText(ctx, paras, visible, needle, occurrence, intParam(target, "within_paragraph", null));
            if ("refusal" in located)
                return located.refusal;
            found = { ...located, oldText: needle, visible };
        }
        else {
            const located = await locateSelection(ctx, paras, off);
            if ("refusal" in located)
                return located.refusal;
            found = located;
        }
        const { index, start, end, range, oldText, visible } = found;
        const ooxml = paras.items[index].getOoxml();
        await ctx.sync();
        const runs = rawRunsFromOoxml(ooxml.value);
        if (!runs || runs.map((x) => x.text).join("") !== visible.text[index]) {
            return { status: "unmappable", reason: "Word did not report this paragraph's runs as it shows its text" };
        }
        const plan = planLink(charLinks(runs), start, end, url, expect);
        if (!Array.isArray(plan))
            return plan;
        // Live Word 16.115: with tracking on, Range.hyperlink records only an insertion of the text (a
        // reject deletes it) and "" removes nothing; rewriting the text keeps an existing link's field
        // around it. So with tracking on only a new link is written, by rewriting its plain text inside
        // one HYPERLINK field (a deletion plus an insertion). Untracked, Range.hyperlink does it all.
        const tracking = trackingOn(String(doc.changeTrackingMode));
        if (tracking && plan.length) {
            return { status: "unsupported", reason: "Word cannot track changing or removing an existing link" };
        }
        // --- writes: nothing below syncs until the single final sync ---
        checkDeadline(deadline);
        let written = range;
        if (tracking)
            written = range.insertOoxml(linkOoxml(runs, start, end, url), "Replace");
        else
            range.hyperlink = url ?? "";
        let comment = null;
        if (marker != null) {
            comment = written.insertComment(marker);
            comment.load("id");
        }
        doc.load("changeTrackingMode");
        await syncWrite(ctx, writeProgress);
        // --- reads only from here ---
        const after = doc.body.paragraphs;
        after.load(PARA_FIELDS);
        await ctx.sync();
        const now = await visibleParagraphs(ctx, after);
        const levels = await outlineLevels(ctx, after);
        const formats = await formatsOf(ctx, after, [index], now, levels);
        const p = after.items[index];
        return {
            status: "ok",
            paragraph: index,
            old_text: oldText,
            text: now.text[index],
            style: p.style,
            level: levels[index],
            id: p.uniqueLocalId || null,
            runs: formats.get(index)?.runs ?? [],
            tracked: trackingOn(String(doc.changeTrackingMode)),
            old_links: plan,
            marker_id: comment ? comment.id : null,
        };
    });
}
commands.set_link = setLink;
/* --- comments (B7) ------------------------------------------------------------------- */
function isoDate(value) {
    if (value instanceof Date)
        return Number.isNaN(value.getTime()) ? null : value.toISOString();
    return value == null || value === "" ? null : String(value);
}
function describeComment(c, anchor, paragraph) {
    return {
        id: c.id, author: c.authorName || "", text: c.content || "", anchor_text: anchor,
        resolved: !!c.resolved, paragraph, date: isoDate(c.creationDate), replies: [],
    };
}
/** Body comments with their replies, in document order (answers per backend.comments_outcome).
 * Read syncs only. anchor_text is Word's range text (tracked deletions included). */
async function listComments({ Word }) {
    return Word.run(async (ctx) => {
        const paras = ctx.document.body.paragraphs;
        paras.load("items/uniqueLocalId");
        const comments = ctx.document.body.getComments();
        comments.load("items/id,items/authorName,items/content,items/resolved,items/creationDate");
        await ctx.sync();
        const parts = comments.items.map((c) => {
            const range = c.getRange();
            range.load("text");
            const first = range.paragraphs.getFirstOrNullObject();
            first.load("uniqueLocalId,isNullObject");
            c.replies.load("items/id,items/authorName,items/content,items/creationDate");
            return { c, range, first };
        });
        await ctx.sync();
        const byId = new Map(paras.items.map((p, i) => [p.uniqueLocalId, i]));
        const out = parts.map(({ c, range, first }) => {
            const index = first.isNullObject ? undefined : byId.get(first.uniqueLocalId);
            const top = describeComment(c, range.text, index ?? null);
            top.replies = c.replies.items.map((r) => describeComment(r, "", index ?? null));
            return top;
        });
        out.sort((a, b) => (a.paragraph == null ? 1 : 0) - (b.paragraph == null ? 1 : 0) || (a.paragraph ?? 0) - (b.paragraph ?? 0));
        return { comments: out };
    });
}
commands.list_comments = listComments;
/** Anchor a comment on a text or paragraph target (answers per backend.add_comment_outcome).
 *
 * One Word.run: read syncs resolve the anchor (a text target as replace_text,
 * a paragraph target as check_target), then the comment is the only write, in
 * one final sync. Word assigns the author and date itself (F13). */
async function addComment({ Word, deadline, writeProgress }, params) {
    const text = strParam(params, "text", false);
    if (params.reply_to != null)
        return replyComment(Word, strParam(params, "reply_to", false), text, deadline, writeProgress);
    const target = (params.target && typeof params.target === "object" ? params.target : {});
    if (target.type !== "text" && target.type !== "paragraph") {
        throw new CommandError("BAD_REQUEST", "target must be a text or paragraph target");
    }
    return Word.run(async (ctx) => {
        const paras = ctx.document.body.paragraphs;
        paras.load("items/text,items/uniqueLocalId");
        await ctx.sync();
        const visible = await visibleParagraphs(ctx, paras);
        let index;
        let range;
        let anchor;
        if (target.type === "text") {
            anchor = strParam(target, "text", false);
            const occurrence = target.occurrence == null ? null : intParam(target, "occurrence", null);
            const found = await locateText(ctx, paras, visible, anchor, occurrence, intParam(target, "within_paragraph", null));
            if ("refusal" in found)
                return found.refusal;
            ({ index, range } = found);
        }
        else {
            const rows = await Promise.all(paras.items.map(async (p, i) => ({ id: p.uniqueLocalId || null, hash: await paragraphHash(visible.text[i]) })));
            let checked;
            try {
                checked = checkRows(rows, target);
            }
            catch (e) {
                if (e instanceof BadTarget)
                    throw new CommandError("BAD_REQUEST", e.message);
                throw e;
            }
            if (checked.status !== "ok")
                return checked;
            index = checked.start;
            anchor = visible.text[index];
            range = paras.items[index].getRange(anchor ? "Content" : "Whole");
        }
        // --- the only write, in one final sync ---
        checkDeadline(deadline);
        const comment = range.insertComment(text);
        comment.load("id,authorName,content,resolved,creationDate");
        await syncWrite(ctx, writeProgress);
        return { status: "ok", comment: describeComment(comment, anchor, index) };
    });
}
commands.add_comment = addComment;
/* --- replies and resolution (B8) ------------------------------------------------------ */
/** The thread holding comment or reply `id`: its top-level comment, with the
 * comment's anchor text and body paragraph loaded. Read syncs only; null if
 * no body comment or reply has that id. */
async function findThread(ctx, id) {
    const paras = ctx.document.body.paragraphs;
    paras.load("items/uniqueLocalId");
    const comments = ctx.document.body.getComments();
    comments.load("items/id,items/authorName,items/content,items/resolved,items/creationDate");
    await ctx.sync();
    for (const c of comments.items)
        c.replies.load("items/id");
    await ctx.sync();
    const root = comments.items.find((c) => c.id === id || c.replies.items.some((r) => r.id === id));
    if (!root)
        return null;
    const range = root.getRange();
    range.load("text");
    const first = range.paragraphs.getFirstOrNullObject();
    first.load("uniqueLocalId,isNullObject");
    await ctx.sync();
    const index = first.isNullObject ? -1 : paras.items.findIndex((p) => p.uniqueLocalId === first.uniqueLocalId);
    return { root, isReply: root.id !== id, anchor: range.text, paragraph: index < 0 ? null : index };
}
/** Reply in the thread of comment (or reply) `id` (answers per backend.add_comment_outcome).
 * Word nests replies under the top-level comment only (S3), so a reply to a
 * reply joins its root's thread. The reply is the only write, in one final
 * sync; Word assigns the author (F13). */
async function replyComment(Word, id, text, deadline, progress) {
    return Word.run(async (ctx) => {
        const thread = await findThread(ctx, id);
        if (!thread)
            return { status: "not_found", id };
        // --- the only write, in one final sync ---
        checkDeadline(deadline);
        const reply = thread.root.reply(text);
        reply.load("id,authorName,content,creationDate");
        await syncWrite(ctx, progress);
        return { status: "ok", comment: { ...describeComment(reply, "", thread.paragraph), parent_id: thread.root.id } };
    });
}
/** Set a top-level comment's resolved state (answers per backend.resolve_comment_outcome).
 * One write in the final sync; a reply's id writes nothing. */
async function resolveComment({ Word, deadline, writeProgress }, params) {
    const id = strParam(params, "comment_id", false);
    if (typeof params.resolved !== "boolean")
        throw new CommandError("BAD_REQUEST", "resolved must be true or false");
    const resolved = params.resolved;
    return Word.run(async (ctx) => {
        const thread = await findThread(ctx, id);
        if (!thread)
            return { status: "not_found", id };
        if (thread.isReply)
            return { status: "is_reply", root: thread.root.id };
        // --- the only write, in one final sync ---
        checkDeadline(deadline);
        thread.root.resolved = resolved;
        thread.root.load("id,authorName,content,resolved,creationDate");
        await syncWrite(ctx, writeProgress);
        return { status: "ok", comment: describeComment(thread.root, thread.anchor, thread.paragraph) };
    });
}
commands.resolve_comment = resolveComment;
/* Agent cursor (B10, spec §5.2): pane DOM only, never Word. */
commands.cursor_show = async ({ ui }, params) => {
    if (!ui)
        throw new CommandError("UNSUPPORTED", "no task pane UI");
    let info;
    try {
        info = parseCursor(params);
    }
    catch (e) {
        throw new CommandError("BAD_REQUEST", e.message);
    }
    ui.show(info);
    return { shown: true };
};
commands.cursor_clear = async ({ ui }) => {
    if (!ui)
        throw new CommandError("UNSUPPORTED", "no task pane UI");
    ui.clear();
    return { cleared: true };
};
/** Select the cursor's paragraph: the user's **Jump to** click, nothing else.
 * Reads, then one select() in the final sync; writes nothing to the document. */
export async function jumpTo({ Word }, info) {
    return Word.run(async (ctx) => {
        const paras = ctx.document.body.paragraphs;
        paras.load("items/text,items/uniqueLocalId");
        await ctx.sync();
        const index = jumpIndex(await targetRows(ctx, paras), info);
        if (index == null)
            return { selected: null };
        paras.items[index].select("Select");
        await ctx.sync();
        return { selected: index };
    });
}
export async function dispatch(env, method, params) {
    const fn = Object.prototype.hasOwnProperty.call(commands, method) ? commands[method] : undefined;
    if (!fn)
        return { error: { code: "UNKNOWN_METHOD", message: `unknown method ${method}` } };
    const writeProgress = { phase: "preflight" };
    try {
        const p = params && typeof params === "object" ? params : {};
        return { result: await fn({ ...env, writeProgress }, p) };
    }
    catch (e) {
        const err = e;
        let code = e instanceof CommandError ? e.code : "PANE_ERROR";
        if (writeProgress.phase === "sent")
            code = "EDIT_OUTCOME_UNKNOWN";
        if (writeProgress.phase === "applied")
            code = "EDIT_APPLIED_RESULT_UNAVAILABLE";
        const debug = err && err.debugInfo ? ` ${JSON.stringify(err.debugInfo)}` : "";
        return { error: { code, message: `${(err && err.message) || String(e)}${debug}` } };
    }
}
