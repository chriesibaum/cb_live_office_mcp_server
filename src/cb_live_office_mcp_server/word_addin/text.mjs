/* Text targets, the pane's half (spec §5 rule 1, A8, A10).
 *
 * The same rules as the daemon's `addressing.find_text`: exact,
 * case-sensitive, never across paragraphs, overlapping matches count. The
 * pane uses them inside its Word.run to pick the match to edit. When there is
 * not exactly one, it writes nothing and returns all matches, and the daemon
 * builds the error (`addressing.select_match`), so the messages are defined
 * once, in Python.
 */
export function findText(texts, needle, withinParagraph) {
    const out = [];
    if (!needle)
        return out;
    texts.forEach((text, index) => {
        if (withinParagraph != null && index !== withinParagraph)
            return;
        for (let pos = text.indexOf(needle); pos !== -1; pos = text.indexOf(needle, pos + 1)) {
            out.push([index, pos, pos + needle.length]);
        }
    });
    return out;
}
/** The match the target names, or null when the daemon must report CONFLICT_NOT_FOUND/AMBIGUOUS. */
export function selectMatch(matches, occurrence) {
    if (occurrence != null)
        return occurrence >= 1 && occurrence <= matches.length ? matches[occurrence - 1] : null;
    return matches.length === 1 ? matches[0] : null;
}
/** Starts of the matches Word's search returns: left to right, never overlapping. */
export function searchStarts(text, needle) {
    const out = [];
    if (!needle)
        return out;
    for (let pos = text.indexOf(needle); pos !== -1; pos = text.indexOf(needle, pos + needle.length))
        out.push(pos);
    return out;
}
/** Word's search treats `^` as an escape (^p, ^t, ^l, ...); a line break in Paragraph.text is \v. */
export function wordSearchString(text) {
    return text.replace(/\^/g, "^^").replace(/\v/g, "^l").replace(/\t/g, "^t");
}
/** Word rejects longer search strings. */
export const MAX_WORD_SEARCH = 255;
/** The span a deletion occupies in `text`, or null when `text` does not hold it there. */
export function deletionSpan(text, prefixLength, deleted) {
    if (!deleted || text.substr(prefixLength, deleted.length) !== deleted)
        return null;
    return [prefixLength, prefixLength + deleted.length];
}
/** Sorted, merged spans. */
export function normalizeSpans(spans) {
    const out = [];
    for (const [a, b] of [...spans].sort((x, y) => x[0] - y[0])) {
        const last = out[out.length - 1];
        if (last && a <= last[1])
            last[1] = Math.max(last[1], b);
        else
            out.push([a, b]);
    }
    return out;
}
export function visibleText(text, spans) {
    let out = "";
    let pos = 0;
    for (const [a, b] of spans) {
        out += text.slice(pos, a);
        pos = b;
    }
    return out + text.slice(pos);
}
/** Visible offset -> Paragraph.text offset. At a deletion boundary, `afterHidden` picks the side. */
export function toFullOffset(spans, visible, afterHidden) {
    let shift = 0;
    for (const [a, b] of spans) {
        const at = a - shift; // the span's position in visible coordinates
        if (at < visible || (at === visible && afterHidden))
            shift += b - a;
        else
            break;
    }
    return visible + shift;
}
