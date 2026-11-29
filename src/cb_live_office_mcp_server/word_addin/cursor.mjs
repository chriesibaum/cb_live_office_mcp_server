/* Agent cursor in the task pane (spec §5.2, B10).
 *
 * The daemon sends `cursor_show` / `cursor_clear`; they change the pane DOM
 * only and call no Word API, so the document, its selection, `saved` flag
 * and undo history stay as they are (S3). Word is touched only when the user
 * clicks **Jump to** (commands.jumpTo selects the paragraph).
 *
 * The daemon clears the cursor when the edit finishes or after 5 s idle; the
 * pane also clears it when its connection drops.
 */
const optStr = (v) => (typeof v === "string" && v ? v : null);
/** Validate the daemon's `cursor_show` params; throws on a malformed message. */
export function parseCursor(params) {
    if (typeof params.text !== "string" || !params.text)
        throw new Error("cursor text must be a non-empty string");
    const p = params.paragraph;
    const paragraph = typeof p === "number" && Number.isInteger(p) && p >= 0 ? p : null;
    return {
        text: params.text,
        label: optStr(params.label) ?? "",
        action: optStr(params.action) ?? "edit",
        state: optStr(params.state) ?? "running",
        paragraph,
        id: optStr(params.id),
        hash: optStr(params.hash),
        heading: optStr(params.heading),
        preview: optStr(params.preview),
    };
}
export class CursorView {
    el;
    current = null;
    constructor(el) {
        this.el = el;
    }
    show(info) {
        this.current = info;
        this.el.text.textContent = info.text;
        this.el.jump.hidden = info.paragraph == null && info.id == null;
        this.el.box.hidden = false;
    }
    clear() {
        this.current = null;
        this.el.box.hidden = true;
        this.el.text.textContent = "";
        this.el.jump.hidden = true;
    }
}
/** Which body paragraph **Jump to** selects: the cursor's paragraph by id and
 * hash, else by index and hash, else by id, else by index; null if none
 * exists now. `rows` are (uniqueLocalId, visible-text hash) per paragraph. */
export function jumpIndex(rows, info) {
    const byId = info.id == null ? -1 : rows.findIndex((r) => r.id === info.id);
    const atIndex = info.paragraph != null && info.paragraph < rows.length ? info.paragraph : -1;
    if (info.hash != null) {
        if (byId >= 0 && rows[byId].hash === info.hash)
            return byId;
        if (atIndex >= 0 && rows[atIndex].hash === info.hash)
            return atIndex;
    }
    if (byId >= 0)
        return byId;
    return atIndex >= 0 ? atIndex : null;
}
