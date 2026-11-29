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

export interface CursorInfo {
  text: string; // "Calvin & Hobbes is editing: Heading › first words…"
  label: string;
  action: string; // "edit" | "comment"
  state: string; // "queued" | "running"
  paragraph: number | null;
  id: string | null; // uniqueLocalId
  hash: string | null; // visible-text hash when the daemon looked it up
  heading: string | null;
  preview: string | null;
}

/** The few DOM properties the view writes; injected so tests run under node. */
export interface CursorElements {
  box: { hidden: boolean | string };
  text: { textContent: string | null };
  jump: { hidden: boolean | string };
}

const optStr = (v: unknown): string | null => (typeof v === "string" && v ? v : null);

/** Validate the daemon's `cursor_show` params; throws on a malformed message. */
export function parseCursor(params: Record<string, unknown>): CursorInfo {
  if (typeof params.text !== "string" || !params.text) throw new Error("cursor text must be a non-empty string");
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
  current: CursorInfo | null = null;

  constructor(private el: CursorElements) {}

  show(info: CursorInfo): void {
    this.current = info;
    this.el.text.textContent = info.text;
    this.el.jump.hidden = info.paragraph == null && info.id == null;
    this.el.box.hidden = false;
  }

  clear(): void {
    this.current = null;
    this.el.box.hidden = true;
    this.el.text.textContent = "";
    this.el.jump.hidden = true;
  }
}

/** Which body paragraph **Jump to** selects: the cursor's paragraph by id and
 * hash, else by index and hash, else by id, else by index; null if none
 * exists now. `rows` are (uniqueLocalId, visible-text hash) per paragraph. */
export function jumpIndex(rows: readonly { id: string | null; hash: string }[], info: CursorInfo): number | null {
  const byId = info.id == null ? -1 : rows.findIndex((r) => r.id === info.id);
  const atIndex = info.paragraph != null && info.paragraph < rows.length ? info.paragraph : -1;
  if (info.hash != null) {
    if (byId >= 0 && rows[byId].hash === info.hash) return byId;
    if (atIndex >= 0 && rows[atIndex].hash === info.hash) return atIndex;
  }
  if (byId >= 0) return byId;
  return atIndex >= 0 ? atIndex : null;
}
