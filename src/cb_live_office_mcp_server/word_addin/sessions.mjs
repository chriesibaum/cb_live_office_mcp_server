/* Session overview in the task pane (spec F15, §4.1, B11).
 *
 * The daemon pushes `{type: "sessions", seq, sessions}` after `welcome` and
 * whenever a session connects, disconnects or finishes a tool call. Each
 * session has its UUID, name and last action: tool, document id, timestamp
 * and result. No document text. The view writes `textContent` only (names
 * come from the MCP client) and never touches Word.
 */
const str = (v) => (typeof v === "string" && v ? v : null);
function parseAction(raw) {
    if (!raw || typeof raw !== "object")
        return null;
    const a = raw;
    const tool = str(a.tool);
    const result = str(a.result);
    if (!tool || !result || typeof a.at !== "number")
        return null;
    const outcome = str(a.outcome) ?? (result === "ok" ? "success" : result.startsWith("CONFLICT_") ? "conflict" : "error");
    return { tool, document: str(a.document), at: a.at, result, outcome };
}
/** Validate the daemon's session list; drops malformed entries. */
export function parseSessions(raw) {
    if (!Array.isArray(raw))
        return [];
    const out = [];
    for (const item of raw) {
        if (!item || typeof item !== "object")
            continue;
        const s = item;
        const id = str(s.id);
        if (!id)
            continue;
        out.push({ id, name: str(s.name) ?? "Agent", last_action: parseAction(s.last_action) });
    }
    return out;
}
const pad = (n) => String(n).padStart(2, "0");
/** Local HH:MM:SS of an epoch timestamp in seconds. */
export function clock(at) {
    const d = new Date(at * 1000);
    return `${pad(d.getHours())}:${pad(d.getMinutes())}:${pad(d.getSeconds())}`;
}
/** One line per session. Same-named sessions are told apart by the start of their UUID. */
export function sessionLine(s, sameName) {
    const name = sameName ? `${s.name} (${s.id.slice(0, 8)})` : s.name;
    const a = s.last_action;
    if (!a)
        return `${name}: no action yet`;
    const doc = a.document ? ` ${a.document}` : "";
    const code = a.result === "ok" ? "" : ` (${a.result})`;
    return `${name}: ${a.tool}${doc} · ${a.outcome}${code} · ${clock(a.at)}`;
}
export class SessionsView {
    el;
    sessions = [];
    seq = -1;
    constructor(el) {
        this.el = el;
    }
    /** Show an overview unless a newer one was already shown. */
    update(seq, raw) {
        const n = typeof seq === "number" ? seq : this.seq + 1;
        if (n < this.seq)
            return;
        this.seq = n;
        this.render(parseSessions(raw));
    }
    /** Connection lost: nothing known. The next connection starts over. */
    clear() {
        this.seq = -1;
        this.render([]);
    }
    render(sessions) {
        this.sessions = sessions;
        const counts = new Map();
        for (const s of sessions)
            counts.set(s.name, (counts.get(s.name) ?? 0) + 1);
        this.el.count.textContent = String(sessions.length);
        this.el.list.textContent = sessions.map((s) => sessionLine(s, (counts.get(s.name) ?? 0) > 1)).join("\n");
    }
}
