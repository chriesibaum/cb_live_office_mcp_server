/* Session overview in the task pane (spec F15, §4.1, B11).
 *
 * The daemon pushes `{type: "sessions", seq, sessions}` after `welcome` and
 * whenever a session connects, disconnects or finishes a tool call. Each
 * session has its UUID, name and last action: tool, document id, timestamp
 * and result. No document text. The view writes `textContent` only (names
 * come from the MCP client) and never touches Word.
 */

export interface LastAction {
  tool: string;
  document: string | null;
  at: number; // seconds since the epoch
  result: string; // "ok" or an error code
  outcome: string; // "success" | "conflict" | "error"
}

export interface SessionInfo {
  id: string;
  name: string;
  last_action: LastAction | null;
}

/** The few DOM properties the view writes; injected so tests run under node. */
export interface SessionElements {
  count: { textContent: string | null };
  list: { textContent: string | null };
}

const str = (v: unknown): string | null => (typeof v === "string" && v ? v : null);

function parseAction(raw: unknown): LastAction | null {
  if (!raw || typeof raw !== "object") return null;
  const a = raw as Record<string, unknown>;
  const tool = str(a.tool);
  const result = str(a.result);
  if (!tool || !result || typeof a.at !== "number") return null;
  const outcome = str(a.outcome) ?? (result === "ok" ? "success" : result.startsWith("CONFLICT_") ? "conflict" : "error");
  return { tool, document: str(a.document), at: a.at, result, outcome };
}

/** Validate the daemon's session list; drops malformed entries. */
export function parseSessions(raw: unknown): SessionInfo[] {
  if (!Array.isArray(raw)) return [];
  const out: SessionInfo[] = [];
  for (const item of raw) {
    if (!item || typeof item !== "object") continue;
    const s = item as Record<string, unknown>;
    const id = str(s.id);
    if (!id) continue;
    out.push({ id, name: str(s.name) ?? "Agent", last_action: parseAction(s.last_action) });
  }
  return out;
}

const pad = (n: number) => String(n).padStart(2, "0");

/** Local HH:MM:SS of an epoch timestamp in seconds. */
export function clock(at: number): string {
  const d = new Date(at * 1000);
  return `${pad(d.getHours())}:${pad(d.getMinutes())}:${pad(d.getSeconds())}`;
}

/** One line per session. Same-named sessions are told apart by the start of their UUID. */
export function sessionLine(s: SessionInfo, sameName: boolean): string {
  const name = sameName ? `${s.name} (${s.id.slice(0, 8)})` : s.name;
  const a = s.last_action;
  if (!a) return `${name}: no action yet`;
  const doc = a.document ? ` ${a.document}` : "";
  const code = a.result === "ok" ? "" : ` (${a.result})`;
  return `${name}: ${a.tool}${doc} · ${a.outcome}${code} · ${clock(a.at)}`;
}

export class SessionsView {
  sessions: SessionInfo[] = [];
  private seq = -1;

  constructor(private el: SessionElements) {}

  /** Show an overview unless a newer one was already shown. */
  update(seq: unknown, raw: unknown): void {
    const n = typeof seq === "number" ? seq : this.seq + 1;
    if (n < this.seq) return;
    this.seq = n;
    this.render(parseSessions(raw));
  }

  /** Connection lost: nothing known. The next connection starts over. */
  clear(): void {
    this.seq = -1;
    this.render([]);
  }

  private render(sessions: SessionInfo[]): void {
    this.sessions = sessions;
    const counts = new Map<string, number>();
    for (const s of sessions) counts.set(s.name, (counts.get(s.name) ?? 0) + 1);
    this.el.count.textContent = String(sessions.length);
    this.el.list.textContent = sessions.map((s) => sessionLine(s, (counts.get(s.name) ?? 0) > 1)).join("\n");
  }
}
