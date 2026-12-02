/* The pane's websocket connection to the daemon, with recovery (A5, spec §8, D12).
 *
 * The daemon embeds a per-start token in the page it serves. After a drop
 * the pane probes `GET /check?token=…`:
 *   204 → same daemon is back (or never left): reconnect;
 *   403 → a new daemon with a new token: reload the page to pick it up;
 *   no answer → the daemon is down: retry with backoff.
 * A browser WebSocket cannot see the HTTP status of a refused handshake,
 * which is why the probe exists.
 *
 * Everything the class touches is injected, so it runs under `node --test`.
 */

import { PROTOCOL_VERSION, type DocumentState, type PaneInfo, type Reply } from "./protocol.mjs";

export type PaneState = "connecting" | "connected" | "retrying" | "reloading" | "rejected";

export interface SocketLike {
  onopen: ((ev: unknown) => void) | null;
  onmessage: ((ev: { data: unknown }) => void) | null;
  onclose: ((ev: unknown) => void) | null;
  onerror: ((ev: unknown) => void) | null;
  readyState: number;
  send(data: string): void;
  close(code?: number, reason?: string): void;
}

export interface Hello {
  info: PaneInfo;
  document: DocumentState;
}

export interface ConnectionDeps {
  wssUrl: string; // wss://localhost:<port>/ws
  checkUrl: string; // https://localhost:<port>/check
  token: string;
  key: string; // identifies this pane (= this document) to the daemon
  WebSocket: new (url: string) => SocketLike;
  fetch: (url: string, init?: { cache?: string }) => Promise<{ status: number }>;
  reload: () => void;
  setTimeout: (fn: () => void, ms: number) => unknown;
  hello: () => Promise<Hello>;
  handle: (method: string, params: unknown, deadline?: number) => Promise<Reply>;
  onState: (state: PaneState, detail?: string) => void;
  onSessions?: (seq: unknown, sessions: unknown) => void; // B11 session overview
  log?: (message: string) => void;
}

const OPEN = 1;
export const BACKOFF_MS = [500, 1000, 2000, 4000, 5000];

export class PaneConnection {
  private ws: SocketLike | null = null;
  private failures = 0;
  private stopped = false;
  private welcomed = false;
  private editing = false; // Survives a websocket reconnect within the same pane.

  constructor(private deps: ConnectionDeps) {}

  get connected(): boolean {
    return this.welcomed && !!this.ws && this.ws.readyState === OPEN;
  }

  start(): void {
    this.open();
  }

  /** Stop for good (pane unloading). */
  stop(): void {
    this.stopped = true;
    this.ws?.close(1000, "pane closed");
  }

  /** Fire-and-forget event to the daemon; dropped while disconnected. */
  notify(event: string, data: Record<string, unknown> = {}): void {
    if (this.connected) this.ws!.send(JSON.stringify({ type: "event", event, ...data }));
  }

  private log(message: string): void {
    this.deps.log?.(message);
  }

  private open(): void {
    if (this.stopped) return;
    this.deps.onState("connecting");
    this.welcomed = false;
    const url = `${this.deps.wssUrl}?token=${encodeURIComponent(this.deps.token)}`;
    let ws: SocketLike;
    try {
      ws = new this.deps.WebSocket(url);
    } catch (e) {
      this.log(`websocket failed: ${(e as Error).message}`);
      this.scheduleRecover();
      return;
    }
    this.ws = ws;
    ws.onopen = async () => {
      try {
        const hello = await this.deps.hello();
        ws.send(JSON.stringify({ type: "hello", protocol: PROTOCOL_VERSION, key: this.deps.key, active: true, ...hello }));
      } catch (e) {
        this.log(`hello failed: ${(e as Error).message}`);
        ws.close(1011, "hello failed");
      }
    };
    ws.onmessage = (ev) => void this.onMessage(ws, ev.data);
    ws.onerror = () => {};
    ws.onclose = () => {
      if (this.ws === ws) this.ws = null;
      this.welcomed = false;
      if (!this.stopped) this.scheduleRecover();
    };
  }

  private async onMessage(ws: SocketLike, raw: unknown): Promise<void> {
    let msg: {
      type?: string; id?: unknown; method?: string; params?: unknown; reason?: string; message?: string;
      seq?: unknown; sessions?: unknown;
      deadline_ms?: number;
    };
    try {
      msg = JSON.parse(String(raw));
    } catch {
      return;
    }
    switch (msg.type) {
      case "welcome":
        this.failures = 0;
        this.welcomed = true;
        this.deps.onState("connected");
        return;
      case "rejected":
        // Unsupported Word or a protocol mismatch: retrying cannot help.
        this.stopped = true;
        this.deps.onState("rejected", msg.message || msg.reason || "rejected by the daemon");
        ws.close(1000, "rejected");
        return;
      case "sessions":
        if (this.welcomed) this.deps.onSessions?.(msg.seq, msg.sessions);
        return;
      case "call": {
        const edit = msg.deadline_ms !== undefined;
        if (edit && this.editing) {
          ws.send(JSON.stringify({ type: "response", id: msg.id, error: {
            code: "EDIT_PENDING", message: "A previous Word edit is still running. Wait and re-read before editing.",
          } }));
          return;
        }
        if (edit) this.editing = true;
        let reply: Reply;
        try {
          reply = await this.deps.handle(String(msg.method), msg.params, msg.deadline_ms);
        } finally {
          if (edit) this.editing = false;
        }
        if (ws.readyState === OPEN) ws.send(JSON.stringify({ type: "response", id: msg.id, ...reply }));
        return;
      }
    }
  }

  private scheduleRecover(): void {
    if (this.stopped) return;
    const delay = BACKOFF_MS[Math.min(this.failures, BACKOFF_MS.length - 1)];
    this.failures++;
    this.deps.onState("retrying");
    this.deps.setTimeout(() => void this.recover(), delay);
  }

  /** Probe the daemon to decide between reconnect, reload and waiting. */
  async recover(): Promise<void> {
    if (this.stopped) return;
    let status: number;
    try {
      status = (await this.deps.fetch(`${this.deps.checkUrl}?token=${encodeURIComponent(this.deps.token)}`, { cache: "no-store" })).status;
    } catch {
      this.scheduleRecover(); // daemon not running (yet)
      return;
    }
    if (status === 403) {
      this.stopped = true;
      this.deps.onState("reloading");
      this.deps.reload();
    } else if (status >= 200 && status < 300) {
      this.open();
    } else {
      this.scheduleRecover();
    }
  }
}
