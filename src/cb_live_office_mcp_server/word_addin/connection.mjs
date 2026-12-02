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
import { PROTOCOL_VERSION } from "./protocol.mjs";
const OPEN = 1;
export const BACKOFF_MS = [500, 1000, 2000, 4000, 5000];
export class PaneConnection {
    deps;
    ws = null;
    failures = 0;
    stopped = false;
    welcomed = false;
    editing = false; // Survives a websocket reconnect within the same pane.
    constructor(deps) {
        this.deps = deps;
    }
    get connected() {
        return this.welcomed && !!this.ws && this.ws.readyState === OPEN;
    }
    start() {
        this.open();
    }
    /** Stop for good (pane unloading). */
    stop() {
        this.stopped = true;
        this.ws?.close(1000, "pane closed");
    }
    /** Fire-and-forget event to the daemon; dropped while disconnected. */
    notify(event, data = {}) {
        if (this.connected)
            this.ws.send(JSON.stringify({ type: "event", event, ...data }));
    }
    log(message) {
        this.deps.log?.(message);
    }
    open() {
        if (this.stopped)
            return;
        this.deps.onState("connecting");
        this.welcomed = false;
        const url = `${this.deps.wssUrl}?token=${encodeURIComponent(this.deps.token)}`;
        let ws;
        try {
            ws = new this.deps.WebSocket(url);
        }
        catch (e) {
            this.log(`websocket failed: ${e.message}`);
            this.scheduleRecover();
            return;
        }
        this.ws = ws;
        ws.onopen = async () => {
            try {
                const hello = await this.deps.hello();
                ws.send(JSON.stringify({ type: "hello", protocol: PROTOCOL_VERSION, key: this.deps.key, active: true, ...hello }));
            }
            catch (e) {
                this.log(`hello failed: ${e.message}`);
                ws.close(1011, "hello failed");
            }
        };
        ws.onmessage = (ev) => void this.onMessage(ws, ev.data);
        ws.onerror = () => { };
        ws.onclose = () => {
            if (this.ws === ws)
                this.ws = null;
            this.welcomed = false;
            if (!this.stopped)
                this.scheduleRecover();
        };
    }
    async onMessage(ws, raw) {
        let msg;
        try {
            msg = JSON.parse(String(raw));
        }
        catch {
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
                if (this.welcomed)
                    this.deps.onSessions?.(msg.seq, msg.sessions);
                return;
            case "call": {
                const edit = msg.deadline_ms !== undefined;
                if (edit && this.editing) {
                    ws.send(JSON.stringify({ type: "response", id: msg.id, error: {
                            code: "EDIT_PENDING", message: "A previous Word edit is still running. Wait and re-read before editing.",
                        } }));
                    return;
                }
                if (edit)
                    this.editing = true;
                let reply;
                try {
                    reply = await this.deps.handle(String(msg.method), msg.params, msg.deadline_ms);
                }
                finally {
                    if (edit)
                        this.editing = false;
                }
                if (ws.readyState === OPEN)
                    ws.send(JSON.stringify({ type: "response", id: msg.id, ...reply }));
                return;
            }
        }
    }
    scheduleRecover() {
        if (this.stopped)
            return;
        const delay = BACKOFF_MS[Math.min(this.failures, BACKOFF_MS.length - 1)];
        this.failures++;
        this.deps.onState("retrying");
        this.deps.setTimeout(() => void this.recover(), delay);
    }
    /** Probe the daemon to decide between reconnect, reload and waiting. */
    async recover() {
        if (this.stopped)
            return;
        let status;
        try {
            status = (await this.deps.fetch(`${this.deps.checkUrl}?token=${encodeURIComponent(this.deps.token)}`, { cache: "no-store" })).status;
        }
        catch {
            this.scheduleRecover(); // daemon not running (yet)
            return;
        }
        if (status === 403) {
            this.stopped = true;
            this.deps.onState("reloading");
            this.deps.reload();
        }
        else if (status >= 200 && status < 300) {
            this.open();
        }
        else {
            this.scheduleRecover();
        }
    }
}
