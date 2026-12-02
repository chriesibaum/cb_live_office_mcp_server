/* Task pane entry point: status UI plus the connection to the daemon.
 *
 * One pane = one connected document. Closing the pane closes the websocket,
 * and the daemon unregisters the document (D19). The pane stores nothing in
 * the document: no settings, no auto-open flag, no custom properties.
 */

import { dispatch, jumpTo, paneInfo, type Env } from "./commands.mjs";
import { PaneConnection, type PaneState } from "./connection.mjs";
import { CursorView } from "./cursor.mjs";
import type { DocumentState } from "./protocol.mjs";
import { SessionsView } from "./sessions.mjs";

declare global {
  interface Window {
    CBLO_CONFIG: { wssUrl: string; checkUrl: string; token: string };
  }
}

const $ = (id: string) => document.getElementById(id) as HTMLElement;

function log(message: string): void {
  const line = `${new Date().toISOString().slice(11, 19)} ${message}\n`;
  $("log").textContent = (line + ($("log").textContent || "")).slice(0, 20000);
}

const STATE_TEXT: Record<PaneState, string> = {
  connecting: "connecting…",
  connected: "connected",
  retrying: "daemon not reachable, retrying…",
  reloading: "daemon restarted, reloading…",
  rejected: "not connected",
};

const cursor = new CursorView({ box: $("cursor"), text: $("cursor-text"), jump: $("jump") });
const sessions = new SessionsView({ count: $("session-count"), list: $("sessions") });

function setState(state: PaneState, detail?: string): void {
  if (state !== "connected") {
    cursor.clear(); // no daemon, no edit to show
    sessions.clear();
  }
  const el = $("state");
  el.textContent = detail ? `${STATE_TEXT[state]}: ${detail}` : STATE_TEXT[state];
  el.className = state === "connected" ? "ok" : state === "rejected" ? "bad" : "wait";
  log(el.textContent);
}

function debounce(fn: () => void, ms: number): () => void {
  let timer: ReturnType<typeof setTimeout> | undefined;
  return () => {
    clearTimeout(timer);
    timer = setTimeout(fn, ms);
  };
}

async function documentState(env: Env): Promise<DocumentState> {
  const reply = await dispatch(env, "doc_info", {});
  if ("error" in reply) throw new Error(reply.error.message);
  const { title, track_changes } = reply.result as DocumentState;
  $("title").textContent = title;
  return { title, track_changes };
}

function start(): void {
  const env: Env = { Word, Office, ui: cursor };
  // The only path from the agent cursor to Word: the user's click (§5.2).
  $("jump").addEventListener("click", () => {
    const info = cursor.current;
    if (!info) return;
    jumpTo(env, info).then(
      (r) => r.selected == null && log("jump: the paragraph is gone"),
      (e) => log(`jump failed: ${(e as Error).message}`),
    );
  });
  const info = paneInfo(Office);
  $("api").textContent = `Word ${info.version || "?"} · WordApi ${info.api[info.api.length - 1] || "none"}`;
  if (!info.supported) {
    // Still connect: the daemon then tells agents why Word is not available.
    $("version-error").textContent =
      `This version of Word is too old for cb-live-office: it needs ${info.required}. ` +
      `Update Word (Microsoft 365, current channel) and reopen this pane.`;
    $("version-error").hidden = false;
  }
  const cfg = window.CBLO_CONFIG;
  const conn = new PaneConnection({
    wssUrl: cfg.wssUrl,
    checkUrl: cfg.checkUrl,
    token: cfg.token,
    key: crypto.randomUUID(),
    WebSocket: WebSocket as unknown as ConstructorParameters<typeof PaneConnection>[0]["WebSocket"],
    fetch: (url, init) => fetch(url, init as RequestInit),
    reload: () => location.reload(),
    setTimeout: (fn, ms) => setTimeout(fn, ms),
    hello: async () => ({ info, document: await documentState(env) }),
    handle: async (method, params, deadline) => {
      const reply = await dispatch({ ...env, deadline }, method, params);
      if ("error" in reply) log(`✗ ${method}: ${reply.error.code} ${reply.error.message}`);
      return reply;
    },
    onState: setState,
    onSessions: (seq, list) => sessions.update(seq, list),
    log,
  });
  conn.start();

  // A selection change means the user is working in this document: tell the
  // daemon it is the active one (default target when `document` is omitted).
  const activated = debounce(() => conn.notify("activated"), 250);
  Office.context.document.addHandlerAsync(Office.EventType.DocumentSelectionChanged, activated);
  window.addEventListener("pagehide", () => conn.stop());
}

Office.onReady((ready) => {
  if (ready.host !== Office.HostType.Word) {
    setState("rejected", "this add-in runs in Word only");
    return;
  }
  try {
    start();
  } catch (e) {
    setState("rejected", (e as Error).message);
  }
});
