// Run: npm test (from addin/). B11: the session overview in the task pane (spec F15).
import test from "node:test";
import assert from "node:assert/strict";
import { SessionsView, clock, parseSessions, sessionLine } from "../../src/cb_live_office_mcp_server/word_addin/sessions.mjs";
import { PaneConnection } from "../../src/cb_live_office_mcp_server/word_addin/connection.mjs";

const AT = new Date(2026, 10, 29, 14, 3, 7).getTime() / 1000;

function view() {
  const el = { count: { textContent: "" }, list: { textContent: "" } };
  return { el, ui: new SessionsView(el) };
}

const A = { id: "aaaaaaaa-1111-4000-8000-000000000001", name: "claude-code",
  last_action: { tool: "replace_text", document: "w1", at: AT, result: "CONFLICT_CHANGED", outcome: "conflict" } };
const B = { id: "bbbbbbbb-2222-4000-8000-000000000002", name: "claude-code",
  last_action: { tool: "read", document: "w1", at: AT, result: "ok", outcome: "success" } };
const C = { id: "cccccccc-3333-4000-8000-000000000003", name: "Agent" };

test("same-named sessions stay distinct; each line shows tool, document, outcome and time", () => {
  const { el, ui } = view();
  ui.update(1, [A, B, C]);
  assert.equal(el.count.textContent, "3");
  assert.deepEqual(el.list.textContent.split("\n"), [
    "claude-code (aaaaaaaa): replace_text w1 · conflict (CONFLICT_CHANGED) · 14:03:07",
    "claude-code (bbbbbbbb): read w1 · success · 14:03:07",
    "Agent: no action yet",
  ]);
});

test("a disconnected session disappears; an older overview never replaces a newer one", () => {
  const { el, ui } = view();
  ui.update(3, [A, B]);
  ui.update(4, [B]);
  assert.deepEqual(ui.sessions.map((s) => s.id), [B.id]);
  assert.equal(el.list.textContent, "claude-code: read w1 · success · 14:03:07", "unique name needs no id");
  ui.update(3, [A, B]); // late send
  assert.deepEqual(ui.sessions.map((s) => s.id), [B.id]);
  ui.clear(); // connection lost
  assert.deepEqual([el.count.textContent, el.list.textContent], ["0", ""]);
  ui.update(0, [A]); // a new connection starts over
  assert.deepEqual(ui.sessions.map((s) => s.id), [A.id]);
});

test("malformed entries are dropped; names are shown as text", () => {
  const sessions = parseSessions([null, 3, {}, { id: "" }, { id: "x1", name: "<b>evil</b>", last_action: { tool: "read" } },
    { id: "x2", last_action: { tool: "find", at: AT, result: "CONFLICT_NOT_FOUND" } }]);
  assert.deepEqual(sessions.map((s) => [s.id, s.name, s.last_action?.outcome ?? null]),
    [["x1", "<b>evil</b>", null], ["x2", "Agent", "conflict"]]);
  assert.deepEqual(parseSessions("nope"), []);
  assert.equal(sessionLine(sessions[0], false), "<b>evil</b>: no action yet");
  assert.equal(clock(AT), "14:03:07");
});

test("the connection hands sessions messages to onSessions only after welcome", async () => {
  const got = [];
  let socket;
  class FakeSocket {
    constructor() { socket = this; this.readyState = 0; this.sent = []; }
    send(d) { this.sent.push(JSON.parse(d)); }
    close() { this.readyState = 3; this.onclose?.({}); }
  }
  const conn = new PaneConnection({
    wssUrl: "wss://x/ws", checkUrl: "https://x/check", token: "t", key: "k", WebSocket: FakeSocket,
    fetch: async () => ({ status: 204 }), reload: () => {}, setTimeout: () => {},
    hello: async () => ({ info: { supported: true }, document: { title: "D", track_changes: true } }),
    handle: async () => ({ result: {} }), onState: () => {},
    onSessions: (seq, sessions) => got.push([seq, sessions]),
  });
  conn.start();
  socket.readyState = 1;
  await socket.onopen({});
  const receive = async (m) => { socket.onmessage({ data: JSON.stringify(m) }); await new Promise((r) => setImmediate(r)); };
  await receive({ type: "sessions", seq: 0, sessions: [A] });
  assert.deepEqual(got, [], "ignored before welcome");
  await receive({ type: "welcome" });
  await receive({ type: "sessions", seq: 1, sessions: [A, B] });
  assert.deepEqual(got, [[1, [A, B]]]);
  assert.equal(socket.sent.filter((m) => m.type !== "hello").length, 0, "no reply to a sessions message");
});
