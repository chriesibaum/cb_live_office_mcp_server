// The pane's connection and recovery logic with fake WebSocket, fetch and timers.
import test from "node:test";
import assert from "node:assert/strict";
import { BACKOFF_MS, PaneConnection } from "../../src/cb_live_office_mcp_server/word_addin/connection.mjs";
import { PROTOCOL_VERSION } from "../../src/cb_live_office_mcp_server/word_addin/protocol.mjs";

const tick = () => new Promise((r) => setImmediate(r));

function harness({ fetchStatus = 204, handle } = {}) {
  const h = {
    sockets: [],
    timers: [],
    fetches: [],
    states: [],
    reloads: 0,
    fetchStatus, // number, or "down" to throw like a refused connection
    handled: [],
  };
  class FakeSocket {
    constructor(url) {
      this.url = url;
      this.readyState = 0;
      this.sent = [];
      this.closed = null;
      this.onopen = this.onmessage = this.onclose = this.onerror = null;
      h.sockets.push(this);
    }
    send(data) { this.sent.push(JSON.parse(data)); }
    close(code, reason) {
      this.closed = { code, reason };
      this.readyState = 3;
      this.onclose?.({});
    }
    // test drivers
    async open() { this.readyState = 1; await this.onopen?.({}); }
    async receive(msg) { this.onmessage?.({ data: JSON.stringify(msg) }); await tick(); }
    drop() { this.readyState = 3; this.onclose?.({}); }
  }
  h.conn = new PaneConnection({
    wssUrl: "wss://localhost:47830/ws",
    checkUrl: "https://localhost:47830/check",
    token: "tok/en+1",
    key: "pane-key",
    WebSocket: FakeSocket,
    fetch: async (url) => {
      h.fetches.push(url);
      if (h.fetchStatus === "down") throw new TypeError("Failed to fetch");
      return { status: h.fetchStatus };
    },
    reload: () => { h.reloads++; },
    setTimeout: (fn, ms) => { h.timers.push({ fn, ms }); },
    hello: async () => ({ info: { supported: true, version: "16.115" }, document: { title: "Doc", track_changes: true } }),
    handle: handle ?? (async (method, params) => { h.handled.push([method, params]); return { result: { echo: method } }; }),
    onState: (s, d) => h.states.push(d ? `${s}:${d}` : s),
  });
  h.last = () => h.sockets[h.sockets.length - 1];
  h.fireTimer = async () => { const t = h.timers.shift(); await t.fn(); await tick(); return t.ms; };
  return h;
}

async function connectedHarness(opts) {
  const h = harness(opts);
  h.conn.start();
  await h.last().open();
  await h.last().receive({ type: "welcome" });
  return h;
}

test("connects with the token and says hello with protocol, key, info and document", async () => {
  const h = harness();
  h.conn.start();
  const ws = h.last();
  assert.equal(ws.url, "wss://localhost:47830/ws?token=tok%2Fen%2B1");
  await ws.open();
  assert.deepEqual(ws.sent, [{
    type: "hello", protocol: PROTOCOL_VERSION, key: "pane-key", active: true,
    info: { supported: true, version: "16.115" }, document: { title: "Doc", track_changes: true },
  }]);
  assert.equal(h.conn.connected, false, "not connected before welcome");
  await ws.receive({ type: "welcome" });
  assert.equal(h.conn.connected, true);
  assert.deepEqual(h.states, ["connecting", "connected"]);
});

test("answers calls with the same id", async () => {
  const h = await connectedHarness();
  await h.last().receive({ type: "call", id: 7, method: "get_paragraphs", params: { start: 1 } });
  assert.deepEqual(h.handled, [["get_paragraphs", { start: 1 }]]);
  assert.deepEqual(h.last().sent.at(-1), { type: "response", id: 7, result: { echo: "get_paragraphs" } });
});

test("events are sent only while connected", async () => {
  const h = harness();
  h.conn.start();
  await h.last().open();
  h.conn.notify("activated");
  assert.equal(h.last().sent.length, 1, "only hello before welcome");
  await h.last().receive({ type: "welcome" });
  h.conn.notify("activated");
  assert.deepEqual(h.last().sent.at(-1), { type: "event", event: "activated" });
});

test("reconnecting the same pane cannot bypass an outstanding edit", async () => {
  let finish;
  const h = await connectedHarness({ handle: async (method) => {
    if (method === "insert_paragraphs") await new Promise((resolve) => { finish = resolve; });
    return { result: method };
  } });
  const edit = { type: "call", id: 1, method: "insert_paragraphs", deadline_ms: Date.now() + 10000 };
  await h.last().receive(edit);
  h.last().drop();
  await h.fireTimer();
  const ws = h.last();
  await ws.open();
  await ws.receive({ type: "welcome" });
  await ws.receive({ ...edit, id: 2, method: "add_comment" });
  assert.equal(ws.sent.at(-1).error.code, "EDIT_PENDING");
  await ws.receive({ type: "call", id: 3, method: "get_paragraphs" });
  assert.equal(ws.sent.at(-1).result, "get_paragraphs");
  finish();
  await tick();
  await ws.receive({ ...edit, id: 4, method: "add_comment" });
  assert.equal(ws.sent.at(-1).result, "add_comment");
});

test("a rejected pane shows the reason and does not retry", async () => {
  const h = harness();
  h.conn.start();
  await h.last().open();
  await h.last().receive({ type: "rejected", reason: "unsupported", message: "Word 16.40 is too old: needs WordApi 1.6" });
  assert.equal(h.states.at(-1), "rejected:Word 16.40 is too old: needs WordApi 1.6");
  assert.deepEqual(h.timers, []);
  assert.equal(h.sockets.length, 1);
});

test("same daemon back (probe 204): reconnect on the same page", async () => {
  const h = await connectedHarness();
  h.last().drop();
  assert.equal(h.states.at(-1), "retrying");
  assert.equal(await h.fireTimer(), BACKOFF_MS[0]);
  assert.deepEqual(h.fetches, ["https://localhost:47830/check?token=tok%2Fen%2B1"]);
  assert.equal(h.sockets.length, 2, "new websocket");
  assert.equal(h.reloads, 0);
  await h.last().open();
  await h.last().receive({ type: "welcome" });
  assert.equal(h.conn.connected, true);
});

test("restarted daemon (probe 403, stale token): reload the page", async () => {
  const h = await connectedHarness({ fetchStatus: 403 });
  h.last().drop();
  await h.fireTimer();
  assert.equal(h.reloads, 1);
  assert.equal(h.states.at(-1), "reloading");
  assert.equal(h.sockets.length, 1, "no reconnect with the stale token");
  assert.deepEqual(h.timers, []);
});

test("daemon down: keep probing with capped backoff, then recover", async () => {
  const h = await connectedHarness({ fetchStatus: "down" });
  h.last().drop();
  const delays = [];
  for (let i = 0; i < 7; i++) delays.push(await h.fireTimer());
  assert.deepEqual(delays, [500, 1000, 2000, 4000, 5000, 5000, 5000]);
  assert.equal(h.sockets.length, 1);
  h.fetchStatus = 403; // a new daemon came up
  await h.fireTimer();
  assert.equal(h.reloads, 1);
});

test("a refused handshake is retried through the probe, and backoff resets after welcome", async () => {
  const h = await connectedHarness();
  h.last().drop();
  await h.fireTimer(); // probe 204 -> new socket
  h.last().drop(); // handshake refused (browser sees only a close)
  assert.equal(h.timers[0].ms, BACKOFF_MS[1]);
  await h.fireTimer();
  await h.last().open();
  await h.last().receive({ type: "welcome" });
  h.last().drop();
  assert.equal(h.timers[0].ms, BACKOFF_MS[0], "reset after a successful connection");
});

test("stop() closes for good", async () => {
  const h = await connectedHarness();
  h.conn.stop();
  assert.deepEqual(h.last().closed, { code: 1000, reason: "pane closed" });
  assert.deepEqual(h.timers, []);
});
