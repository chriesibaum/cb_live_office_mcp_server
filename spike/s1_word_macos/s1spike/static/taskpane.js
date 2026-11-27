/* S1 spike task pane: connects to the local bridge and executes commands. */
(function () {
  "use strict";
  const cfg = window.S1_CONFIG;
  const $ = (id) => document.getElementById(id);
  let failures = 0;

  function log(msg) {
    const line = `${new Date().toISOString().slice(11, 19)} ${msg}\n`;
    $("log").textContent = (line + $("log").textContent).slice(0, 20000);
  }

  function setState(text, ok) {
    $("state").textContent = text;
    $("state").className = ok ? "ok" : "bad";
  }

  // Agent cursor (spec §5.2): task pane DOM only. Word is touched only when
  // the user clicks "Jump to", which selects the paragraph.
  let cursorParagraphId = null;
  const ui = {
    showCursor(info) {
      const where = [info.heading, info.preview].filter(Boolean).join(" › ");
      $("cursor-text").textContent = `${info.label || "Agent"} is editing: ${where}`;
      cursorParagraphId = info.paragraphId || null;
      $("jump").hidden = !cursorParagraphId;
      $("cursor").hidden = false;
    },
    clearCursor() {
      $("cursor").hidden = true;
      $("cursor-text").textContent = "";
      cursorParagraphId = null;
    },
  };

  function jumpTo() {
    const id = cursorParagraphId;
    if (!id) return;
    Word.run(async (ctx) => {
      ctx.document.getParagraphByUniqueLocalId(id).select();
      await ctx.sync();
    }).catch((e) => log(`jump failed: ${e.message}`));
  }

  async function connect() {
    const env = { Word, Office, ui };
    const info = (await S1Commands.dispatch(env, "info", {})).result || {};
    $("api").textContent = `Word ${info.version || "?"} · WordApi ${(info.apiSets && info.apiSets.WordApi || []).slice(-1)[0] || "none"}`;
    if (!info.requiredSupported) {
      setState(`Word too old: needs ${S1Commands.REQUIRED.name} ${S1Commands.REQUIRED.version}`, false);
    }
    const ws = new WebSocket(`${cfg.wssUrl}?role=pane&token=${encodeURIComponent(cfg.token)}`);
    ws.onopen = () => {
      failures = 0;
      ws.send(JSON.stringify({ type: "hello", info }));
      setState("connected", true);
      log("connected");
    };
    ws.onmessage = async (ev) => {
      const msg = JSON.parse(ev.data);
      if (msg.type !== "call") return;
      log(`→ ${msg.method}`);
      const reply = await S1Commands.dispatch(env, msg.method, msg.params);
      log(reply.error ? `✗ ${msg.method}: ${reply.error.code} ${reply.error.message}` : `✓ ${msg.method}`);
      ws.send(JSON.stringify({ type: "response", id: msg.id, ...reply }));
    };
    ws.onclose = async () => {
      setState("disconnected — retrying", false);
      failures++;
      // The token rotates on every bridge start: once the server answers
      // again, reload the page to pick up the new token.
      if (failures >= 2) {
        try {
          const r = await fetch("taskpane.html", { cache: "no-store" });
          if (r.ok) return location.reload();
        } catch (e) { /* server still down */ }
      }
      setTimeout(connect, Math.min(1000 * failures, 5000));
    };
  }

  Office.onReady((ready) => {
    $("jump").addEventListener("click", jumpTo);
    if (ready.host !== Office.HostType.Word) {
      setState("not running in Word", false);
      return;
    }
    connect().catch((e) => { setState(`error: ${e.message}`, false); log(e.stack || e); });
  });
})();
