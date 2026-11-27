/* S1 spike: Word commands executed by the task pane.
 *
 * Every command is `async (env, params) => result` where env = {Word, Office}.
 * The Word object is injected so tests can run against a fake (tests/js).
 * Each command is exactly one Word.run batch (spec §5 rule 4).
 */
(function (root) {
  "use strict";

  const API_SETS = {
    WordApi: ["1.1", "1.2", "1.3", "1.4", "1.5", "1.6", "1.7", "1.8", "1.9", "1.10", "1.11", "1.12"],
    WordApiDesktop: ["1.1", "1.2", "1.3", "1.4", "1.5", "1.6", "1.7", "1.8", "1.9"],
    WordApiHiddenDocument: ["1.3", "1.4", "1.5"],
  };

  // Minimum generally available set needed for S1: changeTrackingMode +
  // Range.insertComment (WordApi 1.4). WordApi 1.6 adds getTrackedChanges()
  // and Paragraph.uniqueLocalId, which the verify run uses when available.
  const REQUIRED = { name: "WordApi", version: "1.4" };

  class CommandError extends Error {
    constructor(code, message) {
      super(message);
      this.code = code;
    }
  }

  function fnv1a(text) {
    let h = 0x811c9dc5;
    for (let i = 0; i < text.length; i++) {
      h ^= text.charCodeAt(i);
      h = Math.imul(h, 0x01000193) >>> 0;
    }
    return h.toString(16).padStart(8, "0");
  }

  function supported(Office, name, version) {
    try {
      return !!Office.context.requirements.isSetSupported(name, version);
    } catch (e) {
      return false;
    }
  }

  function apiSupport(Office) {
    const out = {};
    for (const [name, versions] of Object.entries(API_SETS)) {
      out[name] = versions.filter((v) => supported(Office, name, v));
    }
    return out;
  }

  const commands = {
    async info({ Word, Office }) {
      const diag = (Office.context && Office.context.diagnostics) || {};
      const result = {
        host: diag.host,
        platform: diag.platform,
        version: diag.version,
        apiSets: apiSupport(Office),
        required: REQUIRED,
        requiredSupported: supported(Office, REQUIRED.name, REQUIRED.version),
        documentUrl: (Office.context.document && Office.context.document.url) || "",
      };
      await Word.run(async (ctx) => {
        const doc = ctx.document;
        doc.load("saved");
        try {
          await ctx.sync();
          result.saved = doc.saved;
        } catch (e) {
          result.saved = null;
        }
      });
      return result;
    },

    async get_tracking({ Word }) {
      return Word.run(async (ctx) => {
        ctx.document.load("changeTrackingMode");
        await ctx.sync();
        return { mode: ctx.document.changeTrackingMode };
      });
    },

    // Spike-only helper for fixture setup; the product never toggles tracking (D18).
    async set_tracking({ Word }, { mode }) {
      return Word.run(async (ctx) => {
        ctx.document.changeTrackingMode = mode;
        await ctx.sync();
        return { mode };
      });
    },

    async get_paragraphs({ Word, Office }, { start = 0, end = null } = {}) {
      const withIds = supported(Office, "WordApi", "1.6");
      return Word.run(async (ctx) => {
        const paras = ctx.document.body.paragraphs;
        paras.load(withIds ? "items/text,items/style,items/uniqueLocalId" : "items/text,items/style");
        await ctx.sync();
        const stop = end == null ? paras.items.length : Math.min(end, paras.items.length);
        const out = [];
        for (let i = start; i < stop; i++) {
          const p = paras.items[i];
          out.push({ index: i, id: withIds ? p.uniqueLocalId : null, style: p.style, text: p.text, hash: fnv1a(p.text) });
        }
        return { count: paras.items.length, paragraphs: out };
      });
    },

    // Inserts fixture paragraphs into an empty document with tracking off, then
    // restores the previous tracking mode. Spike-only.
    async prepare_fixture({ Word }, { paragraphs }) {
      return Word.run(async (ctx) => {
        const body = ctx.document.body;
        body.load("text");
        ctx.document.load("changeTrackingMode");
        await ctx.sync();
        const previousMode = ctx.document.changeTrackingMode;
        if (body.text.trim() !== "") return { inserted: false, previousMode };
        ctx.document.changeTrackingMode = "Off";
        body.insertText(paragraphs.join("\n"), "Start");
        ctx.document.changeTrackingMode = previousMode;
        await ctx.sync();
        return { inserted: true, previousMode };
      });
    },

    /* Text-anchored replace (spec §5 rule 1) with an optional marker comment
     * on the replacement. `split_sync` puts the comment in a second sync to
     * observe whether Word groups undo per Word.run or per sync. */
    async replace_text({ Word }, params) {
      const { old, occurrence = null, within_paragraph = null, track = true, comment = null, split_sync = false } = params;
      const replacement = params.new;
      if (typeof old !== "string" || old === "") throw new CommandError("BAD_REQUEST", "old must be a non-empty string");
      if (typeof replacement !== "string") throw new CommandError("BAD_REQUEST", "new must be a string");
      return Word.run(async (ctx) => {
        let syncs = 0;
        const doc = ctx.document;
        doc.load("changeTrackingMode");
        let scope = doc.body;
        if (within_paragraph != null) {
          const paras = doc.body.paragraphs;
          paras.load("items");
          await ctx.sync();
          syncs++;
          if (within_paragraph < 0 || within_paragraph >= paras.items.length) {
            throw new CommandError("CONFLICT_NOT_FOUND", `paragraph ${within_paragraph} does not exist`);
          }
          scope = paras.items[within_paragraph];
        }
        const matches = scope.search(old, { matchCase: true });
        matches.load("items/text");
        await ctx.sync();
        syncs++;

        if (track && doc.changeTrackingMode === "Off") {
          throw new CommandError("TRACKING_OFF", "track changes is off; ask the user to enable it or pass track=false");
        }
        const n = matches.items.length;
        if (n === 0) throw new CommandError("CONFLICT_NOT_FOUND", "text not found");
        let target;
        if (occurrence != null) {
          if (occurrence < 1 || occurrence > n) throw new CommandError("CONFLICT_NOT_FOUND", `occurrence ${occurrence} of ${n}`);
          target = matches.items[occurrence - 1];
        } else if (n > 1) {
          throw new CommandError("AMBIGUOUS", `${n} matches; pass occurrence or within_paragraph`);
        } else {
          target = matches.items[0];
        }

        const inserted = target.insertText(replacement, "Replace");
        let commentObj = null;
        if (comment != null && split_sync) {
          await ctx.sync();
          syncs++;
        }
        if (comment != null) {
          commentObj = inserted.insertComment(comment);
          commentObj.load("id");
        }
        await ctx.sync();
        syncs++;
        return { matches: n, trackingMode: doc.changeTrackingMode, commentId: commentObj ? commentObj.id : null, syncs };
      });
    },

    async list_comments({ Word }) {
      return Word.run(async (ctx) => {
        const comments = ctx.document.body.getComments();
        comments.load("items/id,items/content,items/authorName,items/resolved,items/creationDate");
        await ctx.sync();
        const ranges = comments.items.map((c) => {
          const r = c.getRange();
          r.load("text");
          return r;
        });
        await ctx.sync();
        return comments.items.map((c, i) => ({
          id: c.id,
          content: c.content,
          author: c.authorName,
          resolved: c.resolved,
          created: c.creationDate,
          anchor: ranges[i].text,
        }));
      });
    },

    async get_tracked_changes({ Word, Office }) {
      if (!supported(Office, "WordApi", "1.6")) throw new CommandError("UNSUPPORTED", "getTrackedChanges needs WordApi 1.6");
      return Word.run(async (ctx) => {
        const tcs = ctx.document.body.getTrackedChanges();
        tcs.load("items/type,items/text,items/author,items/date");
        await ctx.sync();
        return tcs.items.map((t) => ({ type: t.type, text: t.text, author: t.author, date: t.date }));
      });
    },

    async snapshot(env) {
      const out = {
        tracking: (await commands.get_tracking(env)).mode,
        paragraphs: (await commands.get_paragraphs(env, {})).paragraphs,
        comments: await commands.list_comments(env),
      };
      try {
        out.trackedChanges = await commands.get_tracked_changes(env);
      } catch (e) {
        out.trackedChanges = null;
      }
      return out;
    },
  };

  async function dispatch(env, method, params) {
    const fn = Object.prototype.hasOwnProperty.call(commands, method) ? commands[method] : null;
    if (!fn) return { error: { code: "UNKNOWN_METHOD", message: method } };
    try {
      return { result: await fn(env, params || {}) };
    } catch (e) {
      const code = e && e.code && e instanceof CommandError ? e.code : "PANE_ERROR";
      const info = e && e.debugInfo ? ` ${JSON.stringify(e.debugInfo)}` : "";
      return { error: { code, message: `${(e && e.message) || e}${info}` } };
    }
  }

  const api = { commands, dispatch, CommandError, fnv1a, REQUIRED };
  if (typeof module !== "undefined" && module.exports) module.exports = api;
  else root.S1Commands = api;
})(typeof self !== "undefined" ? self : this);
