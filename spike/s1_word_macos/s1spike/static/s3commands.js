/* S3 spike: capability-evidence commands for Word, added to the S1 pane.
 *
 * Product-shaped:  s3_paragraph_ids, s3_resolve_id, s3_comments, s3_add_comment,
 *                  s3_reply, s3_resolve, cursor_show, cursor_clear
 * Test-only:       s3_state, s3_select, s3_mutate, s3_annotation (they simulate
 *                  the user or probe an API; the product must not copy them).
 *
 * cursor_show / cursor_clear only touch the task pane DOM (env.ui); they make
 * no Word API call at all, which is what spec §5.2 requires.
 */
(function (root) {
  "use strict";
  const base = typeof module !== "undefined" && module.exports ? require("./commands.js") : root.S1Commands;
  const { commands, CommandError, fnv1a } = base;

  function isNotFound(e) {
    const code = e && (e.code || (e.debugInfo && e.debugInfo.code));
    return code === "ItemNotFound" || /not\s*found/i.test(String((e && e.message) || ""));
  }

  async function loadParas(ctx, props = "items/text,items/uniqueLocalId,items/style") {
    const paras = ctx.document.body.paragraphs;
    paras.load(props);
    await ctx.sync();
    return paras.items;
  }

  function para(items, i) {
    if (i == null || i < 0 || i >= items.length) throw new CommandError("BAD_REQUEST", `no paragraph ${i}`);
    return items[i];
  }

  async function findComment(ctx, id) {
    const cs = ctx.document.body.getComments();
    cs.load("items/id");
    await ctx.sync();
    const c = cs.items.find((x) => x.id === id);
    if (!c) throw new CommandError("CONFLICT_NOT_FOUND", `comment ${id} not found`);
    return c;
  }

  Object.assign(commands, {
    async s3_paragraph_ids({ Word }) {
      return Word.run(async (ctx) => {
        const items = await loadParas(ctx);
        return items.map((p, i) => ({ index: i, id: p.uniqueLocalId, style: p.style, text: p.text, hash: fnv1a(p.text) }));
      });
    },

    /* Resolve a uniqueLocalId: by Document.getParagraphByUniqueLocalId when the
     * host has it, and independently by scanning the collection. */
    async s3_resolve_id({ Word }, { id }) {
      return Word.run(async (ctx) => {
        const out = { id, api: null, apiAvailable: typeof ctx.document.getParagraphByUniqueLocalId === "function" };
        if (out.apiAvailable) {
          try {
            const p = ctx.document.getParagraphByUniqueLocalId(id);
            p.load("text");
            await ctx.sync();
            out.api = { text: p.text };
          } catch (e) {
            out.api = { error: isNotFound(e) ? "ItemNotFound" : String(e.message || e) };
          }
        }
        const items = await loadParas(ctx, "items/text,items/uniqueLocalId");
        const index = items.findIndex((p) => p.uniqueLocalId === id);
        if (index < 0 && !(out.api && out.api.text != null)) {
          throw new CommandError("CONFLICT_NOT_FOUND", `paragraph id ${id} not resolvable`);
        }
        out.index = index < 0 ? null : index;
        out.text = index < 0 ? out.api.text : items[index].text;
        return out;
      });
    },

    async s3_comments({ Word }) {
      return Word.run(async (ctx) => {
        const cs = ctx.document.body.getComments();
        cs.load("items/id,items/content,items/authorName,items/authorEmail,items/creationDate,items/resolved");
        await ctx.sync();
        const extra = cs.items.map((c) => {
          const r = c.getRange();
          r.load("text");
          const reps = c.replies;
          reps.load("items/id,items/content,items/authorName,items/authorEmail,items/creationDate");
          return { r, reps };
        });
        await ctx.sync();
        return cs.items.map((c, i) => ({
          id: c.id, content: c.content, author: c.authorName, email: c.authorEmail,
          created: c.creationDate, resolved: c.resolved, anchor: extra[i].r.text,
          replies: extra[i].reps.items.map((x) => ({ id: x.id, content: x.content, author: x.authorName, email: x.authorEmail, created: x.creationDate })),
        }));
      });
    },

    async s3_add_comment({ Word }, { anchor, text }) {
      return Word.run(async (ctx) => {
        const m = ctx.document.body.search(anchor, { matchCase: true });
        m.load("items");
        await ctx.sync();
        if (m.items.length !== 1) throw new CommandError(m.items.length ? "AMBIGUOUS" : "CONFLICT_NOT_FOUND", `${m.items.length} matches`);
        const c = m.items[0].insertComment(text);
        c.load("id,content,authorName,authorEmail,creationDate");
        await ctx.sync();
        return { id: c.id, content: c.content, author: c.authorName, email: c.authorEmail, created: c.creationDate };
      });
    },

    async s3_reply({ Word }, { commentId, text }) {
      return Word.run(async (ctx) => {
        const c = await findComment(ctx, commentId);
        const r = c.reply(text);
        r.load("id,content,authorName,authorEmail,creationDate");
        await ctx.sync();
        return { id: r.id, content: r.content, author: r.authorName, email: r.authorEmail, created: r.creationDate };
      });
    },

    async s3_resolve({ Word }, { commentId, resolved = true }) {
      return Word.run(async (ctx) => {
        const c = await findComment(ctx, commentId);
        c.resolved = !!resolved;
        c.load("resolved");
        await ctx.sync();
        return { id: commentId, resolved: c.resolved };
      });
    },

    async cursor_show({ ui }, info) {
      if (!ui) throw new CommandError("UNSUPPORTED", "no task pane UI");
      ui.showCursor(info);
      return { shown: true };
    },

    async cursor_clear({ ui }) {
      if (!ui) throw new CommandError("UNSUPPORTED", "no task pane UI");
      ui.clearCursor();
      return { cleared: true };
    },

    // ---- test-only -------------------------------------------------------

    /* Everything the agent cursor must not change (spec §5.2). */
    async s3_state({ Word }, { raw = false } = {}) {
      return Word.run(async (ctx) => {
        const doc = ctx.document;
        doc.load("saved,changeTrackingMode");
        const body = doc.body;
        const ooxml = body.getOoxml();
        const sel = doc.getSelection();
        sel.load("text");
        const pre = body.getRange("Start").expandTo(sel.getRange("Start"));
        pre.load("text");
        const preEnd = body.getRange("Start").expandTo(sel.getRange("End"));
        preEnd.load("text");
        const props = doc.properties;
        props.load("author,lastAuthor");
        const cs = body.getComments();
        cs.load("items/id,items/content,items/resolved");
        const tcs = body.getTrackedChanges();
        tcs.load("items/type,items/text");
        await ctx.sync();
        return {
          selection: { text: sel.text, start: pre.text.length, end: preEnd.text.length },
          saved: doc.saved,
          tracking: doc.changeTrackingMode,
          ooxmlHash: fnv1a(ooxml.value),
          ooxmlLength: ooxml.value.length,
          ooxml: raw ? ooxml.value : undefined,
          comments: cs.items.map((c) => [c.id, c.content, c.resolved]),
          trackedChanges: tcs.items.map((t) => [t.type, t.text]),
          props: { author: props.author, lastAuthor: props.lastAuthor },
        };
      });
    },

    async s3_select({ Word }, { paragraph = null, text }) {
      return Word.run(async (ctx) => {
        const scope = paragraph == null ? ctx.document.body : para(await loadParas(ctx, "items"), paragraph);
        const m = scope.search(text, { matchCase: true });
        m.load("items");
        await ctx.sync();
        if (!m.items.length) throw new CommandError("CONFLICT_NOT_FOUND", text);
        m.items[0].select();
        await ctx.sync();
        return { selected: text };
      });
    },

    /* Simulated user edits that shift paragraphs. */
    async s3_mutate({ Word }, { op, index, text, after }) {
      return Word.run(async (ctx) => {
        const items = await loadParas(ctx, "items/text,items/style");
        const p = para(items, index);
        if (op === "insert_before") p.insertParagraph(text, "Before");
        else if (op === "delete") p.delete();
        else if (op === "append_text") p.insertText(text, "End");
        else if (op === "insert_after") p.insertParagraph(text, "After");
        else if (op === "enter_at_end") p.insertText("\n" + text, "End"); // like pressing Enter, then typing
        else if (op === "move_after") {
          // Cut/paste as the user would: a copy lands after `after`, the source goes.
          const np = para(items, after).insertParagraph(p.text, "After");
          np.style = p.style;
          p.delete();
        } else throw new CommandError("BAD_REQUEST", `unknown op ${op}`);
        await ctx.sync();
        const now = await loadParas(ctx, "items/text");
        return now.map((x) => x.text);
      });
    },

    /* Empty the scratch document so the run can repeat (tracking off for it). */
    async s3_reset({ Word }) {
      return Word.run(async (ctx) => {
        ctx.document.load("changeTrackingMode");
        await ctx.sync();
        const mode = ctx.document.changeTrackingMode;
        ctx.document.changeTrackingMode = "Off";
        const cs = ctx.document.body.getComments();
        cs.load("items");
        await ctx.sync();
        cs.items.forEach((c) => c.delete());
        ctx.document.body.getTrackedChanges().acceptAll();
        ctx.document.body.clear();
        ctx.document.changeTrackingMode = mode;
        await ctx.sync();
        return { reset: true, mode };
      });
    },

    /* Probe: critique annotations (WordApi 1.7) as an in-document cursor. */
    async s3_annotation({ Word, Office }, { action, paragraph, start = 0, length = 10 }) {
      if (!Office.context.requirements.isSetSupported("WordApi", "1.7")) {
        throw new CommandError("UNSUPPORTED", "WordApi 1.7 not supported");
      }
      return Word.run(async (ctx) => {
        if (action === "insert") {
          const items = await loadParas(ctx, "items");
          const ids = para(items, paragraph).insertAnnotations({
            critiques: [{ colorScheme: "Blue", start, length }],
          });
          await ctx.sync();
          return { ids: ids.value };
        }
        if (action === "remove") {
          const items = await loadParas(ctx, "items");
          const anns = para(items, paragraph).getAnnotations();
          anns.load("items/id");
          await ctx.sync();
          anns.items.forEach((a) => a.delete());
          await ctx.sync();
          return { removed: anns.items.length };
        }
        throw new CommandError("BAD_REQUEST", `unknown action ${action}`);
      });
    },
  });
})(typeof self !== "undefined" ? self : this);
