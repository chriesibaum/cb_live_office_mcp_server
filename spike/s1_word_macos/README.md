# S1 spike: Word on macOS

Throwaway prototype for backlog item **S1**. It runs a minimal task pane connected to a localhost HTTPS+WSS bridge on `127.0.0.1:47821`. A per-start token pairs the pane with the bridge.

```
control CLI ──wss role=control──┐
                                ▼
                    s1spike bridge (Python, websockets)
                                ▲  serves taskpane.html (+token), commands.js, icons
Word task pane ──wss role=pane──┘
```

## Offline tests (no Word needed)

```sh
uv run pytest          # bridge: TLS, token/origin auth, stale token, relay, errors, timeouts, manifest, certs
node --test tests/js   # pane commands against a fake Word object model
```

## Live run in Word

```sh
uv run python -m s1spike certs --trust   # local CA in login keychain (password prompt)
uv run python -m s1spike sideload        # manifest -> ~/Library/Containers/com.microsoft.Word/Data/Documents/wef
uv run python -m s1spike serve           # keep running
```

1. Quit and restart Word. Create a **new blank document** and leave it unsaved.
2. Go to **Insert › Add-ins › My Add-ins**. Under *Developer Add-ins*, pick **CB Live Office S1 spike**. The pane should show "connected".
3. `uv run python -m s1spike verify` (default `--undo applescript`; alternatives are `keystroke` or `manual`).

`verify` inserts fixture text into the empty document. It then runs two variants, each doing one tracked replace plus a `[Calvin & Hobbes] edited` comment followed by one undo:

* `single_sync`: the edit and the comment go in the same `context.sync()`.
* `split_sync`: the edit and the comment go in separate syncs inside one `Word.run`.

It writes the full JSON report to `results/`. Use `uv run python -m s1spike call <method> '<json>'` for ad-hoc commands, such as `get_paragraphs`, `snapshot` and `list_comments`.

Spike-only shortcuts that the product must not copy: `prepare_fixture` and `set_tracking` toggle tracking to set up the scratch document (D18).

## S3 (separate run)

`uv run python -m s1spike s3 [--reset] [--confirm] [--no-annotation]` runs the S3 checks in the same pane (commands in `static/s3commands.js`, harness in `s1spike/s3.py`): stable `uniqueLocalId`, native attribution with replies/resolve, the task-pane cursor and a critique-annotation probe. `--reset` empties the scratch document first. Offline tests: `node --test tests/js` (includes `s3commands.test.js`). Findings: [../s3_evidence/FINDINGS.md](../s3_evidence/FINDINGS.md).

## Findings

See `results/FINDINGS.md`, which is filled in from the live run.
