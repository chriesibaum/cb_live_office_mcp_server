# S2 · Writer on macOS — spike results

Run on 2026-11-27 · macOS 27.2.1 (arm64) · **LibreOffice 26.2.0.3** (build `afbbd0df0edb6d40b450b0337ac646b0913a760c`) · LO-bundled Python 3.12.12.

Result: **36/36 checks pass**, both headless and with a visible window (`results/s2-results-*.json`). Finding 1 changed the architecture: the helper now runs in-process as a LibreOffice extension (spec D3).

## Files

| File | Purpose |
|---|---|
| `lo_helper.py` | Minimal helper. Runs inside soffice and serves line-delimited JSON-RPC 2.0 on a 0600 Unix socket in a 0700 directory. |
| `run_s2.py` | Harness (stdlib Python 3.10+, no `uno` needed). Starts an isolated LibreOffice with a throw-away profile, opens the fixture as an unsaved `Untitled 1` and runs the checks. |
| `fixtures/s2.fodt` | Fixture with track changes on. It is opened with `-n` (new from template), so the document stays unsaved. |

```sh
python3 spike/s2_writer/run_s2.py              # visible window
python3 spike/s2_writer/run_s2.py --headless
python3 spike/s2_writer/run_s2.py --headless --threading worker   # reproduces finding 3 (hangs, then times out)
```

The harness never touches the user's running LibreOffice or profile. `test.*` RPC methods stand in for the human (toggle tracking, type text, undo) and inspect state. They are not product API.

## Findings

1. **Blocker for spec D3 / §4.1 "UNO helper": LO's Python can't be started by our daemon on macOS.** Both `LibreOfficePython` binaries (`Resources/python` → `Python.app/.../LibreOfficePython`, and `Frameworks/.../bin/python3.12`) carry a *parent launch constraint*: the parent process must be signed with identifier `org.libreoffice.script` by team `7P5S3ZLCN7`. Only `MacOS/soffice` qualifies. Any other launch is killed with `SIGKILL (Code Signature Invalid)`, `CODESIGNING` / "Launch Constraint Violation". That includes a shell, Python or the daemon, and disabling the sandbox doesn't help. So "the daemon spawns a helper on LO's Python that connects over loopback UNO" does not work on macOS with current LO.
   *Spike workaround:* the helper runs **inside soffice** through the Python script provider. It is started by passing `vnd.sun.star.script:lo_helper.py$start?language=Python&location=user` on the soffice command line, and it talks to the daemon over a user-only Unix socket. This removes the need for the unauthenticated TCP UNO socket (`ooSetupConnectionURL`, spec §8), but the helper's lifecycle is now tied to soffice. For a normally started LibreOffice, the product would ship it as an `.oxt` extension with an `OnStartApp` job, installed by `setup` through `unopkg`. **Decided 2026-11-27:** adopt the in-process extension helper (spec D3, D20 revised; D34, D35 added; backlog A6/C3–C7 updated).
2. **Range comments need a forward selection.** `insertTextContent(range, Annotation, absorb=True)` raises `RuntimeException: no SwTextAttr inserted?` when the range is a `findAll` result, a cursor created from one, or a right-to-left selection. It works only for a cursor whose mark is at the start and point at the end. Point comments always work. The helper normalises ranges first (`_forward_cursor`).
3. **Run UNO calls on soffice's main thread.** Calls made from the helper's socket thread work for reads and edits. However, `storeToURL` (used only by the test export) deadlocked, so `--threading worker` hangs. The helper now marshals every request through `com.sun.star.awt.AsyncCallback` (default). This adds roughly 15–35 ms per call (read 2 → 20 ms, tracked replace 12 → 45 ms). That is well inside N5 but is a fixed overhead.
4. **Tracked replacement.** `range.setString(new)` with tracking on records the change but leaves the range spanning both the deleted and the inserted text, so a marker can't be anchored on it. The helper inserts the new text after the old, selects it, then calls `setString("")` on the old range. Revisions: `Delete` + `Insert`, author = profile user (`S2 Tester`).
5. **Tracked deletions stay in `getString()`.** After the replace, the paragraph reads `…the lazy dogsleepy cat.` Reads must walk text portions and skip `Redline`/`Delete` spans (`visible_text`, which passes). Text search (`findAll`) also matches deleted text, so A8 must filter matches inside deletions.
6. **One undo step.** `XUndoManager.enterUndoContext`/`leaveUndoContext` around replace + marker comment gives exactly one undo entry (titled e.g. `Calvin & Hobbes: replace text`). One `undo()` restores the text and removes the marker and all revisions. Failed edits (`CONFLICT_NOT_FOUND`, `AMBIGUOUS`, `TRACKING_OFF`) add no undo entries.
7. **Comment marker is itself tracked.** With tracking on, inserting the marker annotation adds an extra `Insert` revision with comment `Comment added` (plus one more empty `Insert`). The user will see these in Manage Changes. Undo removes them with the edit.
8. **F13 attribution gap for comments.** Revisions get the profile author automatically. Comments inserted through UNO get **no author and no date**: `Author=''`, `DateTimeValue` all zeros. The helper doesn't write them, so F13 holds, but LibreOffice will show agent comments without an author or date. **Decision needed** for S3/B7: accept this, or allow setting Author/Date to the *current profile user* (that would write an author field, which §5.1 forbids today).
9. **Replies work.** Annotations expose `ParentName` (also `ParaId`/`ParaIdParent`, `Resolved`). A new annotation with `ParentName = <parent Name>` reads back as a reply and is stored as `loext:parent-name="…"`. Comment `Name`s (`__Annotation__72_…`) work as handles for `reply_to`.
10. **Resolution works, independently of replies.** Setting `Resolved=True/False` on one comment reads back correctly, leaves other comments unchanged and is stored as `loext:resolved="true"`. → §7 "Comment replies / resolve" for LibreOffice can be ✅ on 26.2. S3 should still confirm in the UI that the reply nests under its thread.
11. **Other checks.** The document was found via `Desktop.getComponents()` without the helper opening it. It is unsaved (`url=''`), and the read includes unsaved typing. `track=false` edits never toggle `RecordChanges` and record no revisions. The modified flag becomes `True` after edits (expected; the agent never saves). Document IDs used: `RuntimeUID`.

## S3 (separate harness)

`python3 spike/s2_writer/run_s3.py [--headless] [--hold N] [--confirm]` runs the S3 checks (`fixtures/s3.fodt`; `s3.*`, `cursor.*` and new `test.*` methods in `lo_helper.py`): stable paragraph IDs, native attribution, and the status-bar cursor. Results go to `results/s3-results-*.json`; findings are in [../s3_evidence/FINDINGS.md](../s3_evidence/FINDINGS.md).
