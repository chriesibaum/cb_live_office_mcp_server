# Unattended Word smoke test on macOS

**Goal:** Verify that the installed Word add-in can read unsaved text, make and undo a tracked edit, and reconnect after its pane closes, without human input during the run.

**Prerequisites:** A logged-in, unlocked Mac with Microsoft 365 Word activated, the CB Live Office add-in installed, the localhost certificate trusted, and macOS automation permissions granted. First-time setup and permission prompts are out of scope.

| Step | Pass condition |
|---|---|
| Create a disposable Word document, type a unique line, and open the CB Live Office pane. | `list_documents` lists the fixture, and `read` returns the exact unsaved text. |
| Turn on Track Changes in Word and make one `replace_text` call through the installed MCP server. | Word shows the tracked replacement and one edit-marker comment. The document is still unsaved. |
| Press **Cmd+Z** once. | The original text returns and the marker disappears. The earlier typing remains. |
| Close and reopen the task pane. | The fixture disappears from `list_documents` when the pane closes, then returns with a new document ID. `read` still returns the original text. |

**Safety and reporting:** Verify that the active Word document and the MCP target are the fixture before editing. Close only the fixture, without saving. Fail on unexpected dialogs or timeouts rather than waiting for input; report the failed step and the macOS and Word builds.

## Run it

From the repository root, with the installed `cb-live-office` executable on `PATH`:

```sh
uv run python -m tests.manual.word_smoke
```

Run from a terminal with Accessibility access and permission to automate Microsoft Word and System Events. The test uses the English Word accessibility labels and the installed MCP stdio server. Do not interact with Word during the run. The script creates and discards its own document and exits nonzero on any failed check or cleanup error. It is not part of the default pytest run.

The [smoke test](../tests/manual/word_smoke.py) reuses the native document-state checks from [word_c6_qualify.py](../tests/manual/word_c6_qualify.py); the broader concurrent-typing and attribution checks remain in the interactive qualification.

## Failure-path tests

```sh
uv run pytest -q tests/test_word_smoke.py
```

These tests simulate a Word dialog, ambiguous or mismatched document targets, pane connect/disconnect timeouts, and a cleanup refusal. They verify that the runner stops rather than editing the wrong document, and that it reports cleanup failures without hiding the original error. They run in the default pytest suite without launching Word or the installed MCP server.
