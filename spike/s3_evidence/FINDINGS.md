# S3 findings: capability evidence (Word and Writer on macOS)

Run on 2026-11-27. S3 runs separately from the S1/S2 checks: each editor has its own S3 harness and writes its own result file.

| Editor | Build | Harness | Result |
|---|---|---|---|
| Word | 16.115.2 (bundle `16.115.26112215`), Office.js `16.115.1122.2`, WordApi 1.1–1.9 | `spike/s1_word_macos`: `uv run python -m s1spike s3 [--reset] [--confirm]` | 47 pass, 2 fail ([raw](../s1_word_macos/results/s3-word-20261127-153612.json)) |
| Writer | LibreOffice 26.2.0.3, bundled Python 3.12.12 | `spike/s2_writer`: `python3 run_s3.py [--headless] [--hold N] [--confirm]` | 34 pass, 1 fail, headless and visible ([visible](../s2_writer/results/s3-results-visible.json), [headless](../s2_writer/results/s3-results-headless.json)) |

All 3 failures are the same finding (F1 below). The harness itself has no failing checks. The offline tests still pass: 18 JS tests (including 6 new S3 tests in `tests/js/s3commands.test.js`) and 14 pytest tests. S2 still passes 36/36 against the extended helper.

Visual checks were confirmed by eye during the run: the Word task-pane cursor line with its **Jump to** button, the Word critique underline, and the Writer status-bar text.

## ⚠️ Failed must-have

**F1: Paragraph IDs follow the paragraph mark in both editors.** When the user presses Enter at the end of a paragraph, or a paragraph is inserted directly after it, the paragraph's old ID now names the **new paragraph after it**, and the original paragraph gets a new ID.

- Word: `uniqueLocalId` after `insertParagraph(..., "After")` and after `insertText("\n…", "End")`.
- Writer: the helper's `SwXParagraph` reference after a paragraph break at the end (the original text node keeps the second half).

So an ID can **resolve successfully to the wrong paragraph**. The spec's rule "stable paragraph id values take precedence over indices" is unsafe as written. A resolved ID must still pass the `expect_hash` check. On a mismatch, fall back to index + hash, and otherwise return `CONFLICT_CHANGED`. The F9 safety guarantee still holds because of the hash. The ID is a locator hint, not proof of identity. **B2 must build on this**, so the spec now says it (§4.2, §5 rule 2, D36).

## A. Stable paragraph IDs

| Case | Word `uniqueLocalId` | Writer helper ID (held `SwXParagraph`) |
|---|---|---|
| Stable across reads / batches | ✅ | ✅ (Writer returns the same object per text node) |
| Paragraph inserted before (not adjacent) | ✅ | ✅ |
| Preceding paragraph deleted | ✅ | ✅ |
| Preceding paragraph moved below the target | ✅ (copy + delete) | ✅ (Ctrl+Alt+Down, and cut/paste via `XTransferableSupplier`) |
| Text typed in a preceding paragraph / in the target | ✅ | ✅ |
| Paragraph inserted directly before / Enter at the start | ✅ | ✅ |
| **Paragraph inserted directly after / Enter at the end** | ❌ F1 | ❌ F1 |
| Tracked insertion and tracked deletion before the target | ✅ (tracked-deleted paragraphs stay in the collection) | ✅ (same) |
| The moved paragraph itself | new ID (copy + delete) | Ctrl+Alt+Down keeps it; cut/paste gives a new one |
| The target moved itself | new ID (copy + delete) | Ctrl+Alt+Up keeps it |
| Target deleted | ID unresolvable → fallback | reference disposed → `CONFLICT_NOT_FOUND` → fallback |
| Target deletion undone | **same ID returns** | new node, ID lost |
| Lookup API | `Document.getParagraphByUniqueLocalId` (WordApi 1.6) works | helper dict, compare by identity |

Writer has no read-only paragraph identifier: `MetadataReference` is empty, and `ensureMetadataReference()` would write an `xml:id` into the document, so it isn't used. The helper-held reference relies on the helper running **inside soffice**, which the spec has now adopted (D3).

## B. Native attribution, replies, resolve (F13)

| | Word | Writer |
|---|---|---|
| Revision author / date | Word user profile name, date set ✅ | Profile user, date set ✅ |
| Comment author / date via the API | Word user, plus signed-in account email; date set ✅ | **Empty author, date `0000-00-00`** with `insertTextContent` (S2 finding 8, reproduced) |
| Reply | `Comment.reply()` nests under its thread, not top-level; author = Word user ✅ | `ParentName` nests (S2) ✅; empty author/date like comments |
| Resolve | `Comment.resolved` writable, read back, revertible, leaves other comments unchanged ✅ | ✅ (S2) |
| Document author / last modified by | unchanged ✅ | unchanged ✅ |

**Writer alternative for the comment-author gap (input for spec Q11 / B7):** dispatching `.uno:InsertAnnotation` with a `Text` argument makes **LibreOffice fill Author and Date from the profile**, just as when the user types a comment. Our code writes no author field, so F13 holds. The cost: the command needs a selection. The probe saves the user's selection, selects the anchor, dispatches, then restores the selection. The restored selection matched, and the probe added one undo entry inside its undo context. Not yet checked: whether the view scrolls or focus moves into the comment editor in a visible window, and replies through the UI (`.uno:ReplyComment` needs focus on a comment). The choice is between empty author (UNO), the dispatch route, or writing the profile name ourselves (forbidden by §5.1 today).

## C. Agent cursor without document change

| | Word (task pane) | Writer (status bar, `XStatusIndicator`) |
|---|---|---|
| Mechanism | `cursor_show`/`cursor_clear` update the pane DOM only; **no Word API call** (asserted offline: zero `Word.run`). **Jump to** selects only when clicked. | `frame.createStatusIndicator()`, then `start`/`setText`/`end` |
| Selection | unchanged ✅ | unchanged ✅ (selection and view cursor) |
| Content and formatting | unchanged ✅ (normalized body OOXML) | unchanged ✅ (text, paragraph styles, character props per portion) |
| Comments / revisions / doc props / tracking | unchanged ✅ | unchanged ✅ |
| Modified flag | `saved` stays `true` ✅ (document marked clean via AppleScript first; test-only) | `isModified()` stays `false` ✅ (`setModified(False)` first; test-only) |
| Undo history | adds nothing ✅ (one undo after cursor show/clear reverts the preceding edit) | adds nothing ✅ (undo/redo titles identical; cursor around an edit leaves exactly the edit's entry) |
| Visible | ✅ confirmed by eye | ✅ confirmed by eye (headless: indicator exists, nothing to show) |

Note for tests: Word's `body.getOoxml()` is **not deterministic**. The `w:rsid*` attributes and the `<w:rsid>` table in settings are regenerated on every export. Any content fingerprint must strip them (`VOLATILE` in `s1spike/s3.py`). Writer's view-cursor calls raise `no text selection` while focus is in a comment or a frame; the state probe now tolerates that. The cursor itself never needs the view cursor.

## D. Optional in-document visual

- **Word: critique annotations** (`Paragraph.insertAnnotations`, WordApi 1.7). A blue underline appeared (confirmed by eye). Inserting and removing it left selection, `saved`, normalized OOXML, comments, revisions and undo history unchanged. This meets the §5.2 hard rule **in one macOS run**. It is optional for B10, behind a check for WordApi 1.7; re-verify on Windows (C6) before relying on it there.
- **Writer: none.** No candidate API that leaves the document untouched was found or probed, so this is omitted as the spec requires.

## Spike-only shortcuts (not for the product)

The `test.*` methods (Writer) and the `s3_state`/`s3_select`/`s3_mutate`/`s3_reset`/`s3_annotation` commands (Word) simulate the user, toggle tracking, set the modified flag or empty the scratch document. They are test scaffolding. AppleScript is used only to read Word's user name, mark the document clean and press undo (D14 unchanged).
