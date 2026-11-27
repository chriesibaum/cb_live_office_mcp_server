# S1 findings: Word on macOS

Run on 2026-11-27. Raw data: `s1-verify-20261127-144527.json`, plus one manual ⌘Z check described below.

## Environment

| | |
|---|---|
| Word build | 16.115.2 (bundle `16.115.26112215`); Office.js `diagnostics.version` = `16.115.1122.2` |
| Supported API sets | WordApi 1.1 to 1.9 (1.10 to 1.12 not supported); WordApiDesktop 1.1 to 1.5 (1.6 to 1.9 not supported); WordApiHiddenDocument 1.3 to 1.5 |
| Required generally available set | **WordApi 1.4** for `changeTrackingMode` and `Range.insertComment`. **WordApi 1.6** for `body.getTrackedChanges()` and `Paragraph.uniqueLocalId`. Both are available, so v0.1 can require WordApi 1.6. |

## Setup

| Step | Observation |
|---|---|
| Certificate | Private CA plus a localhost leaf (SAN `localhost`, `127.0.0.1`, 397 days), generated with system `openssl`. Trusting it took one `security add-trusted-cert -r trustRoot` into the login keychain, which showed one macOS password prompt. Word showed **no** extra certificate prompt; the task pane's WKWebView uses the system trust store. |
| Cert detail | Leaf needs `authorityKeyIdentifier` and `subjectKeyIdentifier`, otherwise strict verifiers (Python 3.14) reject it. |
| Sideload | Writing the manifest to `~/Library/Containers/com.microsoft.Word/Data/Documents/wef/` and restarting Word worked. In 16.115 the entry point is **Home › Add-ins › More Add-ins › My Add-ins › Developer Add-ins**, not *Insert* (the user couldn't find it under Insert at first). |
| Connection | Pane connects to `wss://localhost:47821` and the bridge listens on `127.0.0.1` only. Resolving `localhost` caused no problems. Token and origin checks are covered by the offline tests. |

## Verification (unsaved document, tracking on)

| Check | Result |
|---|---|
| Read paragraph (text, style, `uniqueLocalId`, hash) | ✅ |
| Tracked replace (`search` then `insertText(..., "Replace")`) | ✅ recorded as Deleted + Added revisions |
| Marker comment `[Calvin & Hobbes] edited` anchored on the new text | ✅ |
| Document still unsaved afterwards (`url == ""`, `saved == false`) | ✅ |
| Author of revisions and comments | The Word user profile name, assigned by Word; the spike writes no author field (F13 ✅) |
| `uniqueLocalId` across an edit inside the paragraph | unchanged (moves are left for S3) |
| **One undo, edit and comment in the same `context.sync()`** | ✅ both removed, with AppleScript `undo` **and** with a manual ⌘Z |
| One undo, edit and comment in separate syncs within one `Word.run` | ❌ only the comment removed; the tracked replacement remained |

## Consequences

1. **Undo groups by `context.sync()`, not by `Word.run`.** For N4, each edit tool must do all reads and checks first, then send every write (replacement plus marker comment) in a **single final sync**. Spec §5 rule 4, the §7 matrix and decision D33 now say this.
2. A10's marker comment is safe for single undo when it uses that pattern.
3. AppleScript `undo active document` behaves like ⌘Z for test automation. This applies to tests only; there is no AppleScript backend (D14).
4. The pane should check for WordApi 1.6 on load, not 1.4, because the plan relies on `uniqueLocalId` and `getTrackedChanges`.
