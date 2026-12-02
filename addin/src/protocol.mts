/* Wire contract between the task pane and the daemon's Word bridge (A5).
 *
 * One JSON object per websocket message.
 *
 * pane -> daemon
 *   {type: "hello", protocol, key, info, document: {title, track_changes}, active}
 *   {type: "response", id, result} | {type: "response", id, error: {code, message}}
 *   {type: "event", event: "activated"}
 *   {type: "event", event: "changed", document: {title, track_changes}}
 *
 * daemon -> pane
 *   {type: "welcome"}
 *   {type: "rejected", reason: "unsupported" | "protocol", message}
 *   {type: "call", id, method, params, deadline_ms?} (epoch ms, on every mutation)
 *
 * Must match `word.PROTOCOL_VERSION` and `word.REQUIRED_API` in the daemon.
 */

export const PROTOCOL_VERSION = 3;

/* WordApi 1.6: Paragraph.uniqueLocalId and body.getTrackedChanges() (S1).
 * changeTrackingMode and comments need only 1.4. */
export const REQUIRED_API = { name: "WordApi", version: "1.6" } as const;

export interface DocumentState {
  title: string;
  track_changes: boolean;
}

export interface PaneInfo {
  host: string | null;
  platform: string | null;
  version: string | null;
  api: string[]; // supported WordApi versions
  required: string; // e.g. "WordApi 1.6"
  supported: boolean;
}

export interface ErrorPayload {
  code: string;
  message: string;
}

export type Reply = { result: unknown } | { error: ErrorPayload };
