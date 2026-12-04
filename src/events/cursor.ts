/**
 * Opaque cursors for MCP Events.
 *
 * `teams.message.new` reuses the incremental scan cursor from
 * `api/chatsvc-new-messages.ts`. `teams.mention` and `teams.reply` are served
 * by the activity feed, whose `syncState` is already an opaque watermark, so
 * it is wrapped with the time it was issued to support `maxAgeMs`.
 */

import {
  decodeNewMessagesCursor,
  encodeNewMessagesCursor,
  type NewMessagesCursor,
} from '../api/chatsvc-new-messages.js';

/** Decoded activity-feed cursor. */
export interface ActivityCursorState {
  version: 1;
  /** Opaque `syncState` from the activity feed. */
  syncState: string;
  /** When the cursor was issued (epoch ms), for `maxAgeMs`. */
  at: number;
}

/** Encodes an activity cursor as opaque base64url. */
export function encodeActivityCursor(state: ActivityCursorState): string {
  return Buffer.from(
    JSON.stringify({ v: state.version, s: state.syncState, t: state.at }),
    'utf8'
  ).toString('base64url');
}

/** Decodes an activity cursor, returning null for anything else. */
export function decodeActivityCursor(value: string): ActivityCursorState | null {
  if (!value) return null;

  let parsed: unknown;
  try {
    parsed = JSON.parse(Buffer.from(value, 'base64url').toString('utf8'));
  } catch {
    return null;
  }

  if (!parsed || typeof parsed !== 'object' || Array.isArray(parsed)) return null;
  const raw = parsed as Record<string, unknown>;
  if (raw.v !== 1) return null;
  if (typeof raw.s !== 'string' || raw.s.length === 0) return null;
  if (typeof raw.t !== 'number' || !Number.isFinite(raw.t) || raw.t < 0) return null;

  return { version: 1, syncState: raw.s, at: raw.t };
}

/** A cursor that starts the scan at `sinceMs` ("start from now"). */
export function createScanCursor(sinceMs: number): string {
  return encodeNewMessagesCursor({ version: 1, since: sinceMs, chats: {} });
}

/**
 * The newest point a scan cursor has reached, in epoch ms. The poll floor is
 * only where unscanned conversations start; per-chat watermarks are message
 * IDs, which Teams also uses as epoch-ms arrival times.
 */
export function newestScanCursorMs(cursor: NewMessagesCursor): number {
  let newest = cursor.since;
  for (const messageId of Object.values(cursor.chats)) {
    const parsed = Number(messageId);
    if (Number.isFinite(parsed) && parsed > newest) newest = parsed;
  }
  return newest;
}

/**
 * Builds the cursor for a batch cut short by `maxEvents`.
 *
 * The returned conversations take the scan's own state for them, including any
 * older pages still to fetch (`pending`). Everything else stays at `before`
 * and is scanned again, so nothing withheld is skipped.
 */
export function cutScanBatch(
  before: string,
  after: string,
  returned: ReadonlySet<string>
): string {
  const state = decodeNewMessagesCursor(before);
  const next = decodeNewMessagesCursor(after);
  if (!state || !next) return before;

  const pending = { ...state.pending };
  for (const conversationId of returned) {
    const mark = next.chats[conversationId];
    if (mark !== undefined) state.chats[conversationId] = mark;
    const backlog = next.pending?.[conversationId];
    if (backlog) pending[conversationId] = backlog;
    else delete pending[conversationId];
  }
  state.pending = Object.keys(pending).length ? pending : undefined;
  return encodeNewMessagesCursor(state);
}
