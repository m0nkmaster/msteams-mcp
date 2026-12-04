/**
 * Unit tests for the opaque event cursors.
 */

import { describe, it, expect } from 'vitest';
import { decodeNewMessagesCursor, encodeNewMessagesCursor } from '../api/chatsvc-new-messages.js';
import {
  createScanCursor,
  cutScanBatch,
  decodeActivityCursor,
  encodeActivityCursor,
  newestScanCursorMs,
} from './cursor.js';

const NOW = Date.parse('2026-01-01T12:00:00.000Z');

describe('activity cursor', () => {
  it('round-trips the sync state and issue time', () => {
    const state = { version: 1 as const, syncState: 'token/abc==', at: NOW };
    const encoded = encodeActivityCursor(state);
    expect(encoded).toMatch(/^[A-Za-z0-9_-]+$/);
    expect(decodeActivityCursor(encoded)).toEqual(state);
  });

  it('rejects anything that is not an activity cursor', () => {
    expect(decodeActivityCursor('')).toBeNull();
    expect(decodeActivityCursor('not-json')).toBeNull();
    expect(decodeActivityCursor(Buffer.from('{"v":2,"s":"x","t":1}').toString('base64url'))).toBeNull();
    expect(decodeActivityCursor(Buffer.from('{"v":1,"s":"","t":1}').toString('base64url'))).toBeNull();
    expect(decodeActivityCursor(Buffer.from('{"v":1,"s":"x","t":"nope"}').toString('base64url'))).toBeNull();
  });
});

describe('scan cursor helpers', () => {
  it('creates a cursor that starts at a given instant', () => {
    const decoded = decodeNewMessagesCursor(createScanCursor(NOW));
    expect(decoded).toEqual({ version: 1, since: NOW, chats: {} });
  });

  it('reports the newest point reached, floor or per-chat watermark', () => {
    expect(newestScanCursorMs({ version: 1, since: NOW, chats: {} })).toBe(NOW);
    expect(newestScanCursorMs({
      version: 1,
      since: NOW - 60_000,
      chats: { a: String(NOW + 1000), b: 'not-a-number' },
    })).toBe(NOW + 1000);
  });

  it('moves only the returned conversations to the scan state, keeping their older pages', () => {
    const before = encodeNewMessagesCursor({
      version: 1,
      since: NOW - 60_000,
      chats: { a: String(NOW - 30_000), done: String(NOW - 40_000) },
      pending: { done: { older: 'old-done', through: NOW - 40_000 } },
    });
    const after = encodeNewMessagesCursor({
      version: 1,
      since: NOW,
      chats: { a: String(NOW - 30_000), b: String(NOW - 5_000), done: String(NOW - 1_000) },
      pending: { a: { older: 'page-2', through: NOW - 2_000 } },
    });

    const next = decodeNewMessagesCursor(cutScanBatch(before, after, new Set(['a', 'done'])));

    // a is mid backward walk: its older pages must still be fetched.
    expect(next?.chats.a).toBe(String(NOW - 30_000));
    expect(next?.pending).toEqual({ a: { older: 'page-2', through: NOW - 2_000 } });
    // done finished its walk, so its backlog goes.
    expect(next?.chats.done).toBe(String(NOW - 1_000));
    // b was withheld and the floor stays put, so b is scanned again.
    expect(next?.chats.b).toBeUndefined();
    expect(next?.since).toBe(NOW - 60_000);
  });

  it('returns the input unchanged when either cursor is not a scan cursor', () => {
    const base = createScanCursor(NOW);
    expect(cutScanBatch('nope', base, new Set(['a']))).toBe('nope');
    expect(cutScanBatch(base, 'nope', new Set(['a']))).toBe(base);
  });
});
