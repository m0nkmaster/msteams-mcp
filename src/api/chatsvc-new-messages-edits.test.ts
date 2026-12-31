/**
 * Edits in teams_get_new_messages (includeEdits).
 *
 * With startTime, chatsvc returns every message changed after that time:
 * new ones, and older ones that were edited, reacted to or deleted. Only
 * edits after the cursor are returned, and the cursor moves past the other
 * changes so the chat is not fetched again on every poll. An edit made while a
 * sweep reads older pages comes in the next sweep, once.
 */

import { describe, it, expect, vi, beforeEach } from 'vitest';
import { httpRequest } from '../utils/http.js';
import { requireMessageAuthWithConfig } from '../utils/auth-guards.js';
import { ok } from '../types/result.js';
import { parseConversation, type ChatSummary } from './chatsvc-conversations.js';
import {
  decodeNewMessagesCursor,
  encodeNewMessagesCursor,
  getNewMessages,
  orderNewMessages,
  selectConversationsToScan,
  type NewMessageItem,
} from './chatsvc-new-messages.js';

vi.mock('../utils/http.js', () => ({ httpRequest: vi.fn() }));
vi.mock('../utils/auth-guards.js', () => ({ requireMessageAuthWithConfig: vi.fn() }));

const mockHttp = vi.mocked(httpRequest);
const BASE = 'https://teams.microsoft.com';
const CONVERSATION_ID = '19:abc@thread.v2';
const USER_MRI = '8:orgid:me';
/** The chat's mark in the cursor: everything up to here was already returned. */
const MARK = new Date('2026-06-30T09:00:00Z').getTime();
const NOW = MARK + 3_600_000;
const iso = (ms: number) => new Date(ms).toISOString();
const httpOk = <T>(data: T) => ok({ status: 200, headers: new Headers(), data });
const cursorAtMark = encodeNewMessagesCursor({ version: 1, since: MARK, chats: { [CONVERSATION_ID]: String(MARK) } });

/** A chat whose last message is before the mark, and whose last change is at `lastChange`. */
const chatChangedAt = (lastChange: number) => ({
  id: CONVERSATION_ID,
  threadProperties: { topic: 'Project' },
  lastMessage: { id: String(MARK - 60_000), originalarrivaltime: iso(MARK - 60_000), imdisplayname: 'Alice', content: 'x' },
  lastUpdatedMessageVersion: lastChange,
});

/** A message from Alice that arrived at `id` and last changed at `version`. */
const message = (id: number, version: number, properties: Record<string, unknown> = {}) => ({
  id: String(id),
  version: String(version),
  messagetype: 'RichText/Html',
  content: '<p>new text</p>',
  from: '8:orgid:alice',
  imdisplayname: 'Alice',
  originalarrivaltime: iso(id),
  properties,
});

/** Answers the conversation list with `chat`, and every message request with `messages`. */
function serve(chat: unknown, messages: unknown[]) {
  mockHttp.mockImplementation(async url => url.includes('/conversations?')
    ? httpOk({ conversations: [chat] })
    : httpOk({ messages }));
}

const messageRequests = () => mockHttp.mock.calls.filter(([url]) => !String(url).includes('/conversations?'));

beforeEach(() => {
  vi.clearAllMocks();
  vi.mocked(requireMessageAuthWithConfig).mockReturnValue(
    ok({ auth: { skypeToken: 'skype', authToken: 'bearer', userMri: USER_MRI }, region: 'amer', baseUrl: BASE })
  );
});

describe('parseConversation lastChangeTime', () => {
  type Case = { name: string; lastUpdatedMessageVersion: unknown; want: string | undefined };
  it.each<Case>([
    { name: 'a number in epoch ms', lastUpdatedMessageVersion: MARK, want: iso(MARK) },
    { name: 'digits in a string', lastUpdatedMessageVersion: String(MARK), want: iso(MARK) },
    { name: 'zero', lastUpdatedMessageVersion: 0, want: undefined },
    { name: 'missing', lastUpdatedMessageVersion: undefined, want: undefined },
  ])('reads $name', ({ lastUpdatedMessageVersion, want }) => {
    const chat = parseConversation({ id: CONVERSATION_ID, lastUpdatedMessageVersion });
    expect(chat?.lastChangeTime).toBe(want);
  });
});

describe('selectConversationsToScan with a change after the last message', () => {
  const chat: ChatSummary = {
    conversationId: CONVERSATION_ID,
    topic: 'Project',
    chatType: 'group',
    lastMessageTime: iso(MARK - 60_000),
    lastChangeTime: iso(MARK + 60_000),
    lastMessageFrom: 'Alice',
    lastMessagePreview: 'x',
  };
  const cursor = decodeNewMessagesCursor(cursorAtMark);

  it.each([
    { includeEdits: false, want: [] },
    { includeEdits: true, want: [CONVERSATION_ID] },
  ])('selects $want with includeEdits $includeEdits', ({ includeEdits, want }) => {
    const { conversations } = selectConversationsToScan([chat], cursor, MARK, 30, includeEdits);
    expect(conversations.map(c => c.conversationId)).toEqual(want);
  });
});

describe('getNewMessages with includeEdits', () => {
  const editedAt = MARK + 60_000;
  const oldId = MARK - 120_000;

  it('returns an older message edited after the cursor, once', async () => {
    serve(chatChangedAt(editedAt), [message(oldId, editedAt, { edittime: editedAt })]);

    const first = await getNewMessages({ after: cursorAtMark, includeEdits: true, now: NOW });
    if (!first.ok) throw Error(first.error.message);
    expect(first.value.items).toEqual([{
      conversationId: CONVERSATION_ID,
      topic: 'Project',
      chatType: 'group',
      messageId: String(oldId),
      senderName: 'Alice',
      editedAt: iso(editedAt),
      sentAt: iso(oldId),
      snippet: 'new text',
      isEdit: true,
    }]);
    expect(String(messageRequests()[0][0])).toContain(`startTime=${MARK}`);
    expect(decodeNewMessagesCursor(first.value.nextAfter)?.chats[CONVERSATION_ID]).toBe(String(editedAt));

    mockHttp.mockClear();
    const second = await getNewMessages({ after: first.value.nextAfter, includeEdits: true, now: NOW });
    if (!second.ok) throw Error(second.error.message);
    expect(second.value.items).toEqual([]);
    expect(messageRequests()).toHaveLength(0);
  });

  it('does not fetch or return edits without includeEdits', async () => {
    serve(chatChangedAt(editedAt), [message(oldId, editedAt, { edittime: editedAt })]);

    const result = await getNewMessages({ after: cursorAtMark, now: NOW });
    if (!result.ok) throw Error(result.error.message);
    expect(result.value.items).toEqual([]);
    expect(messageRequests()).toHaveLength(0);
  });

  type Change = { name: string; edittime?: number };
  it.each<Change>([
    { name: 'a reaction' },
    { name: 'a reaction to a message edited before the cursor', edittime: MARK - 1_000 },
  ])('moves past $name without returning it', async ({ edittime }) => {
    const changedAt = MARK + 30_000;
    serve(chatChangedAt(changedAt), [message(oldId, changedAt, edittime === undefined ? { emotions: [] } : { edittime })]);

    const first = await getNewMessages({ after: cursorAtMark, includeEdits: true, now: NOW });
    if (!first.ok) throw Error(first.error.message);
    expect(first.value.items).toEqual([]);
    expect(decodeNewMessagesCursor(first.value.nextAfter)?.chats[CONVERSATION_ID]).toBe(String(changedAt));

    mockHttp.mockClear();
    const second = await getNewMessages({ after: first.value.nextAfter, includeEdits: true, now: NOW });
    if (!second.ok) throw Error(second.error.message);
    expect(messageRequests()).toHaveLength(0);
  });

  it('reads past an older edited message to the edits on the next page', async () => {
    const newId = MARK + 5_000;
    mockHttp.mockImplementation(async url => {
      if (url.includes('/conversations?')) return httpOk({ conversations: [chatChangedAt(newId)] });
      if (new URL(url).searchParams.get('syncState') === 'older') {
        return httpOk({ messages: [message(MARK - 10_000, MARK + 2_000, { edittime: MARK + 2_000 })] });
      }
      return httpOk({
        messages: [message(newId, newId), message(MARK - 5_000, MARK + 3_000, { edittime: MARK + 3_000 })],
        _metadata: { backwardLink: `${BASE}/messages?startTime=${MARK}&syncState=older` },
      });
    });

    const first = await getNewMessages({ after: cursorAtMark, includeEdits: true, limitPerChat: 2, now: NOW });
    if (!first.ok) throw Error(first.error.message);
    expect(first.value.items.map(item => [item.messageId, item.isEdit])).toEqual([
      [String(MARK - 5_000), true],
      [String(newId), undefined],
    ]);
    expect(first.value.truncated).toBe(true);

    const second = await getNewMessages({ after: first.value.nextAfter, includeEdits: true, limitPerChat: 2, now: NOW });
    if (!second.ok) throw Error(second.error.message);
    expect(second.value.items.map(item => [item.messageId, item.isEdit])).toEqual([[String(MARK - 10_000), true]]);
    expect(second.value.truncated).toBe(false);
    expect(decodeNewMessagesCursor(second.value.nextAfter)?.chats[CONVERSATION_ID]).toBe(String(newId));
  });
});

describe('getNewMessages with an edit during a paged sweep', () => {
  it('leaves an edit newer than the first page to the next sweep, so it comes once', async () => {
    const newId = MARK + 5_000;
    const oldId = MARK - 10_000;
    // The second page is read after the first one froze the sweep at newId, and
    // by then the older message was edited again.
    const lateEdit = newId + 60_000;
    let listCalls = 0;
    mockHttp.mockImplementation(async url => {
      if (url.includes('/conversations?')) {
        listCalls++;
        return httpOk({ conversations: [chatChangedAt(listCalls === 1 ? newId : lateEdit)] });
      }
      const startTime = Number(new URL(url).searchParams.get('startTime'));
      if (new URL(url).searchParams.get('syncState') === 'older') {
        return httpOk({ messages: [message(oldId, lateEdit, { edittime: lateEdit })] });
      }
      if (startTime === MARK) {
        return httpOk({
          messages: [message(newId, newId)],
          _metadata: { backwardLink: `${BASE}/messages?startTime=${MARK}&syncState=older` },
        });
      }
      // Next sweep, from the end of the first one: chatsvc returns what changed after it.
      return httpOk({ messages: startTime < lateEdit ? [message(oldId, lateEdit, { edittime: lateEdit })] : [] });
    });

    const seen: Array<[string, boolean | undefined]> = [];
    let after = cursorAtMark;
    for (let poll = 0; poll < 3; poll++) {
      const result = await getNewMessages({ after, includeEdits: true, limitPerChat: 1, now: NOW });
      if (!result.ok) throw Error(result.error.message);
      seen.push(...result.value.items.map((item): [string, boolean | undefined] => [item.messageId, item.isEdit]));
      after = result.value.nextAfter;
    }

    expect(seen).toEqual([
      [String(newId), undefined],
      [String(oldId), true],
    ]);
    expect(decodeNewMessagesCursor(after)?.chats[CONVERSATION_ID]).toBe(String(lateEdit));
  });
});

describe('orderNewMessages with edits', () => {
  it('orders an edit by its edit time, not by when the message was sent', () => {
    const base = { conversationId: CONVERSATION_ID, topic: '', chatType: 'group' as const, senderName: 'Alice', snippet: '' };
    const edit: NewMessageItem = { ...base, messageId: '1', sentAt: iso(MARK - 86_400_000), editedAt: iso(MARK + 2_000), isEdit: true };
    const fresh: NewMessageItem = { ...base, messageId: '2', sentAt: iso(MARK + 1_000) };
    expect(orderNewMessages([edit, fresh]).map(item => item.messageId)).toEqual(['2', '1']);
  });
});
