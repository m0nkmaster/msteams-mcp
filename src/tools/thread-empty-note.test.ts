import { beforeEach, describe, expect, it, vi } from 'vitest';
import { invokeTool } from './registry.js';
import { httpRequest } from '../utils/http.js';
import { ok, err, type Result } from '../types/result.js';
import { createError, ErrorCode } from '../types/errors.js';

vi.mock('../utils/http.js', () => ({ httpRequest: vi.fn() }));
vi.mock('../utils/auth-guards.js', () => ({
  requireMessageAuthWithConfig: () => ok({
    auth: { skypeToken: 's', authToken: 'a', userMri: '8:orgid:self' }, region: 'emea', baseUrl: 'https://teams.example',
  }),
  getTenantId: () => undefined,
  getTeamsBaseUrl: () => undefined,
}));

const CHAT = '19:chat@thread.v2';
const JOINED = '2026-03-02T09:00:00.000Z';
const ADDED = { id: '1', messagetype: 'ThreadActivity/AddMember', content: '<addmember></addmember>', originalarrivaltime: JOINED };
const TEXT = { id: '2', messagetype: 'Text', content: 'Hello', from: '8:orgid:ana', originalarrivaltime: JOINED };
const OLDER = { backwardLink: 'https://teams.example/messages?startTime=1&syncState=abc' };

const response = (data: unknown) => ok({ status: 200, headers: new Headers(), data });
const me = (shareHistoryTime?: unknown) => response({ members: [{ id: '8:orgid:ana', shareHistoryTime: 5 }, { id: '8:orgid:self', shareHistoryTime }] });

/** Answers each endpoint the tool reads: the messages page, the read horizon and the roster. */
function teamsReturns(page: unknown, roster: Result<unknown>) {
  vi.mocked(httpRequest).mockImplementation((async (url: string) => {
    if (url.includes('/messages')) return response(page);
    if (url.includes('/consumptionhorizons')) return response({ consumptionhorizons: [] });
    return roster;
  }) as unknown as typeof httpRequest);
}
const noteFor = async (input: object = {}) => {
  const result = await invokeTool('teams_get_thread', { conversationId: CHAT, ...input });
  return result.success ? result.data.note : result.error;
};

beforeEach(() => { vi.mocked(httpRequest).mockReset(); });

describe('teams_get_thread with no messages', () => {
  it.each<{ name: string; page: unknown; roster?: Result<unknown>; input?: object; want: string }>([
    {
      name: 'the earlier history was not shared', page: { messages: [ADDED] }, roster: me(Date.parse(JOINED)),
      want: `This page has only 1 item(s) that are not shown, like added members or deleted messages. There are no messages since ${JOINED}. Older messages may exist, but they were not shared with you when you were added.`,
    },
    {
      name: 'the limit comes as a string', page: { messages: [] }, roster: me(String(Date.parse(JOINED))),
      want: `There are no messages since ${JOINED}. Older messages may exist, but they were not shared with you when you were added.`,
    },
    { name: 'the whole history is shared', page: { messages: [] }, roster: me(0), want: 'There are no messages to show in this conversation.' },
    { name: 'the roster does not say', page: { messages: [] }, roster: me(), want: 'There are no messages to show in this conversation.' },
    {
      name: 'the roster cannot be read', page: { messages: [] }, roster: err(createError(ErrorCode.API_ERROR, 'HTTP 500')),
      want: 'There are no messages to show in this conversation.',
    },
    {
      name: 'older pages exist', page: { messages: [ADDED, ADDED], _metadata: OLDER },
      want: 'This page has only 2 item(s) that are not shown, like added members or deleted messages. Pass olderCursor as cursor to read older messages.',
    },
    { name: 'since leaves nothing', page: { messages: [] }, input: { since: JOINED }, want: 'No messages match since or threadRootId.' },
  ])('says why: $name', async ({ page, roster = me(), input, want }) => {
    teamsReturns(page, roster);
    expect(await noteFor(input)).toBe(want);
  });

  it('adds no note and reads no roster when there are messages', async () => {
    teamsReturns({ messages: [TEXT, ADDED] }, me(Date.parse(JOINED)));
    expect(await noteFor()).toBeUndefined();
    expect(vi.mocked(httpRequest).mock.calls.some(([url]) => /\/threads\/[^/]+\?/.test(String(url)))).toBe(false);
  });
});
