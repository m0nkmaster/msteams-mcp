import { describe, it, expect, vi, beforeEach } from 'vitest';
import { httpRequest } from '../utils/http.js';
import { ok, err } from '../types/result.js';
import { ErrorCode, createError } from '../types/errors.js';
import { getConsumptionHorizon, getUnreadStatus } from './chatsvc-readstatus.js';

const ME = '8:orgid:me-guid';
const ANA = '8:orgid:ana-guid';
const CHAT = '19:meeting_abc@thread.v2';

vi.mock('../utils/http.js', () => ({ httpRequest: vi.fn() }));
vi.mock('../utils/auth-guards.js', () => ({
  requireMessageAuthWithConfig: () => ok({
    auth: { skypeToken: 'skype', authToken: 'auth', userMri: ME },
    region: 'amer',
    baseUrl: 'https://teams.microsoft.com',
  }),
}));

const mockHttp = vi.mocked(httpRequest);
const respond = (data: object) => ok({ status: 200, headers: new Headers(), data });
const message = (id: string, from = ANA, extra: object = {}) => ({ id, from: `https://teams.microsoft.com/v1/users/ME/contacts/${from}`, messagetype: 'Text', ...extra });

/** Answers the conversation (with my read position) and its messages, newest first. */
function answer(consumptionhorizon: string | undefined, messages: object[]) {
  mockHttp.mockImplementation(async url =>
    respond(url.includes('/messages') ? { messages } : { id: CHAT, properties: { consumptionhorizon } }) as never);
}

beforeEach(() => { mockHttp.mockReset(); });

describe('getConsumptionHorizon', () => {
  it.each<{ name: string; horizon?: string; want?: string }>([
    { name: 'a position from the Teams client', horizon: '1700000002000;1700000009000;7345678901234567890', want: '1700000002000' },
    { name: 'a position from markAsRead', horizon: '1700000002000;1700000002000;1700000002000', want: '1700000002000' },
    { name: 'an empty position', horizon: '0;0;0' },
    { name: 'a conversation that was never opened' },
  ])('reads $name', async ({ horizon, want }) => {
    answer(horizon, []);
    const result = await getConsumptionHorizon(CHAT);
    expect(result.ok && result.value.lastReadMessageId).toBe(want);
  });

  it('asks for the conversation, which has the position for every chat type', async () => {
    answer(undefined, []);
    await getConsumptionHorizon(CHAT);
    expect(mockHttp.mock.calls[0][0]).toBe(
      `https://teams.microsoft.com/api/chatsvc/amer/v1/users/ME/conversations/${encodeURIComponent(CHAT)}?view=msnp24Equivalent`);
  });
});

describe('getUnreadStatus', () => {
  const READ_UP_TO_2 = '1700000002000;1700000009000;7345678901234567890';
  const [one, two, three, four] = ['1700000001000', '1700000002000', '1700000003000', '1700000004000'];

  it.each<{ name: string; horizon?: string; messages: object[]; want: number }>([
    { name: 'nothing new', horizon: READ_UP_TO_2, messages: [message(two), message(one)], want: 0 },
    { name: 'two new messages', horizon: READ_UP_TO_2, messages: [message(four), message(three), message(two), message(one)], want: 2 },
    { name: 'my own newer message', horizon: READ_UP_TO_2, messages: [message(four, ME), message(three), message(two)], want: 1 },
    { name: 'a last read message that was deleted', horizon: READ_UP_TO_2, messages: [message(three), message(two, ANA, { properties: { deletetime: '1' } }), message(one)], want: 1 },
    { name: 'a chat that was never opened', messages: [message(two), message(one)], want: 2 },
  ])('counts $name', async ({ horizon, messages, want }) => {
    answer(horizon, messages);
    expect(await getUnreadStatus(CHAT)).toMatchObject({ ok: true, value: { unreadCount: want } });
  });

  it('still counts recent messages when the position cannot be read', async () => {
    mockHttp.mockImplementation(async url => (url.includes('/messages')
      ? respond({ messages: [message(two), message(one)] })
      : err(createError(ErrorCode.API_ERROR, 'HTTP 500'))) as never);
    const result = await getUnreadStatus(CHAT);
    expect(result).toMatchObject({ ok: true, value: { unreadCount: 2 } });
    expect(result.ok && result.value.lastReadMessageId).toBeUndefined();
  });
});
