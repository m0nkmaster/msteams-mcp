import { beforeEach, describe, expect, it, vi } from 'vitest';
import { invokeTool } from './registry.js';
import { httpRequest } from '../utils/http.js';
import { ok } from '../types/result.js';

vi.mock('../utils/http.js', () => ({ httpRequest: vi.fn() }));
vi.mock('../utils/auth-guards.js', () => ({
  requireMessageAuthWithConfig: () => ok({
    auth: { skypeToken: 's', authToken: 'a', userMri: '8:orgid:self' }, region: 'emea', baseUrl: 'https://teams.example',
  }),
  getTenantId: () => undefined,
  getTeamsBaseUrl: () => undefined,
}));

const text = (id: string) => ({ id, messagetype: 'Text', content: 'Hello', from: '8:orgid:ana', originalarrivaltime: new Date(Number(id)).toISOString() });
const MESSAGES = [text('1700000003000'), text('1700000002000'), text('1700000001000')];

/** Answers the messages page and the conversation, which has my read position. */
function teamsReturns(consumptionhorizon?: string) {
  vi.mocked(httpRequest).mockImplementation((async (url: string) => ok({
    status: 200,
    headers: new Headers(),
    data: url.includes('/messages') ? { messages: MESSAGES } : { properties: { consumptionhorizon } },
  })) as unknown as typeof httpRequest);
}

beforeEach(() => { vi.mocked(httpRequest).mockReset(); });

describe('teams_get_thread unread count', () => {
  it.each<{ name: string; horizon?: string; want: object }>([
    { name: 'everything was read', horizon: '1700000003000;1700000009000;7345678901234567890', want: { unreadCount: 0, lastReadMessageId: '1700000003000' } },
    { name: 'one message is new', horizon: '1700000002000;1700000009000;7345678901234567890', want: { unreadCount: 1, lastReadMessageId: '1700000002000' } },
    { name: 'the last read message is older than the page', horizon: '1600000000000;1600000000000;1600000000000', want: { unreadCount: 3, lastReadMessageId: '1600000000000' } },
    { name: 'the chat was never opened', want: { unreadCount: 3, lastReadMessageId: undefined } },
  ])('is right when $name', async ({ horizon, want }) => {
    teamsReturns(horizon);
    const result = await invokeTool('teams_get_thread', { conversationId: '19:chat@thread.v2' });
    expect(result).toMatchObject({ success: true, data: { messageCount: 3, ...want } });
  });
});
