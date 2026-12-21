import { describe, it, expect, vi, beforeEach } from 'vitest';
import { httpRequest } from '../utils/http.js';
import { ok } from '../types/result.js';
import { getUnreadConversations } from './chatsvc-readstatus.js';

vi.mock('../utils/http.js', () => ({ httpRequest: vi.fn() }));
vi.mock('../utils/auth-guards.js', () => ({
  requireMessageAuthWithConfig: () => ok({
    auth: { skypeToken: 's', authToken: 'a', userMri: '8:orgid:self' }, region: 'emea', baseUrl: 'https://teams.example',
  }),
}));

const READ_AT = 1_700_000_000_000;
const NEWER = String(READ_AT + 60_000);
const horizon = `${READ_AT};${READ_AT};${READ_AT}`;
const conversation = (id: string, from: string, consumptionhorizon?: string) =>
  ({ id, properties: { consumptionhorizon }, threadProperties: {}, lastMessage: { id: NEWER, from } });

beforeEach(() => {
  vi.clearAllMocks();
});

describe('getUnreadConversations', () => {
  it.each([
    { name: 'a chat with a newer message', conv: conversation('19:chat@thread.v2', '8:orgid:ana', horizon), want: ['19:chat@thread.v2'] },
    { name: 'the activity feed', conv: conversation('48:notifications', '8:orgid:ana', horizon), want: [] },
    { name: 'the activity feed, never opened', conv: conversation('48:notifications', '8:orgid:ana'), want: [] },
    { name: 'the mentions stream', conv: conversation('48:mentions', '8:orgid:ana'), want: [] },
    { name: 'my notes', conv: conversation('48:notes', '8:orgid:self', horizon), want: [] },
  ])('lists as unread chats: $name -> $want', async ({ conv, want }) => {
    vi.mocked(httpRequest).mockResolvedValue(ok({ status: 200, headers: new Headers(), data: { conversations: [conv] } }));
    const result = await getUnreadConversations();
    expect(result.ok && result.value.unreadChats.map(c => c.conversationId)).toEqual(want);
  });
});
