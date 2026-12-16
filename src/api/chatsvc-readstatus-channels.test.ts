import { describe, it, expect, vi, beforeEach } from 'vitest';
import { httpRequest } from '../utils/http.js';
import { requireMessageAuthWithConfig } from '../utils/auth-guards.js';
import { ok } from '../types/result.js';
import { getUnreadConversations } from './chatsvc-readstatus.js';

vi.mock('../utils/http.js', () => ({ httpRequest: vi.fn() }));
vi.mock('../utils/auth-guards.js', () => ({ requireMessageAuthWithConfig: vi.fn() }));

const SELF = '8:orgid:self';
const OLD_CHANNEL = { threadType: 'topic', productThreadType: 'TeamsStandardChannel', topic: 'Design' };

function conversation(id: string, threadProperties: Record<string, unknown>, horizon?: string) {
  return {
    id,
    threadProperties,
    properties: horizon ? { consumptionhorizon: horizon } : {},
    lastMessage: { id: '1700000005000', from: '8:orgid:bob', imdisplayname: 'Bob' },
  };
}

beforeEach(() => {
  vi.clearAllMocks();
  vi.mocked(requireMessageAuthWithConfig).mockReturnValue(ok({
    auth: { skypeToken: 's', authToken: 'a', userMri: SELF },
    region: 'emea',
    baseUrl: 'https://teams.microsoft.com',
  }));
});

describe('getUnreadConversations with old @thread.skype channels', () => {
  it('lists an unread channel under channels, not chats', async () => {
    vi.mocked(httpRequest).mockResolvedValue(ok({ status: 200, headers: new Headers(), data: { conversations: [
      conversation('19:design@thread.skype', OLD_CHANNEL, '1700000000000;1700000000000;0'),
    ] } }));

    const result = await getUnreadConversations();

    expect(result.ok && result.value.unreadChannels.map(c => [c.conversationId, c.isChannel])).toEqual([['19:design@thread.skype', true]]);
    expect(result.ok && result.value.unreadChats).toEqual([]);
  });

  it('does not list a channel that was never opened as an unread chat', async () => {
    vi.mocked(httpRequest).mockResolvedValue(ok({ status: 200, headers: new Headers(), data: { conversations: [
      conversation('19:design@thread.skype', OLD_CHANNEL),
    ] } }));

    const result = await getUnreadConversations();

    expect(result.ok && result.value.unreadChats).toEqual([]);
  });
});
