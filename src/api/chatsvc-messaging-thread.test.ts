/**
 * getThreadMessages with system messages: readable text, named from the same
 * fetchShortProfile batch as the reactors.
 */

import { describe, it, expect, vi, beforeEach } from 'vitest';
import { httpRequest } from '../utils/http.js';
import { requireMessageAuthWithConfig } from '../utils/auth-guards.js';
import { resolveNames } from './profile-api.js';
import { ok } from '../types/result.js';
import { getThreadMessages } from './chatsvc-messaging.js';

vi.mock('../utils/http.js', () => ({ httpRequest: vi.fn() }));
vi.mock('../utils/auth-guards.js', () => ({
  requireMessageAuthWithConfig: vi.fn(),
  requireMessageAuth: vi.fn(),
  getTeamsBaseUrl: vi.fn(),
  getTenantId: vi.fn(),
}));
vi.mock('./profile-api.js', () => ({ resolveNames: vi.fn() }));

const mockHttp = vi.mocked(httpRequest);
const mockResolveNames = vi.mocked(resolveNames);

const MESSAGES = [
  {
    id: '1700000000003',
    messagetype: 'RichText/Html',
    content: '<p>welcome</p>',
    from: '8:orgid:ana',
    imdisplayname: 'Ana',
    originalarrivaltime: '2026-06-30T10:03:00Z',
    properties: { emotions: [{ key: 'like', users: [{ mri: '8:orgid:carla', time: 1700000000004 }] }] },
  },
  {
    id: '1700000000002',
    messagetype: 'ThreadActivity/DeleteMember',
    content: '<deletemember><eventtime>1700000000002</eventtime><initiator>8:orgid:ana</initiator><target>8:orgid:bruno</target></deletemember>',
    from: 'https://teams.microsoft.com/api/chatsvc/emea/v1/users/ME/contacts/8:orgid:ana',
    originalarrivaltime: '2026-06-30T10:02:00Z',
  },
  {
    id: '1700000000001',
    messagetype: 'Event/Call',
    content: '<ended/><partlist alt="" count="1"><part identity="8:orgid:ana"><name>8:orgid:ana</name><displayName>Ana</displayName><duration>90</duration></part></partlist><callEventType>callEnded</callEventType>',
    from: 'https://teams.microsoft.com/api/chatsvc/emea/v1/users/ME/contacts/8:orgid:ana',
    originalarrivaltime: '2026-06-30T10:01:00Z',
  },
];

beforeEach(() => {
  vi.clearAllMocks();
  vi.mocked(requireMessageAuthWithConfig).mockReturnValue(ok({
    auth: { skypeToken: 's', authToken: 'a', userMri: '8:orgid:self' },
    region: 'emea', baseUrl: 'https://teams.microsoft.com',
  }));
  mockHttp.mockResolvedValue(ok({ status: 200, headers: new Headers(), data: { messages: MESSAGES } }));
  mockResolveNames.mockResolvedValue(new Map([
    ['8:orgid:ana', 'Ana'],
    ['8:orgid:bruno', 'Bruno'],
    ['8:orgid:carla', 'Carla'],
  ]));
});

describe('getThreadMessages with system messages', () => {
  it('describes system messages and names people in one batch with the reactors', async () => {
    const result = await getThreadMessages('19:x@thread.v2', { order: 'asc' });

    expect(result.ok).toBe(true);
    if (!result.ok) return;
    expect(result.value.messages.map(m => [m.contentType, m.content])).toEqual([
      ['Event/Call', 'Call ended after 1m 30s. Participants: Ana'],
      ['ThreadActivity/DeleteMember', 'Ana removed Bruno'],
      ['RichText/Html', 'welcome'],
    ]);
    expect(result.value.messages[2].reactions?.[0].user.displayName).toBe('Carla');
    expect(mockResolveNames).toHaveBeenCalledTimes(1);
    expect(mockResolveNames.mock.calls[0][0].sort()).toEqual(['8:orgid:ana', '8:orgid:bruno', '8:orgid:carla']);
  });

  it('still describes system messages when no names resolve', async () => {
    mockResolveNames.mockResolvedValue(new Map());

    const result = await getThreadMessages('19:x@thread.v2', { order: 'asc' });

    expect(result.ok).toBe(true);
    if (!result.ok) return;
    expect(result.value.messages[1].content).toBe('Removed 1 member');
  });
});
