import { describe, it, expect, vi, beforeEach } from 'vitest';
import { httpRequest } from '../utils/http.js';
import { requireMessageAuthWithConfig } from '../utils/auth-guards.js';
import { ok } from '../types/result.js';
import { getMessage, getThreadMessages, messageEditedAt } from './chatsvc-messaging.js';
import type { RawChatsvcMessage } from '../types/api-responses.js';

vi.mock('../utils/http.js', () => ({ httpRequest: vi.fn() }));
vi.mock('../utils/auth-guards.js', () => ({
  requireMessageAuthWithConfig: vi.fn(),
  requireMessageAuth: vi.fn(),
  getTeamsBaseUrl: vi.fn(),
  getTenantId: vi.fn(),
}));
vi.mock('../auth/token-extractor.js', () => ({ getUserDisplayName: () => 'Ada' }));

const mockHttp = vi.mocked(httpRequest);
const SENT = Date.UTC(2026, 0, 5, 9, 30);
const EDITED = Date.UTC(2026, 0, 5, 10, 15);

function message(id: number, properties: Record<string, unknown> = {}): RawChatsvcMessage {
  return {
    id: String(id),
    version: String(EDITED + 5000),
    messagetype: 'RichText/Html',
    from: '8:orgid:00000000-0000-0000-0000-00000000000b',
    imdisplayname: 'Bob',
    originalarrivaltime: new Date(id).toISOString(),
    content: '<p>Release is on Friday</p>',
    properties,
  };
}

function respond(data: unknown) {
  mockHttp.mockResolvedValue(ok({ status: 200, headers: new Headers(), data }));
}

beforeEach(() => {
  vi.clearAllMocks();
  vi.mocked(requireMessageAuthWithConfig).mockReturnValue(ok({
    auth: { skypeToken: 's', authToken: 'a', userMri: '8:orgid:self' },
    region: 'emea', baseUrl: 'https://teams.microsoft.com',
  }));
});

describe('messageEditedAt', () => {
  it.each<{ name: string; edittime: unknown; want: string | undefined }>([
    { name: 'a number of milliseconds', edittime: EDITED, want: '2026-01-05T10:15:00.000Z' },
    { name: 'a string of digits', edittime: String(EDITED), want: '2026-01-05T10:15:00.000Z' },
    { name: 'no edit time', edittime: undefined, want: undefined },
    { name: 'zero', edittime: 0, want: undefined },
    { name: 'text', edittime: 'yesterday', want: undefined },
    { name: 'a time no date can hold', edittime: 9e15, want: undefined },
  ])('reads $name', ({ edittime, want }) => {
    expect(messageEditedAt(message(SENT, { edittime }))).toBe(want);
  });
});

describe('edited messages', () => {
  it('getMessage returns when the message was edited', async () => {
    respond(message(SENT, { edittime: EDITED }));

    const result = await getMessage('19:chat@thread.v2', String(SENT));

    expect(result.ok && result.value.editedAt).toBe('2026-01-05T10:15:00.000Z');
  });

  it('getThreadMessages sets editedAt only on the edited messages', async () => {
    respond({ messages: [message(SENT + 60000), message(SENT, { edittime: EDITED })] });

    const result = await getThreadMessages('19:chat@thread.v2', { order: 'asc' });

    expect(result.ok && result.value.messages.map(m => m.editedAt)).toEqual([
      '2026-01-05T10:15:00.000Z',
      undefined,
    ]);
  });
});
