/**
 * Sender MRI and isFromMe when chatsvc sends `from` as a contacts URL
 * instead of a bare MRI.
 */

import { describe, it, expect, vi, beforeEach } from 'vitest';
import { httpRequest } from '../utils/http.js';
import { requireMessageAuthWithConfig } from '../utils/auth-guards.js';
import { ok } from '../types/result.js';
import { getMessage, getThreadMessages, extractParticipantNames } from './chatsvc-messaging.js';

vi.mock('../utils/http.js', () => ({ httpRequest: vi.fn() }));
vi.mock('../utils/auth-guards.js', () => ({
  requireMessageAuthWithConfig: vi.fn(),
  requireMessageAuth: vi.fn(),
  getTeamsBaseUrl: vi.fn(),
  getTenantId: vi.fn(),
}));

const mockHttp = vi.mocked(httpRequest);

const SELF = '8:orgid:self';
const OTHER = '8:orgid:ana';
const contactUrl = (mri: string) => `https://teams.microsoft.com/api/chatsvc/emea/v1/users/ME/contacts/${mri}`;

function rawMessage(id: string, from: string, imdisplayname: string) {
  return {
    id,
    messagetype: 'RichText/Html',
    content: '<p>hello</p>',
    from,
    imdisplayname,
    originalarrivaltime: '2026-06-30T10:00:00Z',
  };
}

function respondWith(data: unknown) {
  mockHttp.mockResolvedValue(ok({ status: 200, headers: new Headers(), data }));
}

beforeEach(() => {
  vi.clearAllMocks();
  vi.mocked(requireMessageAuthWithConfig).mockReturnValue(ok({
    auth: { skypeToken: 's', authToken: 'a', userMri: SELF },
    region: 'emea', baseUrl: 'https://teams.microsoft.com',
  }));
});

const SENDERS = [
  { name: 'own message, contacts URL', from: contactUrl(SELF), mri: SELF, isFromMe: true },
  { name: 'own message, bare MRI', from: SELF, mri: SELF, isFromMe: true },
  { name: 'other sender, contacts URL', from: contactUrl(OTHER), mri: OTHER, isFromMe: false },
  { name: 'other sender, bare MRI', from: OTHER, mri: OTHER, isFromMe: false },
];

describe('getMessage sender', () => {
  it.each(SENDERS)('$name', async ({ from, mri, isFromMe }) => {
    respondWith(rawMessage('1700000000001', from, 'Someone'));

    const result = await getMessage('19:chat@thread.v2', '1700000000001');

    expect(result.ok).toBe(true);
    if (!result.ok) return;
    expect(result.value.sender.mri).toBe(mri);
    expect(result.value.isFromMe).toBe(isFromMe);
  });
});

describe('getThreadMessages sender', () => {
  it.each(SENDERS)('$name', async ({ from, mri, isFromMe }) => {
    respondWith({ messages: [rawMessage('1700000000001', from, 'Someone')] });

    const result = await getThreadMessages('19:chat@thread.v2');

    expect(result.ok).toBe(true);
    if (!result.ok) return;
    expect(result.value.messages).toHaveLength(1);
    expect(result.value.messages[0].sender.mri).toBe(mri);
    expect(result.value.messages[0].isFromMe).toBe(isFromMe);
  });
});

describe('extractParticipantNames', () => {
  it('leaves out the signed-in user when from is a contacts URL', async () => {
    respondWith({
      messages: [
        rawMessage('1700000000002', contactUrl(SELF), 'Me'),
        rawMessage('1700000000001', contactUrl(OTHER), 'Ana'),
      ],
    });

    const result = await extractParticipantNames('19:chat@thread.v2');

    expect(result).toEqual(ok('Ana'));
  });
});
