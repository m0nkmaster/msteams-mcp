import { describe, it, expect, vi, beforeEach } from 'vitest';
import { httpRequest } from '../utils/http.js';
import { requireMessageAuthWithConfig } from '../utils/auth-guards.js';
import { ok } from '../types/result.js';
import { getMessage, getThreadMessages } from './chatsvc-messaging.js';
import { resolveNames } from './profile-api.js';

vi.mock('../utils/http.js', () => ({ httpRequest: vi.fn() }));
vi.mock('../utils/auth-guards.js', () => ({
  requireMessageAuthWithConfig: vi.fn(),
  requireMessageAuth: vi.fn(),
  getTeamsBaseUrl: vi.fn(),
  getTenantId: vi.fn(),
}));
vi.mock('../auth/token-extractor.js', () => ({ getUserDisplayName: () => 'Ada' }));
vi.mock('./profile-api.js', () => ({ resolveNames: vi.fn() }));

const mockHttp = vi.mocked(httpRequest);
const ADA = '8:orgid:00000000-0000-0000-0000-00000000000a';
const BOB = '8:orgid:00000000-0000-0000-0000-00000000000b';

function quoteReply(id: string, quotedId: string, author: { mri: string; name: string }, reply: string) {
  return {
    id,
    messagetype: 'RichText/Html',
    from: `https://emea.ng.msg.teams.microsoft.com/v1/users/ME/contacts/${BOB}`,
    imdisplayname: 'Bob',
    originalarrivaltime: new Date(Number(id)).toISOString(),
    content: `<blockquote itemscope itemtype="http://schema.skype.com/Reply" itemid="${quotedId}">`
      + `<strong itemprop="mri" itemid="${author.mri}">${author.name}</strong>`
      + `<span itemprop="time" itemid="${quotedId}"></span>`
      + `<p itemprop="preview">Can you review the PR?</p></blockquote><p>${reply}</p>`,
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
  vi.mocked(resolveNames).mockResolvedValue(new Map([[ADA, 'Ada Lovelace']]));
});

describe('quote-replies in getMessage', () => {
  it('returns the reply as content and the quote apart, with the placeholder author resolved', async () => {
    respond(quoteReply('1767606000000', '1767605400000', { mri: ADA, name: 'Display Name' }, 'Done, merged it'));

    const result = await getMessage('19:chat@thread.v2', '1767606000000');

    expect(result.ok && result.value.content).toBe('Done, merged it');
    expect(result.ok && result.value.quotedMessage).toEqual({
      messageId: '1767605400000',
      sender: { mri: ADA, displayName: 'Ada Lovelace' },
      timestamp: '2026-01-05T09:30:00.000Z',
      preview: 'Can you review the PR?',
    });
    expect(resolveNames).toHaveBeenCalledWith([ADA]);
  });

  it('does not look up an author the quote already names', async () => {
    respond(quoteReply('1767606000000', '1767605400000', { mri: ADA, name: 'Ada L.' }, 'Done'));

    const result = await getMessage('19:chat@thread.v2', '1767606000000');

    expect(result.ok && result.value.quotedMessage?.sender).toEqual({ mri: ADA, displayName: 'Ada L.' });
    expect(resolveNames).not.toHaveBeenCalled();
  });
});

describe('quote-replies in getThreadMessages', () => {
  it('splits every quote and resolves the unnamed authors in one batch', async () => {
    respond({
      messages: [
        quoteReply('1767606000000', '1767605400000', { mri: ADA, name: 'Display Name' }, 'First'),
        quoteReply('1767606060000', '1767605460000', { mri: BOB, name: 'Bob' }, 'Second'),
        quoteReply('1767606120000', '1767605520000', { mri: ADA, name: 'Display Name' }, 'Third'),
      ],
    });

    const result = await getThreadMessages('19:chat@thread.v2', { order: 'asc' });

    const messages = result.ok ? result.value.messages : [];
    expect(messages.map(m => [m.content, m.quotedMessage?.messageId, m.quotedMessage?.sender?.displayName])).toEqual([
      ['First', '1767605400000', 'Ada Lovelace'],
      ['Second', '1767605460000', 'Bob'],
      ['Third', '1767605520000', 'Ada Lovelace'],
    ]);
    expect(resolveNames).toHaveBeenCalledTimes(1);
    expect(resolveNames).toHaveBeenCalledWith([ADA]);
  });

  it('leaves messages without a quote as they were', async () => {
    respond({ messages: [{ id: '1767606000000', messagetype: 'Text', from: BOB, content: 'plain' }] });

    const result = await getThreadMessages('19:chat@thread.v2');

    expect(result.ok && result.value.messages[0]).toMatchObject({ content: 'plain' });
    expect(result.ok && result.value.messages[0].quotedMessage).toBeUndefined();
    expect(resolveNames).not.toHaveBeenCalled();
  });
});
