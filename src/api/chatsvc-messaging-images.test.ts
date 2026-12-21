import { describe, it, expect, vi, beforeEach } from 'vitest';
import { httpRequest } from '../utils/http.js';
import { requireMessageAuthWithConfig } from '../utils/auth-guards.js';
import { ok } from '../types/result.js';
import { getMessage, getThreadMessages } from './chatsvc-messaging.js';

vi.mock('../utils/http.js', () => ({ httpRequest: vi.fn() }));
vi.mock('../utils/auth-guards.js', () => ({
  requireMessageAuthWithConfig: vi.fn(),
  requireMessageAuth: vi.fn(),
  getTeamsBaseUrl: vi.fn(),
  getTenantId: vi.fn(),
}));
vi.mock('../auth/token-extractor.js', () => ({ getUserDisplayName: () => 'Ada' }));

const mockHttp = vi.mocked(httpRequest);
const OBJECT = 'https://us-api.asm.skype.com/v1/objects/0-eus-d1-0123456789abcdef';

// A message with a pasted picture, as chatsvc returns it.
const RAW = {
  id: '1700000000001',
  messagetype: 'RichText/Html',
  content: `<p>The page looks like this</p><p><img alt="image" src="${OBJECT}/views/imgo" itemscope="png" itemtype="http://schema.skype.com/AMSImage" width="472" height="250"></p>`,
  from: '8:orgid:ana',
  imdisplayname: 'Ana',
  originalarrivaltime: '2026-06-30T10:00:00Z',
};
const respondWith = (data: unknown) => mockHttp.mockResolvedValue(ok({ status: 200, headers: new Headers(), data }));

beforeEach(() => {
  vi.clearAllMocks();
  vi.mocked(requireMessageAuthWithConfig).mockReturnValue(ok({
    auth: { skypeToken: 's', authToken: 'a', userMri: '8:orgid:self' },
    region: 'emea', baseUrl: 'https://teams.microsoft.com',
  }));
});

describe('reading messages with pasted pictures', () => {
  it('getThreadMessages returns the full-size picture URL', async () => {
    respondWith({ messages: [RAW] });
    expect(await getThreadMessages('19:chat@thread.v2')).toMatchObject({
      ok: true, value: { messages: [{ imageUrls: [`${OBJECT}/views/imgpsh_fullsize`] }] },
    });
  });

  it('getMessage returns the full-size picture URL', async () => {
    respondWith(RAW);
    expect(await getMessage('19:chat@thread.v2', RAW.id)).toMatchObject({
      ok: true, value: { imageUrls: [`${OBJECT}/views/imgpsh_fullsize`] },
    });
  });
});
