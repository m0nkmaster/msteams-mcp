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
const FORM_URL = 'https://forms.cloud.microsoft/Pages/ResponsePage.aspx?id=abc&origin=Invitation';

// A Microsoft Forms invitation as chatsvc returns it: the content is only a placeholder.
const RAW = {
  id: '1700000000001',
  messagetype: 'RichText/Html',
  content: '<div style="display:none">You are invited to complete Team survey.</div><span itemid="c1" itemscope="" itemtype="http://schema.skype.com/InputExtension"><span itemprop="cardId"></span></span>',
  from: '8:orgid:ana',
  imdisplayname: 'Ana',
  originalarrivaltime: '2026-06-30T10:00:00Z',
  properties: {
    s2spartnername: 'teamsgraph',
    cards: JSON.stringify([{
      cardClientId: 'c1',
      name: 'Team survey',
      contentType: 'application/vnd.microsoft.card.adaptive',
      content: {
        type: 'AdaptiveCard',
        body: [
          { type: 'TextBlock', text: 'Team survey' },
          { type: 'TextBlock', text: 'Tell us how the sprint went.' },
          { type: 'ActionSet', actions: [{ type: 'Action.OpenUrl', title: 'Start now', url: FORM_URL }] },
        ],
      },
    }]),
  },
};
const EXPECTED_CARDS = [{ title: 'Team survey', text: 'Tell us how the sprint went.', links: [{ title: 'Start now', url: FORM_URL }] }];

beforeEach(() => {
  vi.clearAllMocks();
  vi.mocked(requireMessageAuthWithConfig).mockReturnValue(ok({
    auth: { skypeToken: 's', authToken: 'a', userMri: '8:orgid:self' },
    region: 'emea', baseUrl: 'https://teams.microsoft.com',
  }));
});

describe('reading messages with cards', () => {
  it('getThreadMessages returns the card title, text and link', async () => {
    mockHttp.mockResolvedValue(ok({ status: 200, headers: new Headers(), data: { messages: [RAW] } }));
    const result = await getThreadMessages('19:channel@thread.skype');
    expect(result.ok).toBe(true);
    if (!result.ok) return;
    expect(result.value.messages[0].cards).toEqual(EXPECTED_CARDS);
  });

  it('getMessage returns the card title, text and link', async () => {
    mockHttp.mockResolvedValue(ok({ status: 200, headers: new Headers(), data: RAW }));
    const result = await getMessage('19:channel@thread.skype', '1700000000001');
    expect(result.ok).toBe(true);
    if (!result.ok) return;
    expect(result.value.cards).toEqual(EXPECTED_CARDS);
  });

  it('leaves cards out when the message has none', async () => {
    mockHttp.mockResolvedValue(ok({ status: 200, headers: new Headers(), data: { ...RAW, properties: { cards: '[]' } } }));
    const result = await getMessage('19:channel@thread.skype', '1700000000001');
    expect(result.ok && result.value.cards).toBeUndefined();
  });
});
