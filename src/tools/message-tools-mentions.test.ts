import { expect, it, vi } from 'vitest';
import { invokeTool } from './registry.js';
import { httpRequest } from '../utils/http.js';
import { ok } from '../types/result.js';

vi.mock('../utils/http.js', () => ({ httpRequest: vi.fn() }));
vi.mock('../utils/auth-guards.js', () => ({
  requireMessageAuthWithConfig: () => ok({
    auth: { skypeToken: 'test', authToken: 'test', userMri: '8:orgid:me' },
    region: 'amer',
    baseUrl: 'https://teams.example',
  }),
  getTeamsBaseUrl: () => 'https://teams.example',
  getTenantId: () => undefined,
}));

it('returns the people mentioned in a message', async () => {
  vi.mocked(httpRequest).mockResolvedValueOnce(ok({ status: 200, headers: new Headers(), data: {
    id: '1700000000000',
    messagetype: 'RichText/Html',
    content: '<p><span itemtype="http://schema.skype.com/Mention" itemid="0">Ana</span> <span itemtype="http://schema.skype.com/Mention" itemid="1">Silva</span> can you check?</p>',
    from: '8:orgid:bruno',
    imdisplayname: 'Bruno',
    originalarrivaltime: '2026-12-01T10:00:00.000Z',
    properties: { mentions: JSON.stringify([
      { '@type': 'http://schema.skype.com/Mention', itemid: '0', mri: '8:orgid:ana', mentionType: 'person', displayName: 'Ana' },
      { '@type': 'http://schema.skype.com/Mention', itemid: '1', mri: '8:orgid:ana', mentionType: 'person', displayName: 'Silva' },
    ]) },
  } }));

  const result = await invokeTool('teams_get_message', { conversationId: '19:chat@thread.v2', messageId: '1700000000000' });

  expect(result).toMatchObject({ success: true, data: {
    content: 'Ana Silva can you check?',
    mentions: [{ mri: '8:orgid:ana', displayName: 'Ana Silva', type: 'person' }],
  } });
});
