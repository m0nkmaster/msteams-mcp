import { it, expect, vi } from 'vitest';
import { httpRequest } from '../utils/http.js';
import { ok } from '../types/result.js';
import { getTranscriptContent } from './transcript-api.js';

vi.mock('../utils/http.js', () => ({ httpRequest: vi.fn() }));
vi.mock('../utils/auth-guards.js', () => {
  const auth = { skypeToken: 's', authToken: 'a', userMri: '8:orgid:self' };
  return {
    requireSubstrateTokenAsync: async () => ok('substrate'),
    requireMessageAuth: () => ok(auth),
    requireMessageAuthWithConfig: () => ok({ auth, region: 'emea', baseUrl: 'https://teams.microsoft.com' }),
    getTeamsBaseUrl: vi.fn(),
    getTenantId: vi.fn(),
  };
});

const PATH = '/v1/objects/0-eus-d1-01/views/transcript';
const TRANSCRIPT = `https://us-prod.asyncgw.teams.microsoft.com${PATH}`;
const item = (url: string) => `<item type="amsTranscript" uri="${url}" />`;
const OTHER = item(`https://other.example${PATH}`);
const respond = (data: unknown) =>
  vi.mocked(httpRequest).mockResolvedValueOnce(ok({ status: 200, headers: new Headers(), data }));

it('fetches the transcript only from the Teams media service, skipping other links', async () => {
  respond({ value: [] });
  respond({ messages: [
    { id: '1700000000002', messagetype: 'RichText/Html', content: OTHER },
    { id: '1700000000001', messagetype: 'RichText/Media_CallRecording', content: OTHER + item(TRANSCRIPT) },
  ] });
  respond('WEBVTT\n\n00:00:01.000 --> 00:00:02.000\n<v Ana>Hi</v>');

  expect(await getTranscriptContent('19:meeting_x@thread.v2')).toMatchObject({ ok: true, value: { speakers: ['Ana'] } });
  expect(httpRequest).toHaveBeenLastCalledWith(TRANSCRIPT, expect.objectContaining({ redirect: 'error' }));
});
