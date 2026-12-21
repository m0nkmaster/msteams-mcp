import { describe, it, expect, vi } from 'vitest';
import { httpRequest } from '../utils/http.js';
import { ok } from '../types/result.js';
import { searchMessages } from './substrate-api.js';

vi.mock('../utils/http.js', () => ({ httpRequest: vi.fn() }));
vi.mock('../utils/auth-guards.js', async (importOriginal) => ({
  ...(await importOriginal<typeof import('../utils/auth-guards.js')>()),
  requireSubstrateTokenAsync: async () => ok('substrate-token'),
  getTenantId: () => undefined,
  getTeamsBaseUrl: () => undefined,
}));

describe('searchMessages', () => {
  it('sends the thread type property for is:Channels and shows the query as typed', async () => {
    vi.mocked(httpRequest).mockResolvedValue(ok({ status: 200, headers: new Headers(), data: { EntitySets: [] } }));

    await searchMessages('is:Channels budget');

    const body = JSON.parse((vi.mocked(httpRequest).mock.calls[0][1] as { body: string }).body);
    expect(body.entityRequests[0].query).toEqual({
      queryString: '(Extension_SkypeSpaces_ConversationPost_Extension_ThreadType_String:(topic OR space)) budget AND NOT (isClientSoftDeleted:TRUE)',
      displayQueryString: 'is:Channels budget',
    });
  });
});
