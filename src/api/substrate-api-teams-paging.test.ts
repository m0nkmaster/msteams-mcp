import { describe, it, expect, vi, beforeEach } from 'vitest';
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

const mockHttp = vi.mocked(httpRequest);
const page = (items: number, total: number, more?: boolean) => ok({
  status: 200,
  headers: new Headers(),
  data: { EntitySets: [{ ResultSets: [{
    Total: total,
    MoreResultsAvailable: more,
    Results: Array.from({ length: items }, (_, i) => ({ Id: `id-${i}`, HitHighlightedSummary: `Message number ${i}`, Source: {} })),
  }] }] },
});

beforeEach(() => { mockHttp.mockReset(); });

describe('searchMessages pagination', () => {
  it('asks for the date-sorted list without top results', async () => {
    mockHttp.mockResolvedValue(page(0, 0, false));
    await searchMessages('budget');
    const body = JSON.parse((mockHttp.mock.calls[0][1] as { body: string }).body);
    expect(body.entityRequests[0].topResultsCount).toBe(0);
  });

  it.each<{ name: string; from: number; items: number; substrateTotal: number; more?: boolean; maxResults?: number; want: object }>([
    { name: 'a page in the middle', from: 0, items: 25, substrateTotal: 126, more: true, want: { returned: 25, total: 126, hasMore: true, nextFrom: 25 } },
    { name: 'the last page, with an estimate that is too high', from: 100, items: 14, substrateTotal: 126, more: false, want: { returned: 14, total: 114, hasMore: false, nextFrom: undefined } },
    { name: 'a last page cut by maxResults', from: 100, items: 14, substrateTotal: 126, more: false, maxResults: 10, want: { returned: 10, total: 126, hasMore: true, nextFrom: 110 } },
    { name: 'no MoreResultsAvailable: uses the total', from: 0, items: 25, substrateTotal: 126, want: { returned: 25, total: 126, hasMore: true, nextFrom: 25 } },
    { name: 'no results at all', from: 0, items: 0, substrateTotal: 0, more: false, want: { returned: 0, total: 0, hasMore: false, nextFrom: undefined } },
  ])('reports $name', async ({ from, items, substrateTotal, more, maxResults, want }) => {
    mockHttp.mockResolvedValue(page(items, substrateTotal, more));
    const result = await searchMessages('budget', { from, maxResults });
    expect(result).toMatchObject({ ok: true, value: { pagination: want } });
    expect(mockHttp).toHaveBeenCalledTimes(1);
  });

  it('asks again once when a later page comes back empty', async () => {
    mockHttp.mockResolvedValueOnce(page(0, 110, false)).mockResolvedValueOnce(page(25, 270, true));
    const result = await searchMessages('budget', { from: 125 });
    expect(result).toMatchObject({ ok: true, value: { pagination: { returned: 25, hasMore: true, nextFrom: 150 } } });
  });

  it('stops after the second empty answer', async () => {
    mockHttp.mockResolvedValue(page(0, 110, false));
    const result = await searchMessages('budget', { from: 125 });
    expect(result).toMatchObject({ ok: true, value: { results: [], pagination: { hasMore: false } } });
    expect(mockHttp).toHaveBeenCalledTimes(2);
  });
});
