import { describe, it, expect, vi, beforeEach } from 'vitest';
import { httpRequest } from '../utils/http.js';
import { requireSubstrateTokenAsync } from '../utils/auth-guards.js';
import { ok } from '../types/result.js';
import { searchEmails } from './substrate-api.js';
import { emailSearchResult, emailSearchResultCalendarResponse } from '../__fixtures__/api-responses.js';

vi.mock('../utils/http.js', () => ({ httpRequest: vi.fn() }));
vi.mock('../utils/auth-guards.js', async (importOriginal) => ({
  ...(await importOriginal<typeof import('../utils/auth-guards.js')>()),
  requireSubstrateTokenAsync: vi.fn(),
}));

const mockHttp = vi.mocked(httpRequest);

function substrateResponse(resultSet: Record<string, unknown>) {
  return ok({ status: 200, headers: new Headers(), data: { EntitySets: [{ ResultSets: [resultSet] }] } });
}

beforeEach(() => {
  vi.clearAllMocks();
  vi.mocked(requireSubstrateTokenAsync).mockResolvedValue(ok('substrate-token'));
});

describe('searchEmails', () => {
  it('asks for the date-sorted list without top results', async () => {
    mockHttp.mockResolvedValue(substrateResponse({ Total: 0, MoreResultsAvailable: false, Results: [] }));

    await searchEmails('isread:false');

    const body = JSON.parse((mockHttp.mock.calls[0][1] as { body: string }).body);
    expect(body.entityRequests[0].topResultsCount).toBe(0);
  });

  it('fetches no more than maxResults, so nothing is cut off before the next page', async () => {
    mockHttp.mockResolvedValue(substrateResponse({ Total: 68, MoreResultsAvailable: true, Results: [] }));

    await searchEmails('query', { size: 50, maxResults: 25 });

    const body = JSON.parse((mockHttp.mock.calls[0][1] as { body: string }).body);
    expect(body.entityRequests[0].size).toBe(25);
  });

  type PageCase = {
    name: string;
    from: number;
    substrateTotal: number;
    moreAvailable?: boolean;
    emails: number;
    calendarResponses: number;
    total: number;
    hasMore: boolean;
    nextFrom?: number;
  };

  it.each<PageCase>([
    { name: 'more pages: keeps the estimate', from: 0, substrateTotal: 98, moreAvailable: true, emails: 25, calendarResponses: 0, total: 98, hasMore: true, nextFrom: 25 },
    { name: 'last page: exact count instead of a high estimate', from: 25, substrateTotal: 98, moreAvailable: false, emails: 16, calendarResponses: 0, total: 41, hasMore: false },
    { name: 'more pages: next page starts after filtered calendar responses', from: 25, substrateTotal: 98, moreAvailable: true, emails: 23, calendarResponses: 2, total: 98, hasMore: true, nextFrom: 50 },
    { name: 'last page: counts filtered calendar responses', from: 0, substrateTotal: 20, moreAvailable: false, emails: 10, calendarResponses: 2, total: 12, hasMore: false },
    { name: 'past the end: keeps the estimate', from: 50, substrateTotal: 98, moreAvailable: false, emails: 0, calendarResponses: 0, total: 98, hasMore: false },
    { name: 'estimate above one page but Substrate has no more', from: 0, substrateTotal: 68, moreAvailable: false, emails: 11, calendarResponses: 0, total: 11, hasMore: false },
    { name: 'no flag from Substrate: falls back to the estimate', from: 0, substrateTotal: 30, emails: 25, calendarResponses: 0, total: 30, hasMore: true, nextFrom: 25 },
  ])('$name', async ({ from, substrateTotal, moreAvailable, emails, calendarResponses, total, hasMore, nextFrom }) => {
    mockHttp.mockResolvedValue(substrateResponse({
      Total: substrateTotal,
      ...(moreAvailable !== undefined && { MoreResultsAvailable: moreAvailable }),
      Results: [
        ...Array.from({ length: emails }, () => emailSearchResult),
        ...Array.from({ length: calendarResponses }, () => emailSearchResultCalendarResponse),
      ],
    }));

    const result = await searchEmails('query', { from });

    expect(result).toMatchObject({ ok: true, value: { pagination: { from, total, hasMore, nextFrom, returned: emails } } });
  });
});
