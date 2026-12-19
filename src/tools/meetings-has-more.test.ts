import { describe, it, expect, vi, beforeEach } from 'vitest';
import { httpRequest } from '../utils/http.js';
import { ok } from '../types/result.js';
import { invokeTool } from './registry.js';

vi.mock('../utils/http.js', async (original) => ({
  ...(await original<typeof import('../utils/http.js')>()),
  httpRequest: vi.fn(),
}));
vi.mock('../utils/auth-guards.js', async (original) => ({
  ...(await original<typeof import('../utils/auth-guards.js')>()),
  requireSkypeSpacesAuth: () => ({ ok: true, value: { skypeToken: 'skype-token', spacesToken: 'spaces-token' } }),
  getRegionConfig: () => ({ region: 'amer', regionPartition: 'amer', hasPartition: false, teamsBaseUrl: 'https://teams.microsoft.com' }),
}));

/** A calendar with this many meetings. Like the real API, `count` is only the size of the page. */
function calendarWith(total: number): void {
  vi.mocked(httpRequest).mockImplementation(async (url) => {
    const top = Number(new URL(url).searchParams.get('$top'));
    const value = Array.from({ length: Math.min(total, top) }, (_, i) => ({
      objectId: `meeting-${i + 1}`, subject: `Meeting ${i + 1}`,
      startTime: '2026-12-21T14:00:00+00:00', endTime: '2026-12-21T15:00:00+00:00',
    }));
    return ok({ status: 200, headers: new Headers(), data: { count: value.length, value } }) as never;
  });
}

beforeEach(() => vi.clearAllMocks());

describe('teams_get_meetings hasMore', () => {
  it.each([
    { name: 'more meetings than the limit', total: 3, args: { limit: 2 }, count: 2, hasMore: true },
    { name: 'exactly the limit', total: 2, args: { limit: 2 }, count: 2, hasMore: false },
    { name: 'fewer than the limit', total: 1, args: { limit: 2 }, count: 1, hasMore: false },
    { name: 'no meetings', total: 0, args: { limit: 2 }, count: 0, hasMore: false },
    { name: 'more than the default limit', total: 58, args: {}, count: 50, hasMore: true },
    { name: 'more than the maximum limit', total: 368, args: { limit: 200 }, count: 200, hasMore: true },
  ])('$name: returns $count, hasMore $hasMore', async ({ total, args, count, hasMore }) => {
    calendarWith(total);

    const result = await invokeTool('teams_get_meetings', args);

    expect(result).toMatchObject({ success: true, data: { count, hasMore } });
    const meetings = result.success ? (result.data.meetings as { id: string }[]) : [];
    expect(meetings.map(m => m.id)).toEqual(Array.from({ length: count }, (_, i) => `meeting-${i + 1}`));
  });
});
