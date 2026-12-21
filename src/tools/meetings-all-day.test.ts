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

const mockHttp = vi.mocked(httpRequest);
const standup = { objectId: 'standup', subject: 'Standup', isAllDayEvent: false, startTime: '2026-12-24T14:00:00+00:00', endTime: '2026-12-24T14:15:00+00:00' };
const holiday = { objectId: 'holiday', subject: 'Office closed', isAllDayEvent: true, startTime: '2026-12-24T00:00:00+00:00', endTime: '2026-12-26T00:00:00+00:00' };

beforeEach(() => {
  vi.clearAllMocks();
  mockHttp.mockResolvedValue(ok({ status: 200, headers: new Headers(), data: { value: [holiday, standup] } }));
});

describe('teams_get_meetings all-day events', () => {
  it.each([
    { name: 'leaves them out by default', args: {}, filter: 'isAppointment eq false and isAllDayEvent eq false and isCancelled eq false' },
    { name: 'asks for them with includeAllDay', args: { includeAllDay: true }, filter: 'isAppointment eq false and isCancelled eq false' },
  ])('$name', async ({ args, filter }) => {
    await invokeTool('teams_get_meetings', args);
    expect(new URL(mockHttp.mock.calls[0][0]).searchParams.get('$filter')).toBe(filter);
  });

  it('returns only the date for an all-day event, and the time for the others', async () => {
    const result = await invokeTool('teams_get_meetings', { includeAllDay: true });

    expect(result).toMatchObject({ success: true, data: { meetings: [
      { id: 'holiday', isAllDay: true, startTime: '2026-12-24', endTime: '2026-12-26' },
      { id: 'standup', isAllDay: false, startTime: '2026-12-24T14:00:00+00:00', endTime: '2026-12-24T14:15:00+00:00' },
    ] } });
  });
});
