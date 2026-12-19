import { describe, it, expect, vi, beforeEach, afterEach } from 'vitest';
import { httpRequest } from '../utils/http.js';
import { requireGraphTokenAsync } from '../utils/auth-guards.js';
import { ok, err } from '../types/result.js';
import { ErrorCode, createError } from '../types/errors.js';
import { getAvailability, parseAvailabilityView, type BusyBlock } from './graph-availability-api.js';

vi.mock('../utils/http.js', () => ({ httpRequest: vi.fn() }));
vi.mock('../utils/auth-guards.js', () => ({ requireGraphTokenAsync: vi.fn() }));
vi.mock('../auth/token-extractor.js', () => ({ invalidateAccessToken: vi.fn() }));

const mockHttp = vi.mocked(httpRequest);
const respond = (value: object[]) => ok({ status: 200, headers: new Headers(), data: { value } });
const RANGE = { startDate: '2026-12-21T14:00:00Z', endDate: '2026-12-21T15:00:00Z' };
const ana = {
  scheduleId: 'ana@contoso.com',
  availabilityView: '002222001111',
  scheduleItems: [],
  workingHours: {
    daysOfWeek: ['monday', 'friday'], startTime: '08:00:00.0000000', endTime: '17:00:00.0000000',
    timeZone: { name: 'Eastern Standard Time' },
  },
};

/** Answers getSchedule and getMailTips, which are requested at the same time. */
function answer(schedules: Awaited<ReturnType<typeof httpRequest>>, mailTips: Awaited<ReturnType<typeof httpRequest>> = respond([])) {
  mockHttp.mockImplementation(async url => (url.endsWith('getSchedule') ? schedules : mailTips) as never);
}

beforeEach(() => {
  vi.clearAllMocks();
  vi.mocked(requireGraphTokenAsync).mockResolvedValue(ok('graph-token'));
});
afterEach(() => { vi.useRealTimers(); });

describe('parseAvailabilityView', () => {
  it.each<{ name: string; view: string; want: [BusyBlock['status'], string, string][] }>([
    { name: 'a free day', view: '0000', want: [] },
    { name: 'an empty view', view: '', want: [] },
    { name: 'one meeting', view: '0022200', want: [['Busy', '14:10', '14:25']] },
    { name: 'two meetings with a gap', view: '2202', want: [['Busy', '14:00', '14:10'], ['Busy', '14:15', '14:20']] },
    { name: 'each status', view: '12340', want: [
      ['Tentative', '14:00', '14:05'], ['Busy', '14:05', '14:10'],
      ['OutOfOffice', '14:10', '14:15'], ['WorkingElsewhere', '14:15', '14:20'],
    ] },
    { name: 'no data as unknown, not free', view: '555', want: [['Unknown', '14:00', '14:15']] },
  ])('reads $name', ({ view, want }) => {
    const blocks = parseAvailabilityView(view, Date.parse(RANGE.startDate));
    expect(blocks.map(b => [b.status, b.start.slice(11, 16), b.end.slice(11, 16)])).toEqual(want);
  });
});

describe('getAvailability', () => {
  it('asks for the range in UTC, rounded out to whole slots', async () => {
    answer(respond([ana]));
    const result = await getAvailability(['ana@contoso.com'], { startDate: '2026-12-21T09:02:00-05:00', endDate: '2026-12-21T14:58:00Z' });

    expect(result).toMatchObject({ ok: true, value: { startDate: '2026-12-21T14:00:00.000Z', endDate: '2026-12-21T15:00:00.000Z' } });
    const requests = mockHttp.mock.calls.map(([url, opts]) => [url, JSON.parse((opts as { body: string }).body)]);
    expect(requests).toEqual([
      ['https://graph.microsoft.com/v1.0/me/calendar/getSchedule', {
        schedules: ['ana@contoso.com'],
        startTime: { dateTime: '2026-12-21T14:00:00', timeZone: 'UTC' },
        endTime: { dateTime: '2026-12-21T15:00:00', timeZone: 'UTC' },
        availabilityViewInterval: 5,
      }],
      ['https://graph.microsoft.com/v1.0/me/getMailTips', { EmailAddresses: ['ana@contoso.com'], MailTipsOptions: 'automaticReplies' }],
    ]);
  });

  it('defaults to the next 7 days', async () => {
    vi.useFakeTimers({ now: Date.parse('2026-12-21T14:03:00Z') });
    answer(respond([ana]));
    expect(await getAvailability(['ana@contoso.com'])).toMatchObject({
      ok: true, value: { startDate: '2026-12-21T14:00:00.000Z', endDate: '2026-12-28T14:00:00.000Z' },
    });
  });

  it('returns busy blocks, working hours and the automatic reply of each person', async () => {
    answer(
      respond([
        ana,
        // Shares only merged free/busy: no items and no working hours, but out of office.
        { scheduleId: 'bruno@contoso.com', availabilityView: '333333333333', scheduleItems: [] },
        { scheduleId: 'someone@example.com', error: { responseCode: '5016', message: 'Proxy web request failed. ' } },
      ]),
      respond([
        { emailAddress: { address: 'ana@contoso.com' }, automaticReplies: {} },
        { emailAddress: { address: 'BRUNO@contoso.com' }, automaticReplies: { message: '<p>Back on <b>4 January</b></p>' } },
      ]),
    );

    const result = await getAvailability(['Ana@contoso.com', 'bruno@contoso.com', 'someone@example.com'], RANGE);

    expect(result.ok && result.value.warnings).toBeUndefined();
    expect(result.ok && result.value.people).toEqual([
      {
        email: 'Ana@contoso.com',
        busy: [
          { status: 'Busy', start: '2026-12-21T14:10:00.000Z', end: '2026-12-21T14:30:00.000Z' },
          { status: 'Tentative', start: '2026-12-21T14:40:00.000Z', end: '2026-12-21T15:00:00.000Z' },
        ],
        workingHours: { days: ['monday', 'friday'], start: '08:00', end: '17:00', timeZone: 'Eastern Standard Time' },
      },
      {
        email: 'bruno@contoso.com',
        busy: [{ status: 'OutOfOffice', start: '2026-12-21T14:00:00.000Z', end: '2026-12-21T15:00:00.000Z' }],
        automaticReply: 'Back on 4 January',
      },
      { email: 'someone@example.com', error: expect.stringContaining('5016: Proxy web request failed.') },
    ]);
  });

  it('says so when the automatic replies could not be checked', async () => {
    answer(respond([ana]), err(createError(ErrorCode.API_ERROR, 'HTTP 500')));
    expect(await getAvailability(['ana@contoso.com'], RANGE)).toMatchObject({
      ok: true,
      value: { people: [{ email: 'ana@contoso.com' }], warnings: ['Could not check automatic replies: HTTP 500'] },
    });
  });

  it.each([
    { name: 'a rejected token', from: ErrorCode.AUTH_EXPIRED, want: ErrorCode.API_ERROR },
    { name: 'a forbidden token', from: ErrorCode.AUTH_REQUIRED, want: ErrorCode.ACCESS_DENIED },
    { name: 'throttling', from: ErrorCode.RATE_LIMITED, want: ErrorCode.RATE_LIMITED },
  ])('reports $name as $want', async ({ from, want }) => {
    answer(err(createError(from, 'failed')));
    expect(await getAvailability(['ana@contoso.com'], RANGE)).toMatchObject({ ok: false, error: { code: want } });
  });

  it.each([
    { name: 'a start that is not a date', startDate: 'tomorrow', endDate: RANGE.endDate },
    { name: 'an end that is not a date', startDate: RANGE.startDate, endDate: 'friday' },
    { name: 'an end before the start', startDate: RANGE.endDate, endDate: RANGE.startDate },
    { name: 'more than 62 days', startDate: '2026-12-01T00:00:00Z', endDate: '2027-02-02T00:00:00Z' },
  ])('refuses $name before using the token', async ({ startDate, endDate }) => {
    expect(await getAvailability(['ana@contoso.com'], { startDate, endDate })).toMatchObject({ ok: false, error: { code: ErrorCode.INVALID_INPUT } });
    expect(requireGraphTokenAsync).not.toHaveBeenCalled();
  });
});
