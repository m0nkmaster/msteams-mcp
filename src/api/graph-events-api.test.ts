import { describe, it, expect, vi, beforeEach } from 'vitest';
import { httpRequest } from '../utils/http.js';
import { requireGraphTokenAsync } from '../utils/auth-guards.js';
import { ok, err } from '../types/result.js';
import { ErrorCode, createError } from '../types/errors.js';
import { getCalendarChanges, getMeeting, parseGraphEvent, type CalendarEvent, type RawGraphEvent } from './graph-events-api.js';

vi.mock('../utils/http.js', () => ({ httpRequest: vi.fn() }));
vi.mock('../utils/auth-guards.js', () => ({ requireGraphTokenAsync: vi.fn() }));
vi.mock('../auth/token-extractor.js', () => ({ invalidateAccessToken: vi.fn() }));

const mockHttp = vi.mocked(httpRequest);
const respond = (data: object) => ok({ status: 200, headers: new Headers(), data });
const person = (name: string) => ({ name, address: `${name.toLowerCase()}@contoso.com` });

const planning: RawGraphEvent = {
  id: 'AAMk+planning/1=',
  type: 'occurrence',
  subject: 'Planning',
  start: { dateTime: '2026-12-21T14:00:00.0000000' },
  end: { dateTime: '2026-12-21T15:00:00.0000000' },
  isAllDay: false,
  isCancelled: false,
  organizer: { emailAddress: person('Ana') },
  location: { displayName: '' },
  onlineMeeting: { joinUrl: 'https://teams.microsoft.com/l/meetup-join/1' },
  responseStatus: { response: 'tentativelyAccepted' },
  attendees: [
    { type: 'required', status: { response: 'accepted' }, emailAddress: person('Bruno') },
    { type: 'optional', status: { response: 'notResponded' }, emailAddress: person('Carla') },
  ],
  recurrence: null,
  seriesMasterId: 'AAMk-series',
  createdDateTime: '2026-12-01T10:00:00Z',
  lastModifiedDateTime: '2026-12-18T10:00:00Z',
  body: { content: 'Agenda: budget\r\n' },
};

beforeEach(() => {
  vi.clearAllMocks();
  vi.mocked(requireGraphTokenAsync).mockResolvedValue(ok('graph-token'));
});

describe('getMeeting', () => {
  it('returns the event with its attendees, their answers and the text', async () => {
    mockHttp.mockResolvedValue(respond(planning));

    const result = await getMeeting('AAMk+planning/1=');

    expect(result.ok && result.value).toEqual({
      id: 'AAMk+planning/1=',
      subject: 'Planning',
      startTime: '2026-12-21T14:00:00Z',
      endTime: '2026-12-21T15:00:00Z',
      isAllDay: false,
      isCancelled: false,
      organizer: { name: 'Ana', email: 'ana@contoso.com' },
      isOrganizer: false,
      joinUrl: 'https://teams.microsoft.com/l/meetup-join/1',
      myResponse: 'Tentative',
      eventType: 'Occurrence',
      seriesMasterId: 'AAMk-series',
      attendeeCount: 2,
      attendees: [
        { name: 'Bruno', email: 'bruno@contoso.com', type: 'required', response: 'Accepted' },
        { name: 'Carla', email: 'carla@contoso.com', type: 'optional', response: 'None' },
      ],
      body: 'Agenda: budget',
      created: '2026-12-01T10:00:00Z',
      lastModified: '2026-12-18T10:00:00Z',
    });
    const [url, opts] = mockHttp.mock.calls[0];
    expect(url).toContain(`https://graph.microsoft.com/v1.0/me/events/${encodeURIComponent('AAMk+planning/1=')}?`);
    expect((opts as { headers: Record<string, string> }).headers.Prefer).toBe('outlook.body-content-type="text"');
  });

  it.each([
    { name: 'a deleted meeting', from: ErrorCode.NOT_FOUND, want: ErrorCode.NOT_FOUND },
    { name: 'a rejected token', from: ErrorCode.AUTH_EXPIRED, want: ErrorCode.API_ERROR },
    { name: 'a forbidden token', from: ErrorCode.AUTH_REQUIRED, want: ErrorCode.ACCESS_DENIED },
  ])('reports $name as $want', async ({ from, want }) => {
    mockHttp.mockResolvedValue(err(createError(from, 'failed')));
    expect(await getMeeting('AAMk')).toMatchObject({ ok: false, error: { code: want } });
  });
});

describe('parseGraphEvent', () => {
  it.each<{ name: string; change: RawGraphEvent; want: Partial<CalendarEvent> }>([
    { name: 'an all-day event by date', change: { isAllDay: true, start: { dateTime: '2026-12-25T00:00:00.0000000' }, end: { dateTime: '2026-12-26T00:00:00.0000000' } }, want: { isAllDay: true, startTime: '2026-12-25', endTime: '2026-12-26' } },
    { name: 'a meeting that I organize', change: { responseStatus: { response: 'organizer' } }, want: { isOrganizer: true, myResponse: 'Accepted' } },
    { name: 'a cancelled single meeting', change: { isCancelled: true, type: 'singleInstance', seriesMasterId: null }, want: { isCancelled: true, eventType: 'Single', seriesMasterId: undefined } },
    { name: 'an appointment without people', change: { attendees: [], onlineMeeting: null, subject: '' }, want: { attendeeCount: 0, attendees: [], joinUrl: undefined, subject: '(No subject)' } },
  ])('reads $name', ({ change, want }) => {
    expect(parseGraphEvent({ ...planning, ...change }, true)).toMatchObject(want);
  });

  // Graph sends every pattern field, with 0 or "first" where the type does not use it.
  const unused = { dayOfMonth: 0, month: 0, index: 'first' };
  it.each<{ name: string; recurrence: NonNullable<RawGraphEvent['recurrence']>; want: CalendarEvent['recurrence'] }>([
    {
      name: 'every 2 weeks, without end',
      recurrence: { pattern: { ...unused, type: 'weekly', interval: 2, daysOfWeek: ['monday', 'thursday'] }, range: { type: 'noEnd', startDate: '2026-12-07', endDate: '0001-01-01', numberOfOccurrences: 0 } },
      want: { type: 'weekly', interval: 2, daysOfWeek: ['monday', 'thursday'], startDate: '2026-12-07' },
    },
    {
      name: 'the second Friday of each month, until a date',
      recurrence: { pattern: { ...unused, type: 'relativeMonthly', interval: 1, daysOfWeek: ['friday'], index: 'second' }, range: { type: 'endDate', startDate: '2026-12-11', endDate: '2027-06-11', numberOfOccurrences: 0 } },
      want: { type: 'relativeMonthly', interval: 1, daysOfWeek: ['friday'], week: 'second', startDate: '2026-12-11', endDate: '2027-06-11' },
    },
    {
      name: 'a day of the year, 3 times',
      recurrence: { pattern: { ...unused, type: 'absoluteYearly', interval: 1, daysOfWeek: [], dayOfMonth: 25, month: 12 }, range: { type: 'numbered', startDate: '2026-12-25', endDate: '0001-01-01', numberOfOccurrences: 3 } },
      want: { type: 'absoluteYearly', interval: 1, dayOfMonth: 25, month: 12, startDate: '2026-12-25', occurrences: 3 },
    },
  ])('reads a series: $name', ({ recurrence, want }) => {
    expect(parseGraphEvent({ ...planning, type: 'seriesMaster', recurrence }, false)).toMatchObject({ eventType: 'SeriesMaster', recurrence: want });
    expect(parseGraphEvent({ ...planning, recurrence }, false).recurrence).toEqual(want);
  });
});

describe('getCalendarChanges', () => {
  it('asks for the newest changes first, since the given time in UTC', async () => {
    mockHttp.mockResolvedValue(respond({ value: [planning], '@odata.nextLink': 'https://graph.microsoft.com/next' }));

    const result = await getCalendarChanges({ since: '2026-12-18T06:00:00-03:00', limit: 20 });

    expect(result).toMatchObject({ ok: true, value: { since: '2026-12-18T09:00:00.000Z', hasMore: true, events: [{ subject: 'Planning', attendeeCount: 2 }] } });
    const url = new URL(mockHttp.mock.calls[0][0]);
    expect(url.pathname).toBe('/v1.0/me/events');
    expect(Object.fromEntries(url.searchParams)).toMatchObject({
      $filter: 'lastModifiedDateTime ge 2026-12-18T09:00:00.000Z', $orderby: 'lastModifiedDateTime desc', $top: '20',
    });
  });

  it.each([
    { name: 'leaves the list of attendees out by default', includeAttendees: undefined, want: undefined },
    { name: 'returns the attendees when asked', includeAttendees: true, want: 2 },
  ])('$name', async ({ includeAttendees, want }) => {
    mockHttp.mockResolvedValue(respond({ value: [planning] }));
    const result = await getCalendarChanges({ since: '2026-12-18T00:00:00Z', includeAttendees });
    expect(result.ok && result.value.hasMore).toBe(false);
    expect(result.ok && result.value.events[0].attendees?.length).toBe(want);
  });

  it('refuses a date it cannot read, before using the token', async () => {
    expect(await getCalendarChanges({ since: 'yesterday' })).toMatchObject({ ok: false, error: { code: ErrorCode.INVALID_INPUT } });
    expect(requireGraphTokenAsync).not.toHaveBeenCalled();
  });
});
