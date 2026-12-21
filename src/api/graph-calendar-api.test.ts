import { describe, it, expect, vi, beforeEach } from 'vitest';
import { httpRequest } from '../utils/http.js';
import { requireGraphTokenAsync } from '../utils/auth-guards.js';
import { invalidateAccessToken } from '../auth/token-extractor.js';
import { ok, err } from '../types/result.js';
import { ErrorCode, createError } from '../types/errors.js';
import { respondToMeeting, type MeetingResponse, type RespondToMeetingOptions } from './graph-calendar-api.js';

vi.mock('../utils/http.js', () => ({ httpRequest: vi.fn() }));
vi.mock('../utils/auth-guards.js', () => ({ requireGraphTokenAsync: vi.fn() }));
vi.mock('../auth/token-extractor.js', () => ({ invalidateAccessToken: vi.fn() }));

const OCCURRENCE = 'AAMkAGE1-occurrence=';
const SERIES = 'AAMkAGE1-series=';
const EVENTS = 'https://graph.microsoft.com/v1.0/me/events/';
const mockHttp = vi.mocked(httpRequest);
const accepted = ok({ status: 202, headers: new Headers(), data: {} });

beforeEach(() => {
  vi.clearAllMocks();
  vi.mocked(requireGraphTokenAsync).mockResolvedValue(ok('graph-token'));
});

describe('respondToMeeting', () => {
  type Case = {
    name: string;
    response: MeetingResponse;
    options?: RespondToMeetingOptions;
    seriesMasterId?: string;
    url: string;
    body: Record<string, unknown>;
    result: { eventId: string; series: boolean; sentToOrganizer: boolean };
  };
  it.each<Case>([
    {
      name: 'accepts and tells the organizer by default',
      response: 'accept',
      url: `${EVENTS}${encodeURIComponent(OCCURRENCE)}/accept`,
      body: { sendResponse: true },
      result: { eventId: OCCURRENCE, series: false, sentToOrganizer: true },
    },
    {
      name: 'tentatively accepts with a comment, without telling the organizer',
      response: 'tentative',
      options: { comment: 'Might be late', sendResponse: false },
      url: `${EVENTS}${encodeURIComponent(OCCURRENCE)}/tentativelyAccept`,
      body: { sendResponse: false, comment: 'Might be late' },
      result: { eventId: OCCURRENCE, series: false, sentToOrganizer: false },
    },
    {
      name: 'declines the whole series of an occurrence',
      response: 'decline',
      options: { series: true },
      seriesMasterId: SERIES,
      url: `${EVENTS}${encodeURIComponent(SERIES)}/decline`,
      body: { sendResponse: true },
      result: { eventId: SERIES, series: true, sentToOrganizer: true },
    },
    {
      name: 'answers the event itself when series is set on a single meeting',
      response: 'accept',
      options: { series: true },
      seriesMasterId: undefined,
      url: `${EVENTS}${encodeURIComponent(OCCURRENCE)}/accept`,
      body: { sendResponse: true },
      result: { eventId: OCCURRENCE, series: false, sentToOrganizer: true },
    },
  ])('$name', async ({ response, options, seriesMasterId, url, body, result }) => {
    if (options?.series) mockHttp.mockResolvedValueOnce(ok({ status: 200, headers: new Headers(), data: { seriesMasterId } }));
    mockHttp.mockResolvedValueOnce(accepted);

    expect(await respondToMeeting(OCCURRENCE, response, options)).toEqual(ok({ response, ...result }));

    const [postUrl, postOpts] = mockHttp.mock.calls.at(-1)!;
    expect(postUrl).toBe(url);
    expect(postOpts).toMatchObject({ method: 'POST', headers: { Authorization: 'Bearer graph-token' } });
    expect(JSON.parse(String(postOpts?.body))).toEqual(body);
    if (options?.series) {
      expect(mockHttp.mock.calls[0][0]).toBe(`${EVENTS}${encodeURIComponent(OCCURRENCE)}?$select=seriesMasterId`);
    }
  });

  it('reports a meeting that is not found with a hint', async () => {
    mockHttp.mockResolvedValueOnce(err(createError(ErrorCode.NOT_FOUND, 'HTTP 404: ErrorItemNotFound')));

    const result = await respondToMeeting(OCCURRENCE, 'accept');

    expect(result).toMatchObject({ ok: false, error: { code: ErrorCode.NOT_FOUND, retryable: false } });
    expect(!result.ok && result.error.message).toContain('ErrorItemNotFound');
  });

  it('maps Graph auth errors so they never trigger a Teams re-login', async () => {
    mockHttp.mockResolvedValueOnce(err(createError(ErrorCode.AUTH_EXPIRED, 'HTTP 401')));
    expect(await respondToMeeting(OCCURRENCE, 'accept')).toMatchObject({ ok: false, error: { code: ErrorCode.API_ERROR, retryable: true } });
    expect(invalidateAccessToken).toHaveBeenCalledWith('graph-token');

    mockHttp.mockResolvedValueOnce(err(createError(ErrorCode.AUTH_REQUIRED, 'HTTP 403')));
    expect(await respondToMeeting(OCCURRENCE, 'accept')).toMatchObject({ ok: false, error: { code: ErrorCode.ACCESS_DENIED } });
  });

  it('rejects an empty id without calling Graph', async () => {
    expect(await respondToMeeting('  ', 'accept')).toMatchObject({ ok: false, error: { code: ErrorCode.INVALID_INPUT } });
    expect(mockHttp).not.toHaveBeenCalled();
  });
});
