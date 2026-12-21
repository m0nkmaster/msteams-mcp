/**
 * Calendar events via Microsoft Graph: one event in detail, and what changed since a date.
 *
 * The Teams calendar API (calendar-api.ts) has no attendees and no series. Its
 * event ids are Graph event ids, so they work here as they are.
 */

import { httpRequest } from '../utils/http.js';
import { type Result, ok, err } from '../types/result.js';
import { ErrorCode, createError, type McpError } from '../types/errors.js';
import { requireGraphTokenAsync } from '../utils/auth-guards.js';
import { GRAPH_API } from '../utils/api-config.js';
import { DEFAULT_MEETING_LIMIT } from '../constants.js';
import { graphAuthError } from './graph-files-api.js';
import type { Meeting } from './calendar-api.js';

const EVENT_SELECT =
  'id,type,subject,start,end,isAllDay,isCancelled,organizer,location,onlineMeeting,responseStatus,' +
  'attendees,recurrence,seriesMasterId,createdDateTime,lastModifiedDateTime';

interface RawAddress { name?: string; address?: string }
interface RawTime { dateTime?: string }

/** Raw event from Microsoft Graph /me/events. Times are in UTC unless a `Prefer` header asks for another zone. */
export interface RawGraphEvent {
  id?: string;
  type?: string;
  subject?: string;
  start?: RawTime;
  end?: RawTime;
  isAllDay?: boolean;
  isCancelled?: boolean;
  organizer?: { emailAddress?: RawAddress };
  location?: { displayName?: string };
  onlineMeeting?: { joinUrl?: string } | null;
  responseStatus?: { response?: string };
  attendees?: { type?: string; status?: { response?: string }; emailAddress?: RawAddress }[];
  recurrence?: {
    pattern?: { type?: string; interval?: number; daysOfWeek?: string[]; dayOfMonth?: number; month?: number; index?: string };
    range?: { type?: string; startDate?: string; endDate?: string; numberOfOccurrences?: number };
  } | null;
  seriesMasterId?: string | null;
  createdDateTime?: string;
  lastModifiedDateTime?: string;
  body?: { content?: string };
}

export interface EventAttendee {
  name: string;
  email: string;
  /** required, optional or resource (a room). */
  type: string;
  /** None can also mean that the answer is not in your copy of the event. */
  response: Meeting['myResponse'];
}

/** How a series repeats. Only the fields that its type uses are set. */
export interface EventRecurrence {
  /** daily, weekly, absoluteMonthly, relativeMonthly, absoluteYearly or relativeYearly. */
  type: string;
  interval: number;
  daysOfWeek?: string[];
  dayOfMonth?: number;
  /** first, second, third, fourth or last (with `daysOfWeek`). */
  week?: string;
  month?: number;
  startDate?: string;
  endDate?: string;
  occurrences?: number;
}

export interface CalendarEvent {
  id: string;
  subject: string;
  /** ISO 8601 in UTC, or only the date for an all-day event. For a series, the first occurrence. */
  startTime: string;
  endTime: string;
  isAllDay: boolean;
  isCancelled: boolean;
  organizer: Meeting['organizer'];
  isOrganizer: boolean;
  location?: string;
  joinUrl?: string;
  myResponse: Meeting['myResponse'];
  /** Single, Occurrence, Exception or SeriesMaster, as in teams_get_meetings. */
  eventType: string;
  /** For an occurrence, the id of its series. */
  seriesMasterId?: string;
  recurrence?: EventRecurrence;
  attendeeCount: number;
  attendees?: EventAttendee[];
  /** Plain text. Only from getMeeting. */
  body?: string;
  created?: string;
  lastModified?: string;
}

const EVENT_TYPES: Record<string, string> = {
  singleInstance: 'Single', occurrence: 'Occurrence', exception: 'Exception', seriesMaster: 'SeriesMaster',
};
const RESPONSES: Record<string, Meeting['myResponse']> = {
  organizer: 'Accepted', accepted: 'Accepted', tentativelyAccepted: 'Tentative', declined: 'Declined',
};
const parseResponse = (response?: string): Meeting['myResponse'] => RESPONSES[response ?? ''] ?? 'None';

function parseRecurrence({ pattern = {}, range = {} }: NonNullable<RawGraphEvent['recurrence']>): EventRecurrence {
  const type = pattern.type ?? '';
  return {
    type,
    interval: pattern.interval ?? 1,
    // Graph fills the fields that the type does not use with 0, [] or "first".
    ...(pattern.daysOfWeek?.length ? { daysOfWeek: pattern.daysOfWeek } : {}),
    ...(type.startsWith('absolute') ? { dayOfMonth: pattern.dayOfMonth } : {}),
    ...(type.startsWith('relative') ? { week: pattern.index } : {}),
    ...(type.endsWith('Yearly') ? { month: pattern.month } : {}),
    startDate: range.startDate,
    ...(range.type === 'endDate' ? { endDate: range.endDate } : {}),
    ...(range.type === 'numbered' ? { occurrences: range.numberOfOccurrences } : {}),
  };
}

/** Parses a Graph event, with the list of attendees only when asked (it can have more than 100 people). */
export function parseGraphEvent(raw: RawGraphEvent, withAttendees: boolean): CalendarEvent {
  const time = (value?: RawTime): string =>
    raw.isAllDay ? (value?.dateTime ?? '').slice(0, 10) : `${(value?.dateTime ?? '').slice(0, 19)}Z`;
  const attendees = raw.attendees ?? [];
  return {
    id: raw.id ?? '',
    subject: raw.subject || '(No subject)',
    startTime: time(raw.start),
    endTime: time(raw.end),
    isAllDay: raw.isAllDay === true,
    isCancelled: raw.isCancelled === true,
    organizer: { name: raw.organizer?.emailAddress?.name ?? 'Unknown', email: raw.organizer?.emailAddress?.address ?? '' },
    isOrganizer: raw.responseStatus?.response === 'organizer',
    location: raw.location?.displayName || undefined,
    joinUrl: raw.onlineMeeting?.joinUrl,
    myResponse: parseResponse(raw.responseStatus?.response),
    eventType: EVENT_TYPES[raw.type ?? ''] ?? 'Single',
    seriesMasterId: raw.seriesMasterId ?? undefined,
    recurrence: raw.recurrence ? parseRecurrence(raw.recurrence) : undefined,
    attendeeCount: attendees.length,
    ...(withAttendees ? {
      attendees: attendees.map(a => ({
        name: a.emailAddress?.name ?? '',
        email: a.emailAddress?.address ?? '',
        type: a.type ?? 'required',
        response: parseResponse(a.status?.response),
      })),
    } : {}),
    body: raw.body?.content?.trim() || undefined,
    created: raw.createdDateTime,
    lastModified: raw.lastModifiedDateTime,
  };
}

/** Fetches one event with its attendees and text, by an `id` from teams_get_meetings. Read-only. */
export async function getMeeting(id: string): Promise<Result<CalendarEvent>> {
  const response = await graphGet<RawGraphEvent>(
    `${GRAPH_API.events}/${encodeURIComponent(id)}?${new URLSearchParams({ $select: `${EVENT_SELECT},body` })}`);
  return response.ok ? ok(parseGraphEvent(response.value, true)) : response;
}

export interface CalendarChangesResult {
  since: string;
  /** Newest change first. */
  events: CalendarEvent[];
  /** True when there are older changes after `since` that did not fit in the limit. */
  hasMore: boolean;
}

/**
 * Lists the events that were created or changed since a date, at any time in the
 * calendar. A recurring meeting comes as its series, also when only one
 * occurrence changed. Read-only.
 */
export async function getCalendarChanges(
  options: { since: string; limit?: number; includeAttendees?: boolean },
): Promise<Result<CalendarChangesResult>> {
  const sinceMs = Date.parse(options.since);
  if (Number.isNaN(sinceMs)) {
    return err(createError(ErrorCode.INVALID_INPUT, `Invalid 'since': "${options.since}". Expected an ISO 8601 date, e.g. "2026-02-01T00:00:00Z".`));
  }
  const since = new Date(sinceMs).toISOString();
  const response = await graphGet<{ value?: RawGraphEvent[]; '@odata.nextLink'?: string }>(`${GRAPH_API.events}?${new URLSearchParams({
    $filter: `lastModifiedDateTime ge ${since}`,
    $orderby: 'lastModifiedDateTime desc',
    $top: String(options.limit ?? DEFAULT_MEETING_LIMIT),
    $select: EVENT_SELECT,
  })}`);
  if (!response.ok) return response;
  return ok({
    since,
    events: (response.value.value ?? []).map(event => parseGraphEvent(event, options.includeAttendees === true)),
    hasMore: response.value['@odata.nextLink'] !== undefined,
  });
}

async function graphGet<T>(url: string): Promise<Result<T>> {
  const tokenResult = await requireGraphTokenAsync();
  if (!tokenResult.ok) return tokenResult;
  const token = tokenResult.value;
  const response = await httpRequest<T>(url, {
    method: 'GET',
    headers: { Authorization: `Bearer ${token}`, Accept: 'application/json', Prefer: 'outlook.body-content-type="text"' },
  });
  return response.ok ? ok(response.value.data) : err(eventError(response.error, token));
}

function eventError(error: McpError, token: string): McpError {
  const authError = graphAuthError(error, token, 'meeting');
  if (authError) return authError;
  if (error.code !== ErrorCode.NOT_FOUND) return error;
  return createError(ErrorCode.NOT_FOUND,
    `Meeting not found. It may have been deleted or moved. (${error.message})`,
    { retryable: false, suggestions: ["Use an 'id' value from teams_get_meetings results"] });
}
