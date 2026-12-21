/**
 * Free/busy times, working hours and automatic replies of other people, via
 * Microsoft Graph getSchedule and getMailTips. Both are POST but only read.
 */

import { httpRequest } from '../utils/http.js';
import { type Result, ok, err } from '../types/result.js';
import { ErrorCode, createError } from '../types/errors.js';
import type { RawGraphMailTips, RawGraphSchedule } from '../types/api-responses.js';
import { requireGraphTokenAsync } from '../utils/auth-guards.js';
import { stripHtml } from '../utils/parsers.js';
import { GRAPH_API } from '../utils/api-config.js';
import {
  AVAILABILITY_SLOT_MINUTES,
  DEFAULT_MEETING_DAYS_AHEAD,
  MAX_AVAILABILITY_DAYS,
} from '../constants.js';
import { graphAuthError } from './graph-files-api.js';

const SLOT_MS = AVAILABILITY_SLOT_MINUTES * 60 * 1000;
const DAY_MS = 24 * 60 * 60 * 1000;

/** Digits of `availabilityView`, named like `showAs` in teams_get_meetings. `0` is free. */
const VIEW_STATUS = {
  '1': 'Tentative',
  '2': 'Busy',
  '3': 'OutOfOffice',
  '4': 'WorkingElsewhere',
} as const;

export interface BusyBlock {
  /** Unknown: the person's calendar shares no data for this time, so it may not be free. */
  status: (typeof VIEW_STATUS)[keyof typeof VIEW_STATUS] | 'Unknown';
  start: string;
  end: string;
}

export interface PersonAvailability {
  email: string;
  /** Every time that is not free. Missing when `error` is set. */
  busy?: BusyBlock[];
  /** Times are in `timeZone`, the person's own (a Windows name like "Eastern Standard Time"). */
  workingHours?: { days: string[]; start: string; end: string; timeZone: string };
  /** Text of the automatic reply, when one is on now. */
  automaticReply?: string;
  error?: string;
}

export interface AvailabilityResult {
  startDate: string;
  endDate: string;
  people: PersonAvailability[];
  warnings?: string[];
}

/**
 * Turns `availabilityView` (one digit per slot) into blocks of the same status.
 *
 * The view is used instead of `scheduleItems` because that list is empty for
 * people who share only merged free/busy, even when they are out of office.
 */
export function parseAvailabilityView(view: string, startMs: number): BusyBlock[] {
  const slotTime = (slot: number): string => new Date(startMs + slot * SLOT_MS).toISOString();
  return [...view.matchAll(/([^0])\1*/g)].map(run => ({
    status: VIEW_STATUS[run[1] as keyof typeof VIEW_STATUS] ?? 'Unknown',
    start: slotTime(run.index),
    end: slotTime(run.index + run[0].length),
  }));
}

/** Reads when people are free or busy. Defaults to the next 7 days. Read-only. */
export async function getAvailability(
  emails: string[],
  options: { startDate?: string; endDate?: string } = {},
): Promise<Result<AvailabilityResult>> {
  const startMs = Math.floor((options.startDate ? Date.parse(options.startDate) : Date.now()) / SLOT_MS) * SLOT_MS;
  const endMs = options.endDate
    ? Math.ceil(Date.parse(options.endDate) / SLOT_MS) * SLOT_MS
    : startMs + DEFAULT_MEETING_DAYS_AHEAD * DAY_MS;
  // Written so that an invalid date (NaN) fails it too.
  if (!(endMs > startMs && endMs - startMs <= MAX_AVAILABILITY_DAYS * DAY_MS)) {
    return err(createError(ErrorCode.INVALID_INPUT,
      `startDate and endDate must be ISO 8601 dates, with endDate after startDate and at most ${MAX_AVAILABILITY_DAYS} days between them`));
  }

  const tokenResult = await requireGraphTokenAsync();
  if (!tokenResult.ok) return tokenResult;
  const token = tokenResult.value;

  const post = <T>(url: string, body: object) => httpRequest<{ value?: T[] }>(url, {
    method: 'POST',
    headers: { Authorization: `Bearer ${token}`, Accept: 'application/json', 'Content-Type': 'application/json' },
    body: JSON.stringify(body),
  });
  const graphTime = (ms: number) => ({ dateTime: new Date(ms).toISOString().slice(0, 19), timeZone: 'UTC' });
  const [schedules, mailTips] = await Promise.all([
    post<RawGraphSchedule>(GRAPH_API.schedule, {
      schedules: emails,
      startTime: graphTime(startMs),
      endTime: graphTime(endMs),
      availabilityViewInterval: AVAILABILITY_SLOT_MINUTES,
    }),
    post<RawGraphMailTips>(GRAPH_API.mailTips, { EmailAddresses: emails, MailTipsOptions: 'automaticReplies' }),
  ]);
  if (!schedules.ok) return err(graphAuthError(schedules.error, token, 'calendar') ?? schedules.error);

  const scheduleOf = new Map(schedules.value.data.value?.map(s => [s.scheduleId?.toLowerCase(), s]));
  const tipsOf = new Map(mailTips.ok
    ? mailTips.value.data.value?.map(t => [t.emailAddress?.address?.toLowerCase(), t])
    : []);

  return ok({
    startDate: new Date(startMs).toISOString(),
    endDate: new Date(endMs).toISOString(),
    people: emails.map(email => {
      const reply = stripHtml(tipsOf.get(email.toLowerCase())?.automaticReplies?.message ?? '');
      return {
        ...parseSchedule(email, scheduleOf.get(email.toLowerCase()), startMs),
        ...(reply ? { automaticReply: reply } : {}),
      };
    }),
    ...(mailTips.ok ? {} : { warnings: [`Could not check automatic replies: ${mailTips.error.message}`] }),
  });
}

function parseSchedule(email: string, raw: RawGraphSchedule | undefined, startMs: number): PersonAvailability {
  if (raw?.availabilityView === undefined) {
    const detail = raw?.error ? ` (${raw.error.responseCode}: ${raw.error.message?.trim()})` : '';
    return { email, error: `No calendar data. Check the address; people outside your organisation may not be visible.${detail}` };
  }
  const hours = raw.workingHours;
  return {
    email,
    busy: parseAvailabilityView(raw.availabilityView, startMs),
    ...(hours ? {
      workingHours: {
        days: hours.daysOfWeek ?? [],
        start: hours.startTime?.slice(0, 5) ?? '',
        end: hours.endTime?.slice(0, 5) ?? '',
        timeZone: hours.timeZone?.name ?? '',
      },
    } : {}),
  };
}
