/**
 * Microsoft Graph calendar operations: answering meeting invites.
 *
 * The `id` that teams_get_meetings returns (the calendarView objectId) is the
 * Graph event id, so it can be used here directly.
 */

import { httpRequest } from '../utils/http.js';
import { type Result, ok, err } from '../types/result.js';
import { ErrorCode, createError } from '../types/errors.js';
import { requireGraphTokenAsync } from '../utils/auth-guards.js';
import { GRAPH_API } from '../utils/api-config.js';
import { graphAuthError } from './graph-files-api.js';

/** An answer to a meeting invite. */
export type MeetingResponse = 'accept' | 'tentative' | 'decline';

const GRAPH_ACTIONS = {
  accept: 'accept',
  tentative: 'tentativelyAccept',
  decline: 'decline',
} as const satisfies Record<MeetingResponse, string>;

export interface RespondToMeetingOptions {
  /** Note to the organizer, sent with the answer. */
  comment?: string;
  /** Tell the organizer (default true). False only updates your own calendar. */
  sendResponse?: boolean;
  /** For an occurrence of a recurring meeting, answer the whole series. */
  series?: boolean;
}

export interface RespondToMeetingResult {
  /** The event that was answered: the series when `series` was set on an occurrence. */
  eventId: string;
  response: MeetingResponse;
  /** True when the whole series was answered. */
  series: boolean;
  sentToOrganizer: boolean;
}

/** Answers a meeting invite, by an `id` from teams_get_meetings. */
export async function respondToMeeting(
  meetingId: string,
  response: MeetingResponse,
  options: RespondToMeetingOptions = {},
): Promise<Result<RespondToMeetingResult>> {
  if (!meetingId.trim()) {
    return err(createError(ErrorCode.INVALID_INPUT, 'meetingId must not be empty',
      { suggestions: ["Use an 'id' value from teams_get_meetings results"] }));
  }

  const tokenResult = await requireGraphTokenAsync();
  if (!tokenResult.ok) return tokenResult;
  const token = tokenResult.value;
  const headers = { Authorization: `Bearer ${token}`, Accept: 'application/json' };

  let eventId = meetingId;
  if (options.series) {
    const event = await httpRequest<{ seriesMasterId?: string }>(
      `${GRAPH_API.event(meetingId)}?$select=seriesMasterId`, { method: 'GET', headers });
    if (!event.ok) return meetingError(event.error, token);
    eventId = event.value.data.seriesMasterId || meetingId;
  }

  const sendResponse = options.sendResponse ?? true;
  const answer = await httpRequest<unknown>(GRAPH_API.eventResponse(eventId, GRAPH_ACTIONS[response]), {
    method: 'POST',
    headers: { ...headers, 'Content-Type': 'application/json' },
    body: JSON.stringify({ sendResponse, ...(options.comment ? { comment: options.comment } : {}) }),
  });
  if (!answer.ok) return meetingError(answer.error, token);

  return ok({ eventId, response, series: eventId !== meetingId, sentToOrganizer: sendResponse });
}

function meetingError(error: Parameters<typeof graphAuthError>[0], token: string): Result<never> {
  const authError = graphAuthError(error, token, 'meeting');
  if (authError) return err(authError);
  if (error.code !== ErrorCode.NOT_FOUND) return err(error);
  return err(createError(ErrorCode.NOT_FOUND,
    `Meeting not found. It may have been cancelled or moved. (${error.message})`,
    { retryable: false, suggestions: ["Use an 'id' value from teams_get_meetings results"] }));
}
