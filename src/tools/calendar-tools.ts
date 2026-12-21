/**
 * Calendar tools on Microsoft Graph: one meeting in detail, and calendar changes.
 */

import { z } from 'zod';
import type { Tool } from '@modelcontextprotocol/sdk/types.js';
import type { RegisteredTool, ToolResult } from './index.js';
import { handleApiResult } from './index.js';
import { getCalendarChanges, getMeeting } from '../api/graph-events-api.js';
import { DEFAULT_MEETING_LIMIT, MAX_MEETING_LIMIT } from '../constants.js';

// ─────────────────────────────────────────────────────────────────────────────
// Schemas
// ─────────────────────────────────────────────────────────────────────────────

export const GetMeetingInputSchema = z.object({
  meetingId: z.string().trim().min(1, 'meetingId cannot be empty'),
});

export const GetCalendarChangesInputSchema = z.object({
  since: z.string().min(1, 'since cannot be empty'),
  includeAttendees: z.boolean().optional().default(false),
  limit: z.number().min(1).max(MAX_MEETING_LIMIT).optional().default(DEFAULT_MEETING_LIMIT),
});

// ─────────────────────────────────────────────────────────────────────────────
// Tool Definitions
// ─────────────────────────────────────────────────────────────────────────────

const getMeetingToolDefinition: Tool = {
  name: 'teams_get_meeting',
  description: 'Get one meeting in detail: who is invited and what each person answered, the description (plain text), and how it repeats. Use the id from teams_get_meetings. Returns: subject, startTime, endTime, isAllDay, isCancelled, organizer, isOrganizer, location, joinUrl, myResponse, eventType, attendeeCount, attendees (name, email, type required/optional/resource, response Accepted/Tentative/Declined/None), body, created, lastModified. An attendee with None may have answered: only the organizer surely has all the answers. For your own answer use myResponse. For one occurrence of a recurring meeting, seriesMasterId is the id of the series: pass it as meetingId to get the recurrence.',
  inputSchema: {
    type: 'object',
    properties: {
      meetingId: {
        type: 'string',
        description: 'The meeting id from teams_get_meetings or teams_get_calendar_changes, or a seriesMasterId.',
      },
    },
    required: ['meetingId'],
  },
};

const getCalendarChangesToolDefinition: Tool = {
  name: 'teams_get_calendar_changes',
  description: 'Get the calendar events that were created or changed since a date, newest change first. Covers the whole calendar, also events far in the future, all-day events and appointments. Compare created with since to know if an event is new. A recurring meeting comes once, as its series (eventType SeriesMaster, with recurrence, and the startTime of its first occurrence), also when only one occurrence changed: use teams_get_meetings to see the dates. Your own answer to an invite can also count as a change. Deleted events are not returned; cancelled ones have isCancelled until they are removed.',
  inputSchema: {
    type: 'object',
    properties: {
      since: {
        type: 'string',
        description: 'Return events changed at or after this time (ISO 8601 with a time zone, e.g., "2026-02-01T00:00:00Z").',
      },
      includeAttendees: {
        type: 'boolean',
        description: 'Also return the attendees of each event and their answers (default: false, only attendeeCount).',
      },
      limit: {
        type: 'number',
        description: `Maximum number of events to return (default: ${DEFAULT_MEETING_LIMIT}, max: ${MAX_MEETING_LIMIT}). hasMore is true when older changes were left out.`,
      },
    },
    required: ['since'],
  },
};

// ─────────────────────────────────────────────────────────────────────────────
// Handlers
// ─────────────────────────────────────────────────────────────────────────────

async function handleGetMeeting(input: z.infer<typeof GetMeetingInputSchema>): Promise<ToolResult> {
  return handleApiResult(await getMeeting(input.meetingId), (meeting) => ({ meeting }));
}

async function handleGetCalendarChanges(input: z.infer<typeof GetCalendarChangesInputSchema>): Promise<ToolResult> {
  return handleApiResult(await getCalendarChanges(input), (value) => ({
    since: value.since,
    count: value.events.length,
    hasMore: value.hasMore,
    events: value.events,
  }));
}

// ─────────────────────────────────────────────────────────────────────────────
// Exports
// ─────────────────────────────────────────────────────────────────────────────

export const getMeetingTool: RegisteredTool<typeof GetMeetingInputSchema> = {
  definition: getMeetingToolDefinition,
  schema: GetMeetingInputSchema,
  handler: handleGetMeeting,
};

export const getCalendarChangesTool: RegisteredTool<typeof GetCalendarChangesInputSchema> = {
  definition: getCalendarChangesToolDefinition,
  schema: GetCalendarChangesInputSchema,
  handler: handleGetCalendarChanges,
};

/** Calendar tools that use Microsoft Graph. */
export const calendarTools = [getMeetingTool, getCalendarChangesTool];
