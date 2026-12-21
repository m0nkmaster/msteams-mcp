/**
 * Meeting/calendar-related tool handlers.
 */

import { z } from 'zod';
import type { Tool } from '@modelcontextprotocol/sdk/types.js';
import type { RegisteredTool, ToolResult } from './index.js';
import { handleApiResult } from './index.js';
import { getCalendarView } from '../api/calendar-api.js';
import { getTranscriptContent } from '../api/transcript-api.js';
import { respondToMeeting } from '../api/graph-calendar-api.js';
import {
  DEFAULT_MEETING_LIMIT,
  MAX_MEETING_LIMIT,
} from '../constants.js';

// ─────────────────────────────────────────────────────────────────────────────
// Schemas
// ─────────────────────────────────────────────────────────────────────────────

export const GetMeetingsInputSchema = z.object({
  startDate: z.string().optional(),
  endDate: z.string().optional(),
  includeAllDay: z.boolean().optional().default(false),
  limit: z.number().min(1).max(MAX_MEETING_LIMIT).optional().default(DEFAULT_MEETING_LIMIT),
});

export const GetTranscriptInputSchema = z.object({
  threadId: z.string().min(1),
  meetingDate: z.string().optional(),
});

export const RespondToMeetingInputSchema = z.object({
  meetingId: z.string().min(1, 'meetingId cannot be empty'),
  response: z.enum(['accept', 'tentative', 'decline']),
  comment: z.string().optional(),
  sendResponse: z.boolean().optional().default(true),
  series: z.boolean().optional().default(false),
});

// ─────────────────────────────────────────────────────────────────────────────
// Tool Definitions
// ─────────────────────────────────────────────────────────────────────────────

const getMeetingsToolDefinition: Tool = {
  name: 'teams_get_meetings',
  description: 'Get meetings from your Teams calendar. Returns meetings with: subject, startTime, endTime, organizer (name/email), location, joinUrl (Teams link), threadId (use with teams_get_thread to read meeting chat), myResponse (None/Accepted/Tentative/Declined), showAs (Free/Busy), isOrganizer, and id (use with teams_respond_to_meeting). Defaults to next 7 days from now. For past meetings (e.g., "summarise my last meeting"), set startDate to a past date. To find meetings with a person, get results and filter by organizer.email.',
  inputSchema: {
    type: 'object',
    properties: {
      startDate: {
        type: 'string',
        description: 'Start of date range (ISO 8601, e.g., "2026-02-01T00:00:00.000Z"). Defaults to now.',
      },
      endDate: {
        type: 'string',
        description: 'End of date range (ISO 8601). Defaults to 7 days from now.',
      },
      includeAllDay: {
        type: 'boolean',
        description: 'Also return all-day events, for example holidays and days when the office is closed (default: false, they are left out). They have isAllDay true, and startTime and endTime are dates (endTime is the day after the last day).',
      },
      limit: {
        type: 'number',
        description: 'Maximum number of meetings to return (default: 50, max: 200). hasMore is true when the date range has more: raise the limit, or call again with startDate set to the startTime of the last meeting (that meeting comes again).',
      },
    },
    required: [],
  },
};

// ─────────────────────────────────────────────────────────────────────────────
// Handlers
// ─────────────────────────────────────────────────────────────────────────────

async function handleGetMeetings(
  input: z.infer<typeof GetMeetingsInputSchema>
): Promise<ToolResult> {
  const result = await getCalendarView({
    startDate: input.startDate,
    endDate: input.endDate,
    includeAllDay: input.includeAllDay,
    limit: input.limit,
  });

  return handleApiResult(result, (value) => ({
    count: value.count,
    hasMore: value.hasMore,
    meetings: value.meetings,
  }));
}

// ─────────────────────────────────────────────────────────────────────────────
// Transcript Tool
// ─────────────────────────────────────────────────────────────────────────────

const getTranscriptToolDefinition: Tool = {
  name: 'teams_get_transcript',
  description: 'Get the transcript of a Teams meeting. Requires the meeting\'s threadId (from teams_get_meetings). Returns formatted transcript text with timestamps and speaker names, ready for reading or summarization. The meeting must have had transcription enabled. Optionally pass meetingDate (ISO string, e.g. the startTime from teams_get_meetings) to narrow the search.',
  inputSchema: {
    type: 'object',
    properties: {
      threadId: {
        type: 'string',
        description: 'The meeting thread ID (from the threadId field of teams_get_meetings results, e.g., "19:meeting_xxx@thread.v2").',
      },
      meetingDate: {
        type: 'string',
        description: 'Optional ISO date/time of the meeting (e.g., the startTime from teams_get_meetings). Helps narrow the search for recurring meetings.',
      },
    },
    required: ['threadId'],
  },
};

const respondToMeetingToolDefinition: Tool = {
  name: 'teams_respond_to_meeting',
  description: 'Accept, tentatively accept or decline a meeting invite. By default the answer is sent to the organizer, like answering in Outlook or Teams. Use the id from teams_get_meetings. For a recurring meeting, that id is one occurrence; set series to true to answer the whole series.',
  inputSchema: {
    type: 'object',
    properties: {
      meetingId: {
        type: 'string',
        description: 'The meeting id from teams_get_meetings.',
      },
      response: {
        type: 'string',
        enum: ['accept', 'tentative', 'decline'],
        description: 'Your answer.',
      },
      comment: {
        type: 'string',
        description: 'Optional note to the organizer, sent with the answer.',
      },
      sendResponse: {
        type: 'boolean',
        description: 'Send the answer to the organizer (default: true). Set false to only update your own calendar.',
      },
      series: {
        type: 'boolean',
        description: 'For an occurrence of a recurring meeting, answer the whole series instead (default: false).',
      },
    },
    required: ['meetingId', 'response'],
  },
};

async function handleRespondToMeeting(
  input: z.infer<typeof RespondToMeetingInputSchema>
): Promise<ToolResult> {
  const result = await respondToMeeting(input.meetingId, input.response, {
    comment: input.comment,
    sendResponse: input.sendResponse,
    series: input.series,
  });

  return handleApiResult(result, (value) => ({ ...value }));
}

async function handleGetTranscript(
  input: z.infer<typeof GetTranscriptInputSchema>
): Promise<ToolResult> {
  const result = await getTranscriptContent(input.threadId, input.meetingDate);

  return handleApiResult(result, (value) => ({
    meetingTitle: value.meetingTitle,
    speakers: value.speakers,
    entryCount: value.entryCount,
    transcript: value.formattedText,
  }));
}

// ─────────────────────────────────────────────────────────────────────────────
// Exports
// ─────────────────────────────────────────────────────────────────────────────

export const getMeetingsTool: RegisteredTool<typeof GetMeetingsInputSchema> = {
  definition: getMeetingsToolDefinition,
  schema: GetMeetingsInputSchema,
  handler: handleGetMeetings,
};

export const getTranscriptTool: RegisteredTool<typeof GetTranscriptInputSchema> = {
  definition: getTranscriptToolDefinition,
  schema: GetTranscriptInputSchema,
  handler: handleGetTranscript,
};

export const respondToMeetingTool: RegisteredTool<typeof RespondToMeetingInputSchema> = {
  definition: respondToMeetingToolDefinition,
  schema: RespondToMeetingInputSchema,
  handler: handleRespondToMeeting,
};

/** All meeting-related tools. */
export const meetingTools = [getMeetingsTool, getTranscriptTool, respondToMeetingTool];
