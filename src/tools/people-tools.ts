/**
 * People-related tool handlers.
 */

import { z } from 'zod';
import type { Tool } from '@modelcontextprotocol/sdk/types.js';
import type { RegisteredTool, ToolResult } from './index.js';
import { handleApiResult } from './index.js';
import { searchPeople, getFrequentContacts } from '../api/substrate-api.js';
import { resolveProfiles } from '../api/profile-api.js';
import { getAvailability } from '../api/graph-availability-api.js';
import { getUserProfile } from '../auth/token-extractor.js';
import { ErrorCode, createError } from '../types/errors.js';
import {
  DEFAULT_PEOPLE_LIMIT,
  MAX_PEOPLE_LIMIT,
  DEFAULT_CONTACTS_LIMIT,
  MAX_CONTACTS_LIMIT,
  MAX_AVAILABILITY_PEOPLE,
} from '../constants.js';

// ─────────────────────────────────────────────────────────────────────────────
// Schemas
// ─────────────────────────────────────────────────────────────────────────────

export const SearchPeopleInputSchema = z.object({
  query: z.string().min(1, 'Query cannot be empty'),
  limit: z.number().min(1).max(MAX_PEOPLE_LIMIT).optional().default(DEFAULT_PEOPLE_LIMIT),
});

export const FrequentContactsInputSchema = z.object({
  limit: z.number().min(1).max(MAX_CONTACTS_LIMIT).optional().default(DEFAULT_CONTACTS_LIMIT),
});

export const GetPersonInputSchema = z.object({
  mris: z.array(z.string().min(1)).min(1, 'At least one MRI is required'),
});

export const GetAvailabilityInputSchema = z.object({
  emails: z.array(z.string().min(1)).min(1, 'At least one email is required').max(MAX_AVAILABILITY_PEOPLE),
  startDate: z.string().optional(),
  endDate: z.string().optional(),
});

// ─────────────────────────────────────────────────────────────────────────────
// Tool Definitions
// ─────────────────────────────────────────────────────────────────────────────

const getMeToolDefinition: Tool = {
  name: 'teams_get_me',
  description: 'Get the current user\'s profile information including email, display name, and Teams ID. Useful for finding @mentions or identifying the current user.',
  inputSchema: {
    type: 'object',
    properties: {},
  },
};

const searchPeopleToolDefinition: Tool = {
  name: 'teams_search_people',
  description: 'Search for people in Microsoft Teams by name or email. Returns matching users with display name, email, job title, and department. Useful for finding someone to message.',
  inputSchema: {
    type: 'object',
    properties: {
      query: {
        type: 'string',
        description: 'Search term - can be a name, email address, or partial match',
      },
      limit: {
        type: 'number',
        description: 'Maximum number of results to return (default: 10)',
      },
    },
    required: ['query'],
  },
};

const frequentContactsToolDefinition: Tool = {
  name: 'teams_get_frequent_contacts',
  description: 'Get the user\'s frequently contacted people, ranked by interaction frequency. Useful for resolving ambiguous names (e.g., "Rob" → which Rob?) by checking who the user commonly works with. Returns display name, email, job title, and department.',
  inputSchema: {
    type: 'object',
    properties: {
      limit: {
        type: 'number',
        description: 'Maximum number of contacts to return (default: 50)',
      },
    },
  },
};

const getPersonToolDefinition: Tool = {
  name: 'teams_get_person',
  description: 'Get one or more people\'s profiles by MRI (e.g. "8:orgid:uuid"). Returns display name, email, job title, department, and company. Useful for resolving MRIs (e.g. from reactions or activity) to real identities. Pass multiple MRIs for batch lookup.',
  inputSchema: {
    type: 'object',
    properties: {
      mris: {
        type: 'array',
        items: { type: 'string' },
        description: 'One or more MRIs to look up (e.g. ["8:orgid:abc-123", "8:orgid:def-456"]).',
        minItems: 1,
      },
    },
    required: ['mris'],
  },
};

const getAvailabilityToolDefinition: Tool = {
  name: 'teams_get_availability',
  description: 'Get when people are free or busy, their working hours, and their automatic reply if one is on now. Use it to find a time for a meeting, or to check if someone is away before you wait for an answer. Returns for each person: busy (every time that is not free, in UTC, with status Busy, Tentative, OutOfOffice, WorkingElsewhere or Unknown), workingHours (in their own timeZone), automaticReply (text). Times not listed in busy are free. Unknown means the calendar shares no data, so do not treat it as free. A person with an error has no calendar data. Meeting subjects are not returned. This is the calendar, not the online/away presence.',
  inputSchema: {
    type: 'object',
    properties: {
      emails: {
        type: 'array',
        items: { type: 'string' },
        description: `Email addresses (max ${MAX_AVAILABILITY_PEOPLE}). Get them from teams_search_people or teams_get_person.`,
        minItems: 1,
        maxItems: MAX_AVAILABILITY_PEOPLE,
      },
      startDate: {
        type: 'string',
        description: 'Start of the range (ISO 8601 with a time zone, e.g., "2026-02-01T09:00:00-05:00"). Defaults to now.',
      },
      endDate: {
        type: 'string',
        description: 'End of the range (ISO 8601 with a time zone). Defaults to 7 days after the start. Max 62 days.',
      },
    },
    required: ['emails'],
  },
};

// ─────────────────────────────────────────────────────────────────────────────
// Handlers
// ─────────────────────────────────────────────────────────────────────────────

async function handleGetMe(
  _input: Record<string, never>
): Promise<ToolResult> {
  const profile = getUserProfile();

  if (!profile) {
    return {
      success: false,
      error: createError(
        ErrorCode.AUTH_REQUIRED,
        'No valid session. Please use teams_login first.'
      ),
    };
  }

  return {
    success: true,
    data: { profile },
  };
}

async function handleSearchPeople(
  input: z.infer<typeof SearchPeopleInputSchema>
): Promise<ToolResult> {
  const result = await searchPeople(input.query, input.limit);

  return handleApiResult(result, (value) => ({
    query: input.query,
    returned: value.returned,
    results: value.results,
  }));
}

async function handleGetFrequentContacts(
  input: z.infer<typeof FrequentContactsInputSchema>
): Promise<ToolResult> {
  const result = await getFrequentContacts(input.limit);

  return handleApiResult(result, (value) => ({
    returned: value.returned,
    contacts: value.results,
  }));
}

async function handleGetPerson(
  input: z.infer<typeof GetPersonInputSchema>
): Promise<ToolResult> {
  const result = await resolveProfiles(input.mris);

  return handleApiResult(result, (value) => {
    const profiles = [...value.profiles.values()];
    return {
      returned: profiles.length,
      unresolved: value.unresolved,
      profiles,
    };
  });
}

async function handleGetAvailability(
  input: z.infer<typeof GetAvailabilityInputSchema>
): Promise<ToolResult> {
  const result = await getAvailability(input.emails, { startDate: input.startDate, endDate: input.endDate });

  return handleApiResult(result, (value) => ({ ...value }));
}

// ─────────────────────────────────────────────────────────────────────────────
// Exports
// ─────────────────────────────────────────────────────────────────────────────

export const getMeTool: RegisteredTool<z.ZodObject<Record<string, never>>> = {
  definition: getMeToolDefinition,
  schema: z.object({}),
  handler: handleGetMe,
};

export const searchPeopleTool: RegisteredTool<typeof SearchPeopleInputSchema> = {
  definition: searchPeopleToolDefinition,
  schema: SearchPeopleInputSchema,
  handler: handleSearchPeople,
};

export const frequentContactsTool: RegisteredTool<typeof FrequentContactsInputSchema> = {
  definition: frequentContactsToolDefinition,
  schema: FrequentContactsInputSchema,
  handler: handleGetFrequentContacts,
};

export const getPersonTool: RegisteredTool<typeof GetPersonInputSchema> = {
  definition: getPersonToolDefinition,
  schema: GetPersonInputSchema,
  handler: handleGetPerson,
};

export const getAvailabilityTool: RegisteredTool<typeof GetAvailabilityInputSchema> = {
  definition: getAvailabilityToolDefinition,
  schema: GetAvailabilityInputSchema,
  handler: handleGetAvailability,
};

/** All people-related tools. */
export const peopleTools = [getMeTool, searchPeopleTool, frequentContactsTool, getPersonTool, getAvailabilityTool];
