/**
 * Search-related tool handlers.
 */

import { z } from 'zod';
import type { Tool } from '@modelcontextprotocol/sdk/types.js';
import type { RegisteredTool, ToolResult } from './index.js';
import { handleApiResult } from './index.js';
import { searchMessages, searchEmails, searchChannels, searchChats } from '../api/substrate-api.js';
import { getMyTeamsAndChannels } from '../api/csa-api.js';
import { getEmail } from '../api/graph-mail-api.js';
import { getThreadMessages, getConsumptionHorizon, getRoster, markAsRead, type GetThreadResult } from '../api/chatsvc-api.js';
import { parseTeamsMessageUrl } from '../utils/parsers.js';
import { ErrorCode, createError } from '../types/errors.js';
import {
  DEFAULT_PAGE_SIZE,
  MAX_PAGE_SIZE,
  DEFAULT_THREAD_LIMIT,
  MAX_THREAD_LIMIT,
  DEFAULT_CHANNEL_LIMIT,
  MAX_CHANNEL_LIMIT,
} from '../constants.js';

// ─────────────────────────────────────────────────────────────────────────────
// Schemas
// ─────────────────────────────────────────────────────────────────────────────

export const SearchInputSchema = z.object({
  query: z.string().min(1, 'Query cannot be empty'),
  section: z.string().trim().min(1).optional(),
  maxResults: z.number().int().min(1).optional().default(DEFAULT_PAGE_SIZE),
  from: z.number().int().min(0).optional().default(0),
  size: z.number().int().min(1).max(MAX_PAGE_SIZE).optional().default(DEFAULT_PAGE_SIZE),
});

export const GetThreadInputSchema = z.object({
  conversationId: z.string().min(1, 'Conversation ID cannot be empty').optional(),
  fromUrl: z.string().min(1).optional(),
  threadRootId: z.string().optional(),
  limit: z.number().min(1).max(MAX_THREAD_LIMIT).optional().default(DEFAULT_THREAD_LIMIT),
  markRead: z.boolean().optional().default(false),
  order: z.enum(['asc', 'desc']).optional().default('desc'),
  since: z.string().optional(),
  cursor: z.string().min(1).optional(),
}).refine(d => d.conversationId || d.fromUrl, {
  message: 'Provide either conversationId or fromUrl',
});

export const FindChannelInputSchema = z.object({
  query: z.string().min(1, 'Query cannot be empty'),
  limit: z.number().min(1).max(MAX_CHANNEL_LIMIT).optional().default(DEFAULT_CHANNEL_LIMIT),
});

export const FindChatInputSchema = z.object({
  query: z.string().min(1, 'Query cannot be empty'),
  limit: z.number().min(1).max(MAX_CHANNEL_LIMIT).optional().default(DEFAULT_CHANNEL_LIMIT),
});

export const SearchEmailInputSchema = z.object({
  query: z.string().min(1, 'Query cannot be empty'),
  maxResults: z.number().optional().default(DEFAULT_PAGE_SIZE),
  from: z.number().min(0).optional().default(0),
  size: z.number().min(1).max(MAX_PAGE_SIZE).optional().default(DEFAULT_PAGE_SIZE),
});

export const GetEmailInputSchema = z.object({
  id: z.string().min(1, 'Email id cannot be empty'),
});

// ─────────────────────────────────────────────────────────────────────────────
// Tool Definitions
// ─────────────────────────────────────────────────────────────────────────────

const searchToolDefinition: Tool = {
  name: 'teams_search',
  description: 'Search for messages in Microsoft Teams. Returns matching messages with sender, timestamp, content, conversationId (for replies), and pagination info. Supports operators: from:email, to:name, sent:YYYY-MM-DD, sent:today, is:Messages, is:Meetings, is:Channels, is:Chats, hasattachment:true, "Name" for @mentions. The in:channel operator only works reliably when combined with content (e.g., "meeting in:IT Support"). Combine with NOT to exclude. Results sorted by recency.',
  inputSchema: {
    type: 'object',
    properties: {
      query: {
        type: 'string',
        description: 'Search query with optional operators. WORKING: from:email (or name), to:name (spaces not dots - "to:rob macdonald"), sent:YYYY-MM-DD, sent:>=YYYY-MM-DD, sent:today, is:Channels, is:Chats, is:Meetings (only messages from that kind of conversation), is:Messages (all of them), hasattachment:true, "Display Name" for @mentions. CHANNEL FILTER: in:channel only works reliably WITH content terms (e.g., "budget in:IT Support"). NEVER quote channel names. NOT WORKING: mentions:, sent:lastweek, @me, from:me. Use teams_get_me first to get email/displayName.',
      },
      section: {
        type: 'string',
        description: 'Restrict messages to conversations in this sidebar section (ID or unique name). If membership is partially readable, skippedItems counts omitted entries. Continue with pagination.nextFrom even after an empty page if hasMore is true.',
      },
      maxResults: {
        type: 'number',
        description: 'Maximum number of results to return (default: 25)',
      },
      from: {
        type: 'number',
        description: 'Starting offset for pagination (0-based, default: 0). Use this to get subsequent pages of results.',
      },
      size: {
        type: 'number',
        description: 'Page size (default: 25). Number of results per page.',
      },
    },
    required: ['query'],
  },
};

const getThreadToolDefinition: Tool = {
  name: 'teams_get_thread',
  description: 'Get messages from a Teams conversation/thread. Default: newest-first (latest messages at top). For channels: messages include isThreadReply (true for replies) and threadRootId (ID of the post being replied to). Messages without threadRootId are top-level posts. Use threadRootId to group related messages. Messages include reactions (individual reactors, names resolved where possible), reactionSummary (counts per emoji), mentions (each person or group @mentioned, with mri, displayName and type), and cards (app cards such as a Forms invitation or a link preview, with app, title, text and links) when present. Each message includes a "when" field with the day of week (e.g., "Friday, January 30, 2026, 10:45 AM UTC"). Returns unread count and can optionally mark as read. Pass olderCursor back as cursor to page through older history.',
  inputSchema: {
    type: 'object',
    properties: {
      conversationId: {
        type: 'string',
        description: 'The conversation ID to get messages from (e.g., "19:abc@thread.tacv2" from search results). Either this or fromUrl is required.',
      },
      fromUrl: {
        type: 'string',
        description: 'A Teams message deep link (https://teams.microsoft.com/l/message/...). Parsed into the conversation ID automatically, so you can paste a link directly. If it points to a channel thread reply, the thread is scoped automatically. Use instead of conversationId.',
      },
      threadRootId: {
        type: 'string',
        description: 'For channels: the message ID of a top-level post. When provided, returns only the replies to that specific thread instead of all channel messages.',
      },
      limit: {
        type: 'number',
        description: 'Maximum number of messages to return (default: 50, max: 200)',
      },
      markRead: {
        type: 'boolean',
        description: 'If true, marks the conversation as read up to the latest message after fetching (default: false)',
      },
      order: {
        type: 'string',
        enum: ['asc', 'desc'],
        description: 'Sort order: "desc" (newest-first, default) or "asc" (oldest-first for chronological reading)',
      },
      since: {
        type: 'string',
        description: 'ISO 8601 timestamp (e.g., "2026-02-26T00:00:00Z"). When provided, only returns messages after this time.',
      },
      cursor: {
        type: 'string',
        description: 'The olderCursor from a previous response, to fetch the next-older page of history. Repeat until olderCursor is absent to walk a conversation back to its start. Overrides since.',
      },
    },
  },
};

const findChannelToolDefinition: Tool = {
  name: 'teams_find_channel',
  description: 'Find Teams channels by name. Searches both (1) channels in teams you\'re a member of (reliable) and (2) channels across the organisation (discovery). Results indicate whether you\'re already a member via the isMember field. Channel IDs can be used with teams_get_thread to read messages.',
  inputSchema: {
    type: 'object',
    properties: {
      query: {
        type: 'string',
        description: 'Channel name to search for (partial match)',
      },
      limit: {
        type: 'number',
        description: 'Maximum number of results (default: 10, max: 50)',
      },
    },
    required: ['query'],
  },
};

const findChatToolDefinition: Tool = {
  name: 'teams_find_chat',
  description: 'Find Teams chats by name, the way the Teams search box does. Use it when you know a chat\'s name: teams_list_chats returns only the first page of a long conversation list, so a chat can be missing from it. Returns conversationId, topic, exactMatch (the topic equals the query, ignoring case and extra spaces), threadType, lastMessageTime, totalMembers and the names of some members. Matching is typeahead-style, so near matches can appear next to the exact one: check exactMatch. Use the conversationId with teams_get_thread, teams_send_message or teams_get_chat_members. For channels use teams_find_channel.',
  inputSchema: {
    type: 'object',
    properties: {
      query: {
        type: 'string',
        description: 'Chat name to search for, as shown in Teams',
      },
      limit: {
        type: 'number',
        description: 'Maximum number of results (default: 10, max: 50)',
      },
    },
    required: ['query'],
  },
};

const listTeamsToolDefinition: Tool = {
  name: 'teams_list_teams',
  description: 'List the teams you are a member of, with all their channels. Unlike teams_find_channel, it needs no search term. Each team has teamName, teamId (the team group ID, for teams_get_tags) and description. Each channel has channelId (use with teams_get_thread), channelName, channelType (Standard, Private or Shared) and description.',
  inputSchema: {
    type: 'object',
    properties: {},
  },
};

const searchEmailToolDefinition: Tool = {
  name: 'teams_search_email',
  description: 'Search emails in the user\'s mailbox. Returns matching emails with subject, sender, recipients, timestamp, preview, read status, and pagination info. Each result\'s id can be passed to teams_get_email to fetch the full body, recipients and attachment list. Supports the same search operators as Outlook: from:email, to:name, subject:"text", hasattachment:true, sent:YYYY-MM-DD, sent:>=YYYY-MM-DD, sent:today, is:read, is:unread. Results sorted by recency. Uses the same authentication as Teams — no additional login required.',
  inputSchema: {
    type: 'object',
    properties: {
      query: {
        type: 'string',
        description: 'Search query with optional operators. Supports: from:email, to:name, subject:"text", hasattachment:true, sent:YYYY-MM-DD, sent:>=YYYY-MM-DD, sent:today, is:read, is:unread. Plain text searches across subject and body.',
      },
      maxResults: {
        type: 'number',
        description: 'Maximum number of results to return (default: 25)',
      },
      from: {
        type: 'number',
        description: 'Starting offset for pagination (0-based, default: 0). Use this to get subsequent pages of results.',
      },
      size: {
        type: 'number',
        description: 'Page size (default: 25). Number of results per page.',
      },
    },
    required: ['query'],
  },
};

const getEmailToolDefinition: Tool = {
  name: 'teams_get_email',
  description: 'Fetch the full content of one email: complete body, all recipients (to/cc/bcc), and the attachment list (names, types, sizes). Pass an id from teams_search_email results — search returns only a short preview, use this to read the whole message. The body is returned as readable plain text, with links listed separately. Read-only; does not mark the email as read or download attachments.',
  inputSchema: {
    type: 'object',
    properties: {
      id: {
        type: 'string',
        description: 'Email id from a teams_search_email result.',
      },
    },
    required: ['id'],
  },
};

// ─────────────────────────────────────────────────────────────────────────────
// Handlers
// ─────────────────────────────────────────────────────────────────────────────

async function handleSearch(
  input: z.infer<typeof SearchInputSchema>
): Promise<ToolResult> {
  const result = await searchMessages(input.query, {
    ...(input.section && { section: input.section }),
    maxResults: input.maxResults,
    from: input.from,
    size: input.size,
  });

  if (!result.ok) {
    return { success: false, error: result.error };
  }

  return {
    success: true,
    data: {
      query: input.query,
      resultCount: result.value.results.length,
      ...result.value,
    },
  };
}

async function handleGetThread(
  input: z.infer<typeof GetThreadInputSchema>
): Promise<ToolResult> {
  // Resolve conversation and thread root from a deep link when fromUrl is given.
  let conversationId = input.conversationId;
  let threadRootId = input.threadRootId;
  if (input.fromUrl) {
    const parsed = parseTeamsMessageUrl(input.fromUrl);
    if (!parsed) {
      return {
        success: false,
        error: createError(
          ErrorCode.INVALID_INPUT,
          `Could not parse a Teams message deep link from fromUrl: "${input.fromUrl}". Expected a "/l/message/..." link.`
        ),
      };
    }
    conversationId = parsed.conversationId;
    // A link into a channel thread reply carries the thread root as parentMessageId.
    threadRootId = threadRootId ?? parsed.threadRootId;
  }

  if (!conversationId) {
    return {
      success: false,
      error: createError(ErrorCode.INVALID_INPUT, 'Provide either conversationId or fromUrl.'),
    };
  }

  // Validate since parameter if provided
  let startTime: number | undefined;
  if (input.since) {
    const parsed = new Date(input.since).getTime();
    if (isNaN(parsed)) {
      return {
        success: false,
        error: createError(
          ErrorCode.INVALID_INPUT,
          `Invalid 'since' timestamp: "${input.since}". Expected ISO 8601 format (e.g., "2026-02-26T00:00:00Z").`
        ),
      };
    }
    startTime = parsed;
  }

  const result = await getThreadMessages(conversationId, { 
    limit: input.limit,
    order: input.order,
    startTime,
    replyToMessageId: threadRootId,
    cursor: input.cursor,
  });

  if (!result.ok) {
    return { success: false, error: result.error };
  }

  // Get unread status
  let unreadCount: number | undefined;
  let lastReadMessageId: string | undefined;
  
  const horizonResult = await getConsumptionHorizon(conversationId);
  if (horizonResult.ok) {
    lastReadMessageId = horizonResult.value.lastReadMessageId;
    
    // Message IDs are arrival times. Without a read position (never opened), all are unread.
    const lastRead = Number(lastReadMessageId ?? 0);
    unreadCount = result.value.messages.filter(m => !m.isFromMe && Number(m.id) > lastRead).length;
  }

  // Mark as read if requested
  let markedAsRead = false;
  if (input.markRead && result.value.messages.length > 0) {
    // Find the latest message - depends on sort order
    // desc (default): newest is first [0], asc: newest is last [-1]
    const latestMessage = input.order === 'asc' 
      ? result.value.messages[result.value.messages.length - 1]
      : result.value.messages[0];
    if (latestMessage) {
      const markResult = await markAsRead(conversationId, latestMessage.id);
      markedAsRead = markResult.ok;
    }
  }

  const isFiltered = startTime !== undefined || threadRootId !== undefined;

  return {
    success: true,
    data: {
      conversationId: result.value.conversationId,
      messageCount: result.value.messages.length,
      note: result.value.messages.length === 0 ? await explainEmptyPage(result.value, isFiltered) : undefined,
      unreadCount,
      lastReadMessageId,
      markedAsRead: input.markRead ? markedAsRead : undefined,
      messages: result.value.messages,
      olderCursor: result.value.olderCursor,
    },
  };
}

/** Says why a page has no messages, so it is not taken for an empty conversation. */
async function explainEmptyPage(page: GetThreadResult, isFiltered: boolean): Promise<string> {
  const skipped = page.skippedCount
    ? `This page has only ${page.skippedCount} item(s) that are not shown, like added members or deleted messages. `
    : '';
  if (page.olderCursor) return `${skipped}Pass olderCursor as cursor to read older messages.`;
  if (isFiltered) return `${skipped}No messages match since or threadRootId.`;

  const roster = await getRoster(page.conversationId);
  const sharedFrom = roster.ok ? roster.value.historySharedFrom : undefined;
  return sharedFrom
    ? `${skipped}There are no messages since ${sharedFrom}. Older messages may exist, but they were not shared with you when you were added.`
    : `${skipped}There are no messages to show in this conversation.`;
}

async function handleSearchEmail(
  input: z.infer<typeof SearchEmailInputSchema>
): Promise<ToolResult> {
  const result = await searchEmails(input.query, {
    maxResults: input.maxResults,
    from: input.from,
    size: input.size,
  });

  if (!result.ok) {
    return { success: false, error: result.error };
  }

  return {
    success: true,
    data: {
      query: input.query,
      resultCount: result.value.results.length,
      pagination: {
        from: result.value.pagination.from,
        size: result.value.pagination.size,
        returned: result.value.pagination.returned,
        total: result.value.pagination.total,
        hasMore: result.value.pagination.hasMore,
        nextFrom: result.value.pagination.nextFrom,
      },
      ...(result.value.filteredCount ? {
        calendarResponsesFiltered: result.value.filteredCount,
        note: 'Calendar responses (Accepted/Declined/Tentative) were excluded. Each result includes an emailType field.',
      } : {}),
      results: result.value.results,
    },
  };
}

async function handleGetEmail(
  input: z.infer<typeof GetEmailInputSchema>
): Promise<ToolResult> {
  const result = await getEmail(input.id);
  return handleApiResult(result, (email) => ({ email }));
}

async function handleFindChannel(
  input: z.infer<typeof FindChannelInputSchema>
): Promise<ToolResult> {
  const result = await searchChannels(input.query, input.limit);

  return handleApiResult(result, (value) => ({
    query: input.query,
    count: value.returned,
    channels: value.results,
  }));
}

async function handleFindChat(
  input: z.infer<typeof FindChatInputSchema>
): Promise<ToolResult> {
  const result = await searchChats(input.query, input.limit);

  return handleApiResult(result, (value) => ({
    query: input.query,
    count: value.returned,
    exactMatches: value.exactMatches,
    chats: value.results,
  }));
}

async function handleListTeams(): Promise<ToolResult> {
  const result = await getMyTeamsAndChannels();

  return handleApiResult(result, ({ teams }) => ({
    count: teams.length,
    teams: teams.map(team => ({
      teamName: team.teamName,
      teamId: team.teamId,
      description: team.description,
      channels: team.channels.map(({ channelId, channelName, channelType, description }) => ({
        channelId,
        channelName,
        channelType,
        description,
      })),
    })),
  }));
}

// ─────────────────────────────────────────────────────────────────────────────
// Exports
// ─────────────────────────────────────────────────────────────────────────────

export const searchTool: RegisteredTool<typeof SearchInputSchema> = {
  definition: searchToolDefinition,
  schema: SearchInputSchema,
  handler: handleSearch,
};

export const getThreadTool: RegisteredTool<typeof GetThreadInputSchema> = {
  definition: getThreadToolDefinition,
  schema: GetThreadInputSchema,
  handler: handleGetThread,
};

export const findChatTool: RegisteredTool<typeof FindChatInputSchema> = {
  definition: findChatToolDefinition,
  schema: FindChatInputSchema,
  handler: handleFindChat,
};

export const findChannelTool: RegisteredTool<typeof FindChannelInputSchema> = {
  definition: findChannelToolDefinition,
  schema: FindChannelInputSchema,
  handler: handleFindChannel,
};

export const listTeamsTool: RegisteredTool<z.ZodObject<Record<string, never>>> = {
  definition: listTeamsToolDefinition,
  schema: z.object({}),
  handler: handleListTeams,
};

export const searchEmailTool: RegisteredTool<typeof SearchEmailInputSchema> = {
  definition: searchEmailToolDefinition,
  schema: SearchEmailInputSchema,
  handler: handleSearchEmail,
};

export const getEmailTool: RegisteredTool<typeof GetEmailInputSchema> = {
  definition: getEmailToolDefinition,
  schema: GetEmailInputSchema,
  handler: handleGetEmail,
};

/** All search-related tools. */
export const searchTools = [searchTool, getThreadTool, findChannelTool, findChatTool, listTeamsTool, searchEmailTool, getEmailTool];
