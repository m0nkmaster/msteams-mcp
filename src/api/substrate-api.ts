/**
 * Substrate API client for search and people operations.
 * 
 * Handles all calls to substrate.office.com endpoints.
 */

import { httpRequest } from '../utils/http.js';
import { SUBSTRATE_API, getBearerHeaders } from '../utils/api-config.js';
import { createError, ErrorCode } from '../types/errors.js';
import { type Result, err, ok } from '../types/result.js';
import { requireSubstrateTokenAsync, getTenantId, getTeamsBaseUrl, handleSubstrateError } from '../utils/auth-guards.js';
import {
  parseSearchResults,
  parseEmailSearchResults,
  normalizeEmailQuery,
  normalizeTeamsQuery,
  parsePeopleResults,
  parseChannelResults,
  parseChatResults,
  filterChannelsByName,
  type PersonSearchResult,
  type ChannelSearchResult,
  type ChatSearchResult,
  type LinkContext,
} from '../utils/parsers.js';
import { getSectionMembers } from './sections-api.js';
import { MAX_PAGE_SIZE, SECTION_SEARCH_PAGE_LIMIT } from '../constants.js';
import { getMyTeamsAndChannels } from './csa-api.js';
import type { TeamsSearchResult, SearchPaginationResult, EmailSearchResult } from '../types/teams.js';

/** Search result with pagination. */
export interface SearchResult {
  results: TeamsSearchResult[];
  skippedItems?: number;
  pagination: SearchPaginationResult;
}

/** Email search result with pagination. */
export interface EmailSearchResultSet {
  results: EmailSearchResult[];
  pagination: SearchPaginationResult;
  /** Number of calendar responses filtered out (if any). */
  filteredCount?: number;
}

/** People search result. */
export interface PeopleSearchResult {
  results: PersonSearchResult[];
  returned: number;
}

/**
 * Searches Teams messages using the Substrate v2 query API.
 */
export async function searchMessages(
  query: string,
  options: { from?: number; size?: number; maxResults?: number; section?: string } = {}
): Promise<Result<SearchResult>> {
  const from = options.from ?? 0;
  const size = options.size ?? 25;
  let members: Set<string> | undefined;
  let skippedItems = 0;
  if (options.section) {
    const section = await getSectionMembers(options.section);
    if (!section.ok) return section;
    members = new Set(section.value.items.map(item => item.conversationId));
    skippedItems = section.value.skippedItems;
    if (!members.size && skippedItems) {
      return err(createError(ErrorCode.API_ERROR, 'Teams returned no readable conversation IDs for this section.'));
    }
    if (!members.size) return ok({ results: [], pagination: { from, size, returned: 0, total: 0, hasMore: false } });
  }
  const token = await requireSubstrateTokenAsync();
  if (!token.ok) return token;

  const results: TeamsSearchResult[] = [];
  const limit = Math.min(size, options.maxResults ?? size);
  const pageSize = members ? MAX_PAGE_SIZE : size;
  let nextFrom = from;
  let hasMore = false;
  let total: number | undefined;
  // Bound sparse searches. nextFrom always points at the first unexamined source hit.
  for (let page = 0; page < (members ? SECTION_SEARCH_PAGE_LIMIT : 1); page++) {
    const fetchPage = () => searchMessagePage(query, token.value, nextFrom, pageSize,
      { members, limit: limit - results.length });
    let response = await fetchPage();
    // Now and then Substrate answers a later page with no items and "no more", as if
    // the list ended there. The same request returns them a moment later, so ask again once.
    if (response.ok && nextFrom > 0 && response.value.examined === 0 && response.value.moreAvailable === false) {
      response = await fetchPage();
    }
    if (!response.ok) return response;
    const parsed = response.value;
    nextFrom += parsed.examined;
    hasMore = parsed.moreInPage || (parsed.examined > 0 && (parsed.moreAvailable ?? (parsed.total === undefined
      ? members !== undefined || parsed.examined >= pageSize : nextFrom < parsed.total)));
    // Substrate's Total is an estimate, often too high. On the last page the count is exact.
    const isLastPage = parsed.moreAvailable === false && !hasMore && (parsed.examined > 0 || nextFrom === 0);
    if (!members) total = isLastPage ? nextFrom : parsed.total;
    results.push(...parsed.results);
    if (!hasMore || results.length >= limit) break;
  }
  return ok({ results, ...(skippedItems > 0 && { skippedItems }), pagination: { from, size, returned: results.length, total, hasMore,
    nextFrom: hasMore ? nextFrom : undefined } });
}

async function searchMessagePage(query: string, token: string, from: number, size: number,
  options: { members?: Set<string>; limit: number }): Promise<Result<ReturnType<typeof parseSearchResults>>> {
  // Generate unique IDs for this request
  const cvid = crypto.randomUUID();
  const logicalId = crypto.randomUUID();

  const body = {
    entityRequests: [{
      entityType: 'Message',
      contentSources: ['Teams'],
      propertySet: 'Optimized',
      fields: [
        'Extension_SkypeSpaces_ConversationPost_Extension_FromSkypeInternalId_String',
        'Extension_SkypeSpaces_ConversationPost_Extension_ThreadType_String',
        'Extension_SkypeSpaces_ConversationPost_Extension_SkypeGroupId_String',
      ],
      query: {
        queryString: `${normalizeTeamsQuery(query)} AND NOT (isClientSoftDeleted:TRUE)`,
        displayQueryString: query,
      },
      from,
      size,
      // Top results come first on page 1 and then shift the pages after it, so
      // messages were repeated and others never returned. Ask for the list alone.
      topResultsCount: 0,
    }],
    QueryAlterationOptions: {
      EnableAlteration: true,
      EnableSuggestion: true,
      SupportedRecourseDisplayTypes: ['Suggestion'],
    },
    cvid,
    logicalId,
    scenario: {
      Dimensions: [
        { DimensionName: 'QueryType', DimensionValue: 'Messages' },
        { DimensionName: 'FormFactor', DimensionValue: 'general.web.reactSearch' },
      ],
      Name: 'powerbar',
    },
    timezone: Intl.DateTimeFormat().resolvedOptions().timeZone,
  };

  const response = await httpRequest<Record<string, unknown>>(
    SUBSTRATE_API.search,
    {
      method: 'POST',
      headers: getBearerHeaders(token),
      body: JSON.stringify(body),
    }
  );

  if (!response.ok) {
    return handleSubstrateError(response);
  }

  const data = response.value.data;
  const linkContext: LinkContext = {
    tenantId: getTenantId() ?? undefined,
    teamsBaseUrl: getTeamsBaseUrl(),
  };
  return ok(parseSearchResults(data.EntitySets as unknown[] | undefined, linkContext, options));
}

/**
 * Searches emails using the Substrate v2 query API.
 * 
 * Uses the same Substrate token as Teams message search — the
 * SubstrateSearch-Internal.ReadWrite scope covers both Teams and Exchange.
 * The key difference is entityType 'Message' with contentSources ['Exchange'].
 */
export async function searchEmails(
  query: string,
  options: { from?: number; size?: number; maxResults?: number } = {}
): Promise<Result<EmailSearchResultSet>> {
  const tokenResult = await requireSubstrateTokenAsync();
  if (!tokenResult.ok) {
    return tokenResult;
  }
  const token = tokenResult.value;

  const from = options.from ?? 0;
  // Fetch no more than the caller will see: items cut off after the fetch were
  // skipped by the next page.
  const size = Math.min(options.size ?? 25, options.maxResults ?? Infinity);

  const cvid = crypto.randomUUID();
  const logicalId = crypto.randomUUID();

  const body = {
    entityRequests: [{
      entityType: 'Message',
      contentSources: ['Exchange'],
      propertySet: 'Optimized',
      fields: [
        'Subject',
        'From',
        'ToRecipients',
        'CcRecipients',
        'DisplayTo',
        'DisplayCc',
        'DateTimeReceived',
        'DateTimeSent',
        'HasAttachments',
        'Importance',
        'IsRead',
        'Preview',
        'WebLink',
        'ConversationId',
        'FromAddress',
        'SenderSmtpAddress',
        'ItemRestId',
      ],
      query: {
        queryString: normalizeEmailQuery(query),
        displayQueryString: query,
      },
      from,
      size,
      // Top results come first on page 1 and then again in the date-sorted
      // list, so the same email showed up twice. Ask for the list alone.
      topResultsCount: 0,
    }],
    QueryAlterationOptions: {
      EnableAlteration: true,
      EnableSuggestion: true,
      SupportedRecourseDisplayTypes: ['Suggestion'],
    },
    cvid,
    logicalId,
    scenario: {
      Dimensions: [
        { DimensionName: 'QueryType', DimensionValue: 'Mail' },
        { DimensionName: 'FormFactor', DimensionValue: 'general.web.reactSearch' },
      ],
      Name: 'powerbar',
    },
    timezone: Intl.DateTimeFormat().resolvedOptions().timeZone,
  };

  const response = await httpRequest<Record<string, unknown>>(
    SUBSTRATE_API.search,
    {
      method: 'POST',
      headers: getBearerHeaders(token),
      body: JSON.stringify(body),
    }
  );

  if (!response.ok) {
    return handleSubstrateError(response);
  }

  const data = response.value.data;
  const entitySets = Array.isArray(data.EntitySets) ? data.EntitySets : undefined;
  const { results, total: estimatedTotal, filteredCount, examined, moreAvailable } = parseEmailSearchResults(entitySets);

  // Substrate's Total is only an estimate and is often too high. When it says
  // there is nothing more, this page has the last match, so the count is exact.
  const isLastPage = moreAvailable === false && (examined > 0 || from === 0);
  const total = isLastPage ? from + examined : estimatedTotal;

  const hasMore = moreAvailable ?? (total !== undefined
    ? from + size < total
    : examined >= size);

  return ok({
    results,
    filteredCount,
    pagination: {
      from,
      size,
      returned: results.length,
      total,
      hasMore,
      // Counts filtered calendar responses too, so the next page starts after them.
      nextFrom: hasMore ? from + examined : undefined,
    },
  });
}

/**
 * Searches for people by name or email.
 */
export async function searchPeople(
  query: string,
  limit: number = 10
): Promise<Result<PeopleSearchResult>> {
  const tokenResult = await requireSubstrateTokenAsync();
  if (!tokenResult.ok) {
    return tokenResult;
  }
  const token = tokenResult.value;

  const cvid = crypto.randomUUID();
  const logicalId = crypto.randomUUID();

  const body = {
    EntityRequests: [{
      Query: {
        QueryString: query,
        DisplayQueryString: query,
      },
      EntityType: 'People',
      Size: limit,
      Fields: [
        'Id',
        'MRI',
        'DisplayName',
        'EmailAddresses',
        'GivenName',
        'Surname',
        'JobTitle',
        'Department',
        'CompanyName',
      ],
    }],
    cvid,
    logicalId,
  };

  const response = await httpRequest<Record<string, unknown>>(
    SUBSTRATE_API.peopleSearch,
    {
      method: 'POST',
      headers: getBearerHeaders(token),
      body: JSON.stringify(body),
    }
  );

  if (!response.ok) {
    return handleSubstrateError(response);
  }

  const results = parsePeopleResults(response.value.data.Groups as unknown[] | undefined);

  return ok({
    results,
    returned: results.length,
  });
}

/**
 * Gets the user's frequently contacted people.
 */
export async function getFrequentContacts(
  limit: number = 50
): Promise<Result<PeopleSearchResult>> {
  const tokenResult = await requireSubstrateTokenAsync();
  if (!tokenResult.ok) {
    return tokenResult;
  }
  const token = tokenResult.value;

  const cvid = crypto.randomUUID();
  const logicalId = crypto.randomUUID();

  const body = {
    EntityRequests: [{
      Query: {
        QueryString: '',
        DisplayQueryString: '',
      },
      EntityType: 'People',
      Size: limit,
      Fields: [
        'Id',
        'MRI',
        'DisplayName',
        'EmailAddresses',
        'GivenName',
        'Surname',
        'JobTitle',
        'Department',
        'CompanyName',
      ],
    }],
    cvid,
    logicalId,
  };

  const response = await httpRequest<Record<string, unknown>>(
    SUBSTRATE_API.frequentContacts,
    {
      method: 'POST',
      headers: getBearerHeaders(token),
      body: JSON.stringify(body),
    }
  );

  if (!response.ok) {
    return handleSubstrateError(response);
  }

  const contacts = parsePeopleResults(response.value.data.Groups as unknown[] | undefined);

  return ok({
    results: contacts,
    returned: contacts.length,
  });
}

/** Chat search result. */
export interface ChatSearchResultSet {
  results: ChatSearchResult[];
  returned: number;
  /** Results whose name equals the query (ignoring case and extra spaces). */
  exactMatches: number;
}

/**
 * Searches the user's chats by name using the Substrate suggestions API: the
 * same call the Teams search box makes. Unlike teams_list_chats, which reads only
 * the first page of a paged conversation list, this finds a chat wherever it sits in that list.
 *
 * This is a typeahead API, so near matches can appear next to exact ones;
 * `exactMatch` on each result tells them apart.
 *
 * @param query - Chat name to search for
 * @param limit - Maximum number of results (default: 10, max: 50)
 */
export async function searchChats(
  query: string,
  limit: number = 10
): Promise<Result<ChatSearchResultSet>> {
  const tokenResult = await requireSubstrateTokenAsync();
  if (!tokenResult.ok) {
    return tokenResult;
  }

  const body = {
    EntityRequests: [{
      Query: {
        QueryString: query,
        DisplayQueryString: query,
      },
      EntityType: 'Chat',
      Size: Math.min(limit, 50),
    }],
    cvid: crypto.randomUUID(),
    logicalId: crypto.randomUUID(),
  };

  const response = await httpRequest<Record<string, unknown>>(
    SUBSTRATE_API.chatSearch,
    {
      method: 'POST',
      headers: getBearerHeaders(tokenResult.value),
      body: JSON.stringify(body),
    }
  );

  if (!response.ok) {
    return handleSubstrateError(response);
  }

  const data = response.value.data as Record<string, unknown> | undefined;
  const results = parseChatResults(data?.Groups as unknown[] | undefined, query).slice(0, limit);

  return ok({
    results,
    returned: results.length,
    exactMatches: results.filter(r => r.exactMatch).length,
  });
}

/** Channel search result. */
export interface ChannelSearchResultSet {
  results: ChannelSearchResult[];
  returned: number;
}

/**
 * Searches for Teams channels by name using both:
 * 1. User's own teams/channels (Teams List API) - reliable, shows membership
 * 2. Organisation-wide discovery (Substrate suggestions) - broader but less reliable
 * 
 * Results are merged and deduplicated, with membership status indicated.
 * 
 * @param query - Channel name to search for
 * @param limit - Maximum number of results (default: 10, max: 50)
 */
export async function searchChannels(
  query: string,
  limit: number = 10
): Promise<Result<ChannelSearchResultSet>> {
  const tokenResult = await requireSubstrateTokenAsync();
  if (!tokenResult.ok) {
    return tokenResult;
  }
  const token = tokenResult.value;

  // Run both searches in parallel
  const [orgSearchResult, myTeamsResult] = await Promise.all([
    searchChannelsOrgWide(query, limit, token),
    getMyTeamsAndChannels(),
  ]);

  // Build a map of channel IDs the user is a member of
  const memberChannelIds = new Set<string>();
  const myChannelsMatching: ChannelSearchResult[] = [];

  if (myTeamsResult.ok) {
    // Filter the user's channels by the query and collect matching ones
    const matching = filterChannelsByName(myTeamsResult.value.teams, query);
    for (const channel of matching) {
      memberChannelIds.add(channel.channelId);
      myChannelsMatching.push(channel);
    }
    
    // Also add all channel IDs to the set for membership lookup
    for (const team of myTeamsResult.value.teams) {
      for (const channel of team.channels) {
        memberChannelIds.add(channel.channelId);
      }
    }
  }

  // Process org-wide results, marking membership status
  const orgChannels: ChannelSearchResult[] = [];
  if (orgSearchResult.ok) {
    for (const channel of orgSearchResult.value) {
      // Mark whether user is a member
      channel.isMember = memberChannelIds.has(channel.channelId);
      orgChannels.push(channel);
    }
  }

  // Merge results: start with user's matching channels (definitely accessible),
  // then add org-wide results that aren't duplicates
  const seenIds = new Set<string>();
  const merged: ChannelSearchResult[] = [];

  // First add channels from user's teams (reliable, known accessible)
  for (const channel of myChannelsMatching) {
    if (!seenIds.has(channel.channelId)) {
      seenIds.add(channel.channelId);
      merged.push(channel);
    }
  }

  // Then add org-wide results that aren't duplicates
  for (const channel of orgChannels) {
    if (!seenIds.has(channel.channelId)) {
      seenIds.add(channel.channelId);
      merged.push(channel);
    }
  }

  // Apply limit
  const limited = merged.slice(0, limit);

  return ok({
    results: limited,
    returned: limited.length,
  });
}

/**
 * Internal: Searches for channels org-wide using the Substrate suggestions API.
 * 
 * This is a typeahead/autocomplete API, so matching behaviour may be inconsistent
 * for multi-word queries. Used as a supplement to the user's own teams list.
 */
async function searchChannelsOrgWide(
  query: string,
  limit: number,
  token: string
): Promise<Result<ChannelSearchResult[]>> {
  const cvid = crypto.randomUUID();
  const logicalId = crypto.randomUUID();

  const body = {
    EntityRequests: [{
      Query: {
        QueryString: query,
        DisplayQueryString: query,
      },
      EntityType: 'TeamsChannel',
      Size: Math.min(limit, 50),
    }],
    cvid,
    logicalId,
  };

  const response = await httpRequest<Record<string, unknown>>(
    SUBSTRATE_API.channelSearch,
    {
      method: 'POST',
      headers: getBearerHeaders(token),
      body: JSON.stringify(body),
    }
  );

  if (!response.ok) {
    return handleSubstrateError(response);
  }

  const data = response.value.data as Record<string, unknown> | undefined;
  const results = parseChannelResults(data?.Groups as unknown[] | undefined);

  // Mark all org-wide results as isMember: false initially
  // (caller will update based on actual membership)
  for (const result of results) {
    result.isMember = false;
  }

  return ok(results);
}
