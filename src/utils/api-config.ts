/**
 * API endpoint configuration and header utilities.
 *
 * Centralises all API URLs and common request headers.
 *
 * Region and base URLs are extracted from the user's session via DISCOVER-REGION-GTM,
 * supporting different Teams environments (commercial, GCC, GCC-High, etc.).
 */

import { NOTIFICATIONS_ID } from '../constants.js';

// ─────────────────────────────────────────────────────────────────────────────
// Default URLs (fallbacks when session config unavailable)
// ─────────────────────────────────────────────────────────────────────────────

/** Default Teams base URL (commercial cloud). */
export const DEFAULT_TEAMS_BASE_URL = 'https://teams.microsoft.com';

/** Default Substrate base URL (commercial cloud). */
export const DEFAULT_SUBSTRATE_BASE_URL = 'https://substrate.office.com';

/**
 * EDU Assignments API base URL.
 *
 * The Teams Assignments tab is an embedded web app served from this host; its
 * data is backed by OneNote EDU. Hardcoded like the Substrate URL — no session
 * config source has been found for it. May need to become configurable if
 * government-cloud (GCC/GCC-High/DoD) users report issues.
 */
export const DEFAULT_ASSIGNMENTS_BASE_URL = 'https://assignments.edu.cloud.microsoft';

// ─────────────────────────────────────────────────────────────────────────────
// Substrate API
// ─────────────────────────────────────────────────────────────────────────────

/**
 * Substrate API endpoints.
 *
 * Note: Substrate URLs may differ for GCC/GCC-High tenants. The base URL is
 * hardcoded to substrate.office.com as we haven't found a config source for it.
 * If issues are reported from government cloud users, we may need to add config.
 */
export const SUBSTRATE_API = {
  /** Full-text message search. */
  search: `${DEFAULT_SUBSTRATE_BASE_URL}/searchservice/api/v2/query`,

  /** People and message typeahead suggestions. */
  suggestions: `${DEFAULT_SUBSTRATE_BASE_URL}/search/api/v1/suggestions`,

  /** Frequent contacts list. */
  frequentContacts: `${DEFAULT_SUBSTRATE_BASE_URL}/search/api/v1/suggestions?scenario=peoplecache`,

  /** People search. */
  peopleSearch: `${DEFAULT_SUBSTRATE_BASE_URL}/search/api/v1/suggestions?scenario=powerbar`,

  /** Channel search (org-wide, not just user's teams). */
  channelSearch: `${DEFAULT_SUBSTRATE_BASE_URL}/search/api/v1/suggestions?scenario=powerbar&setflight=TurnOffMPLSuppressionTeams,EnableTeamsChannelDomainPowerbar&domain=TeamsChannel`,

  /** Chat search by chat name, regardless of its age or recent activity. */
  chatSearch: `${DEFAULT_SUBSTRATE_BASE_URL}/search/api/v1/suggestions?scenario=powerbar`,
} as const;

// ─────────────────────────────────────────────────────────────────────────────
// Chatsvc API
// ─────────────────────────────────────────────────────────────────────────────

/**
 * Chat service API endpoint builders.
 *
 * All functions accept an optional `baseUrl` parameter to support different
 * Teams environments. If not provided, uses DEFAULT_TEAMS_BASE_URL.
 */
export const CHATSVC_API = {
  /**
   * Get messages URL for a conversation.
   *
   * For thread replies in channels, provide replyToMessageId to append
   * `;messageid={id}` to the conversation path. This tells Teams the message
   * is a reply to an existing thread rather than a new top-level post.
   */
  messages: (region: string, conversationId: string, replyToMessageId?: string, baseUrl = DEFAULT_TEAMS_BASE_URL) => {
    const conversationPath = replyToMessageId
      ? `${conversationId};messageid=${replyToMessageId}`
      : conversationId;
    return `${baseUrl}/api/chatsvc/${region}/v1/users/ME/conversations/${encodeURIComponent(conversationPath)}/messages`;
  },

  /** Get conversation metadata URL. */
  conversation: (region: string, conversationId: string, baseUrl = DEFAULT_TEAMS_BASE_URL) =>
    `${baseUrl}/api/chatsvc/${region}/v1/users/ME/conversations/${encodeURIComponent(conversationId)}`,

  /** Save/unsave message metadata URL. */
  messageMetadata: (region: string, conversationId: string, messageId: string, baseUrl = DEFAULT_TEAMS_BASE_URL) =>
    `${baseUrl}/api/chatsvc/${region}/v1/users/ME/conversations/${encodeURIComponent(conversationId)}/rcmetadata/${messageId}`,

  /** Edit a specific message URL. */
  editMessage: (region: string, conversationId: string, messageId: string, baseUrl = DEFAULT_TEAMS_BASE_URL) =>
    `${baseUrl}/api/chatsvc/${region}/v1/users/ME/conversations/${encodeURIComponent(conversationId)}/messages/${messageId}`,

  /** Delete a specific message URL (soft delete). */
  deleteMessage: (region: string, conversationId: string, messageId: string, baseUrl = DEFAULT_TEAMS_BASE_URL) =>
    `${baseUrl}/api/chatsvc/${region}/v1/users/ME/conversations/${encodeURIComponent(conversationId)}/messages/${messageId}?behavior=softDelete`,

  /** Get consumption horizons (read receipts) for a thread. */
  consumptionHorizons: (region: string, threadId: string, baseUrl = DEFAULT_TEAMS_BASE_URL) =>
    `${baseUrl}/api/chatsvc/${region}/v1/threads/${encodeURIComponent(threadId)}/consumptionhorizons`,

  /** Update consumption horizon (mark as read) for a conversation. */
  updateConsumptionHorizon: (region: string, conversationId: string, baseUrl = DEFAULT_TEAMS_BASE_URL) =>
    `${baseUrl}/api/chatsvc/${region}/v1/users/ME/conversations/${encodeURIComponent(conversationId)}/properties?name=consumptionhorizon`,

  /** Activity feed (notifications) messages. */
  activityFeed: (region: string, baseUrl = DEFAULT_TEAMS_BASE_URL) =>
    `${baseUrl}/api/chatsvc/${region}/v1/users/ME/conversations/${encodeURIComponent(NOTIFICATIONS_ID)}/messages`,

  /** Message emotions (reactions) URL. */
  messageEmotions: (region: string, conversationId: string, messageId: string, baseUrl = DEFAULT_TEAMS_BASE_URL) =>
    `${baseUrl}/api/chatsvc/${region}/v1/users/ME/conversations/${encodeURIComponent(conversationId)}/messages/${messageId}/properties?name=emotions`,

  /** Create a new thread (group chat). */
  createThread: (region: string, baseUrl = DEFAULT_TEAMS_BASE_URL) =>
    `${baseUrl}/api/chatsvc/${region}/v1/threads`,

  /** Get a single message by ID. */
  singleMessage: (region: string, conversationId: string, messageId: string, baseUrl = DEFAULT_TEAMS_BASE_URL) =>
    `${baseUrl}/api/chatsvc/${region}/v1/users/ME/conversations/${encodeURIComponent(conversationId)}/messages/${messageId}`,

  /** List all recent conversations with inline properties. */
  conversations: (region: string, baseUrl = DEFAULT_TEAMS_BASE_URL) =>
    `${baseUrl}/api/chatsvc/${region}/v1/users/ME/conversations?view=msnp24Equivalent&pageSize=200`,

  /** Thread roster and properties (members with their MRIs). */
  thread: (region: string, threadId: string, baseUrl = DEFAULT_TEAMS_BASE_URL) =>
    `${baseUrl}/api/chatsvc/${region}/v1/threads/${encodeURIComponent(threadId)}?view=msnp24Equivalent`,

  /** Create a scheduled draft (future-dated message). */
  drafts: (region: string, baseUrl = DEFAULT_TEAMS_BASE_URL) =>
    `${baseUrl}/api/chatsvc/${region}/v1/users/ME/drafts`,
} as const;

// ─────────────────────────────────────────────────────────────────────────────
// Calendar API
// ─────────────────────────────────────────────────────────────────────────────

/**
 * Calendar/Meeting API endpoints.
 *
 * The mt/part endpoints use partitioned regions (e.g., amer-02, emea-03).
 * Some tenants use non-partitioned URLs (e.g., /api/mt/emea).
 * The correct format is extracted from the user's session via DISCOVER-REGION-GTM.
 */
export const CALENDAR_API = {
  /**
   * Get calendar view (meetings) for a date range.
   *
   * Uses OData-style query parameters for filtering and pagination.
   *
   * @param regionPartition - The full region-partition (e.g., "amer-02") or just region (e.g., "emea")
   * @param hasPartition - Whether the tenant uses partitioned URLs
   * @param baseUrl - Teams base URL (from config or default)
   */
  calendarView: (regionPartition: string, hasPartition: boolean, baseUrl = DEFAULT_TEAMS_BASE_URL) =>
    hasPartition
      ? `${baseUrl}/api/mt/part/${regionPartition}/v2.1/me/calendars/calendarView`
      : `${baseUrl}/api/mt/${regionPartition}/v2.1/me/calendars/calendarView`,
} as const;

// ─────────────────────────────────────────────────────────────────────────────
// MiddleTier (MT) API
// ─────────────────────────────────────────────────────────────────────────────

/**
 * MiddleTier API endpoints (mt/part pattern).
 *
 * Uses the same partitioned region pattern as Calendar and Tags APIs.
 * The correct URL format is extracted from DISCOVER-REGION-GTM in session config.
 */
export const MT_API = {
  /** Batch resolve MRIs to user profiles (fetchShortProfile). */
  fetchShortProfile: (regionPartition: string, hasPartition: boolean, baseUrl = DEFAULT_TEAMS_BASE_URL) =>
    hasPartition
      ? `${baseUrl}/api/mt/part/${regionPartition}/beta/users/fetchShortProfile?isMailAddress=false&enableGuest=true&skypeTeamsInfo=true`
      : `${baseUrl}/api/mt/${regionPartition}/beta/users/fetchShortProfile?isMailAddress=false&enableGuest=true&skypeTeamsInfo=true`,
} as const;

// ─────────────────────────────────────────────────────────────────────────────
// Tags API
// ─────────────────────────────────────────────────────────────────────────────

/**
 * Team tags API endpoints (middleTier).
 *
 * Uses the same mt/part partitioned region pattern as Calendar.
 */
export const TAGS_API = {
  /** List tags for a team. */
  teamTags: (regionPartition: string, hasPartition: boolean, teamId: string, baseUrl = DEFAULT_TEAMS_BASE_URL) =>
    hasPartition
      ? `${baseUrl}/api/mt/part/${regionPartition}/beta/teams/${encodeURIComponent(teamId)}/tags`
      : `${baseUrl}/api/mt/${regionPartition}/beta/teams/${encodeURIComponent(teamId)}/tags`,
} as const;

// ─────────────────────────────────────────────────────────────────────────────
// CSA API
// ─────────────────────────────────────────────────────────────────────────────

/** CSA (Chat Service Aggregator) API endpoints. */
export const CSA_API = {
  /** Conversation folders (favourites) URL. */
  conversationFolders: (region: string, baseUrl = DEFAULT_TEAMS_BASE_URL, folderId?: string) =>
    `${baseUrl}/api/csa/${region}/api/v1/teams/users/me/conversationFolders${folderId ? `/${encodeURIComponent(folderId)}` : ''}?supportsAdditionalSystemGeneratedFolders=true&supportsSliceItems=true`,

  /** Teams list (all teams/channels user is a member of). */
  teamsList: (region: string, baseUrl = DEFAULT_TEAMS_BASE_URL) =>
    `${baseUrl}/api/csa/${region}/api/v3/teams/users/me?isPrefetch=false&enableMembershipSummary=true`,

  /** Custom emoji metadata. */
  customEmojis: (region: string, baseUrl = DEFAULT_TEAMS_BASE_URL) =>
    `${baseUrl}/api/csa/${region}/api/v1/customemoji/metadata`,
} as const;

// ─────────────────────────────────────────────────────────────────────────────
// EDU Assignments API
// ─────────────────────────────────────────────────────────────────────────────

/**
 * EDU Assignments API endpoint builders (assignments.edu.cloud.microsoft).
 *
 * Not region-partitioned — a single global host. The API is OData v4 and mirrors
 * the Microsoft Graph `education` data model. Paths verified against a captured
 * Teams web session; submission actions (submit/unsubmit) follow Graph education
 * parity and share the assignment/submission path shape confirmed in the capture.
 */
export const ASSIGNMENTS_API = {
  /** All of the signed-in user's assignments across classes (student "work" view). */
  myWork: (baseUrl = DEFAULT_ASSIGNMENTS_BASE_URL) =>
    `${baseUrl}/api/v1.0/edu/me/work`,

  /** A single assignment's full detail within a class. */
  assignment: (classId: string, assignmentId: string, baseUrl = DEFAULT_ASSIGNMENTS_BASE_URL) =>
    `${baseUrl}/api/v1.0/edu/classes/${encodeURIComponent(classId)}/assignments/${encodeURIComponent(assignmentId)}`,

  /** Submissions visible to the caller (a student sees only their own). */
  submissions: (classId: string, assignmentId: string, baseUrl = DEFAULT_ASSIGNMENTS_BASE_URL) =>
    `${baseUrl}/api/v1.0/edu/classes/${encodeURIComponent(classId)}/assignments/${encodeURIComponent(assignmentId)}/submissions`,

  /** Read one submission to verify an action. */
  submission: (classId: string, assignmentId: string, submissionId: string, baseUrl = DEFAULT_ASSIGNMENTS_BASE_URL) =>
    `${baseUrl}/api/v1.0/edu/classes/${encodeURIComponent(classId)}/assignments/${encodeURIComponent(assignmentId)}/submissions/${encodeURIComponent(submissionId)}`,

  /** Mark a submission as viewed by the student (PATCH). */
  submissionView: (classId: string, assignmentId: string, submissionId: string, baseUrl = DEFAULT_ASSIGNMENTS_BASE_URL) =>
    `${baseUrl}/api/v1.0/edu/classes/${encodeURIComponent(classId)}/assignments/${encodeURIComponent(assignmentId)}/submissions/${encodeURIComponent(submissionId)}/view`,

  /** Turn in (submit) a submission (POST). */
  submissionSubmit: (classId: string, assignmentId: string, submissionId: string, baseUrl = DEFAULT_ASSIGNMENTS_BASE_URL) =>
    `${baseUrl}/api/v1.0/edu/classes/${encodeURIComponent(classId)}/assignments/${encodeURIComponent(assignmentId)}/submissions/${encodeURIComponent(submissionId)}/submit`,

  /** Undo turn-in (unsubmit) a submission (POST). */
  submissionUnsubmit: (classId: string, assignmentId: string, submissionId: string, baseUrl = DEFAULT_ASSIGNMENTS_BASE_URL) =>
    `${baseUrl}/api/v1.0/edu/classes/${encodeURIComponent(classId)}/assignments/${encodeURIComponent(assignmentId)}/submissions/${encodeURIComponent(submissionId)}/unsubmit`,
} as const;

// ─────────────────────────────────────────────────────────────────────────────
// Microsoft Graph API
// ─────────────────────────────────────────────────────────────────────────────

/** Microsoft Graph v1.0 base URL. */
const GRAPH_BASE_URL = 'https://graph.microsoft.com/v1.0';

/** Microsoft Graph endpoints (mail, OneDrive). Uses the Teams client's own Graph token. */
export const GRAPH_API = {
  /** Events in the signed-in user's calendar. */
  events: `${GRAPH_BASE_URL}/me/events`,

  /** A single message in the signed-in user's mailbox. */
  message: (id: string) =>
    `https://graph.microsoft.com/v1.0/me/messages/${encodeURIComponent(id)}`,

  /** Free/busy times and working hours of other people. */
  schedule: `${GRAPH_BASE_URL}/me/calendar/getSchedule`,

  /** Automatic replies of other people (what Outlook shows before you send). */
  mailTips: `${GRAPH_BASE_URL}/me/getMailTips`,

  /** Simple upload (PUT content) of a file into a folder of the user's OneDrive root. */
  driveUploadContent: (folder: string, fileName: string) =>
    `${GRAPH_BASE_URL}/me/drive/root:/${encodeURIComponent(folder)}/${encodeURIComponent(fileName)}:/content`,

  /** Create a resumable upload session for a file into a folder of the user's OneDrive root. */
  driveCreateUploadSession: (folder: string, fileName: string) =>
    `${GRAPH_BASE_URL}/me/drive/root:/${encodeURIComponent(folder)}/${encodeURIComponent(fileName)}:/createUploadSession`,

  /** A drive item in the user's OneDrive. */
  driveItem: (itemId: string) =>
    `${GRAPH_BASE_URL}/me/drive/items/${encodeURIComponent(itemId)}`,

  /** Grant permissions on a drive item in the user's OneDrive. */
  driveItemInvite: (itemId: string) =>
    `${GRAPH_BASE_URL}/me/drive/items/${encodeURIComponent(itemId)}/invite`,

  /** An event in the signed-in user's calendar. */
  event: (eventId: string) =>
    `${GRAPH_BASE_URL}/me/events/${encodeURIComponent(eventId)}`,

  /** Answer a meeting invite: accept, tentativelyAccept or decline. */
  eventResponse: (eventId: string, action: 'accept' | 'tentativelyAccept' | 'decline') =>
    `${GRAPH_BASE_URL}/me/events/${encodeURIComponent(eventId)}/${action}`,
} as const;

// ─────────────────────────────────────────────────────────────────────────────
// Request Headers
// ─────────────────────────────────────────────────────────────────────────────

/** Common request headers for Teams API calls. */
export function getTeamsHeaders(baseUrl = DEFAULT_TEAMS_BASE_URL): Record<string, string> {
  return {
    'Content-Type': 'application/json',
    'Accept': 'application/json',
    'Origin': baseUrl,
    'Referer': `${baseUrl}/`,
  };
}

/** Headers for Bearer token authentication. */
export function getBearerHeaders(token: string, baseUrl = DEFAULT_TEAMS_BASE_URL): Record<string, string> {
  return {
    ...getTeamsHeaders(baseUrl),
    'Authorization': `Bearer ${token}`,
  };
}

/**
 * Headers for the EDU Assignments API.
 *
 * Bearer token plus the `MS-Int-AppID: assignments-ui` header the service
 * expects from the Assignments web client.
 */
export function getAssignmentsHeaders(token: string): Record<string, string> {
  return {
    'Authorization': `Bearer ${token}`,
    'Accept': 'application/json',
    'Content-Type': 'application/json',
    'MS-Int-AppID': 'assignments-ui',
  };
}

/** Headers for Skype token + Bearer authentication. */
export function getSkypeAuthHeaders(skypeToken: string, authToken: string, baseUrl = DEFAULT_TEAMS_BASE_URL): Record<string, string> {
  return {
    ...getTeamsHeaders(baseUrl),
    'Authentication': `skypetoken=${skypeToken}`,
    'Authorization': `Bearer ${authToken}`,
  };
}

/** Headers for CSA API (Skype token + CSA Bearer). */
export function getCsaHeaders(skypeToken: string, csaToken: string, baseUrl = DEFAULT_TEAMS_BASE_URL): Record<string, string> {
  return {
    ...getTeamsHeaders(baseUrl),
    'Authentication': `skypetoken=${skypeToken}`,
    'Authorization': `Bearer ${csaToken}`,
  };
}

/** Client version header for messaging API. */
export function getMessagingHeaders(skypeToken: string, authToken: string, baseUrl = DEFAULT_TEAMS_BASE_URL): Record<string, string> {
  return {
    ...getSkypeAuthHeaders(skypeToken, authToken, baseUrl),
    'X-Ms-Client-Version': '1415/1.0.0.2025010401',
  };
}
