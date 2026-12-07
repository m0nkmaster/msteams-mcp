/**
 * Chat Service API - Activity feed operations.
 * 
 * Fetches the user's activity feed (mentions, reactions, replies, notifications).
 */

import { httpRequest } from '../utils/http.js';
import { CHATSVC_API, getSkypeAuthHeaders } from '../utils/api-config.js';
import { type Result, ok } from '../types/result.js';
import { requireMessageAuthWithConfig, getTeamsBaseUrl, getTenantId } from '../utils/auth-guards.js';
import { stripHtml, extractLinks, buildMessageLink, extractActivityTimestamp, type ExtractedLink } from '../utils/parsers.js';
import { DEFAULT_ACTIVITY_LIMIT, VIRTUAL_CONVERSATION_PREFIX } from '../constants.js';
import type { RawChatsvcMessage } from '../types/api-responses.js';

// ─────────────────────────────────────────────────────────────────────────────
// Types
// ─────────────────────────────────────────────────────────────────────────────

/** Type of activity item. */
export type ActivityType = 'mention' | 'reaction' | 'reply' | 'message' | 'unknown';

/** An activity item from the notifications feed. */
export interface ActivityItem {
  /** Activity ID in the feed. */
  id: string;
  /** Type of activity (mention, reaction, reply, etc.). */
  type: ActivityType;
  /** Teams' own activity type, e.g. "mentionInChat", "reactionInChat", "msGraph". */
  activityType?: string;
  /** Teams' own subtype: the emoji key for a reaction, "everyone" for an @everyone mention. */
  activitySubtype?: string;
  /**
   * Activity content (HTML stripped). When the feed item has no content of its own,
   * Teams' preview of the source message (for a reaction, the message reacted to).
   */
  content: string;
  /** Raw content type from API. */
  contentType: string;
  /** Who did it: the author of a mention or reply, or the person who reacted. */
  sender: {
    mri: string;
    displayName?: string;
  };
  /** When the activity occurred. */
  timestamp: string;
  /** The source conversation ID (where the activity happened). */
  conversationId?: string;
  /** ID of the message the activity is about, in conversationId (use with teams_get_message). */
  messageId?: string;
  /** The conversation/thread topic name. */
  topic?: string;
  /** Direct link to the activity in Teams. */
  activityLink?: string;
  /** Links extracted from content. */
  links?: ExtractedLink[];
}

/** Result of fetching the activity feed. */
export interface GetActivityResult {
  /** Activity items (newest first). */
  activities: ActivityItem[];
  /** Sync state for incremental polling. */
  syncState?: string;
}

// ─────────────────────────────────────────────────────────────────────────────
// Internal Helpers
// ─────────────────────────────────────────────────────────────────────────────

/** What Teams says about a feed item in `properties.activity`. */
interface ActivityDetails {
  activityType?: string;
  activitySubtype?: string;
  sourceThreadId?: string;
  sourceMessageId?: string;
  sourceReplyChainId?: string;
  sourceUserId?: string;
  sourceUserImDisplayName?: string;
  sourceThreadTopic?: string;
  messagePreview?: string;
}

/** Reads `properties.activity`, keeping only non-empty strings (IDs come as numbers). */
function readActivityDetails(value: unknown): ActivityDetails {
  const raw = (value && typeof value === 'object' ? value : {}) as Record<string, unknown>;
  const text = (v: unknown): string | undefined =>
    typeof v === 'string' ? v || undefined : typeof v === 'number' ? String(v) : undefined;
  return {
    activityType: text(raw.activityType),
    activitySubtype: text(raw.activitySubtype),
    sourceThreadId: text(raw.sourceThreadId),
    sourceMessageId: text(raw.sourceMessageId),
    sourceReplyChainId: text(raw.sourceReplyChainId),
    sourceUserId: text(raw.sourceUserId),
    sourceUserImDisplayName: text(raw.sourceUserImDisplayName),
    sourceThreadTopic: text(raw.sourceThreadTopic),
    messagePreview: text(raw.messagePreview),
  };
}

/**
 * Determines the activity type. Teams' own activityType wins when present
 * ("mentionInChat", "reactionInChat", ...): reactions and @everyone mentions
 * have no content to detect them from.
 */
function detectActivityType(msg: Record<string, unknown>, activityType?: string): ActivityType {
  if (activityType) {
    const lower = activityType.toLowerCase();
    if (lower.includes('mention')) return 'mention';
    if (lower.includes('reaction')) return 'reaction';
    if (lower.includes('reply')) return 'reply';
    return 'unknown';
  }

  const content = msg.content as string || '';
  const messageType = msg.messagetype as string || '';
  
  // Check for @mention
  if (content.includes('itemtype="http://schema.skype.com/Mention"') ||
      content.includes('itemscope itemtype="http://schema.skype.com/Mention"')) {
    return 'mention';
  }
  
  // Check for reaction-related message types
  if (messageType.toLowerCase().includes('reaction')) {
    return 'reaction';
  }
  
  // Check for thread/reply indicators
  if (msg.threadtopic || msg.parentMessageId) {
    return 'reply';
  }
  
  // Standard message
  if (messageType.includes('RichText') || messageType.includes('Text')) {
    return 'message';
  }
  
  return 'unknown';
}

/**
 * Parses one raw feed item, or returns null for control/system items.
 *
 * Feed items for reactions, @everyone mentions and calendar updates have
 * empty content and display name, and a `from` that is a contacts URL. The
 * details live in `properties.activity`: who did it, the source conversation
 * and message, and a preview, so those are preferred when present.
 */
export function parseActivityItem(msg: RawChatsvcMessage): ActivityItem | null {
  // Skip control/system messages that aren't relevant
  const messageType = msg.messagetype;
  if (!messageType || 
      messageType.startsWith('Control/') || 
      messageType === 'ThreadActivity/AddMember' ||
      messageType === 'ThreadActivity/DeleteMember') {
    return null;
  }

  const id = msg.id || msg.originalarrivaltime;
  if (!id) return null;

  // Safely extract timestamp - returns null if no valid timestamp found
  const timestamp = extractActivityTimestamp(msg);
  if (!timestamp) return null;

  const activity = readActivityDetails(msg.properties?.activity);
  const content = msg.content || '';
  const contentType = msg.messagetype || 'Text';

  // Source conversation: Teams names it in properties.activity. Otherwise prefer
  // clumpId over a virtual conversationid like "48:notifications", which
  // doesn't work for deep links.
  const rawConversationId = msg.conversationid || msg.conversationId;
  const isVirtualConversation = rawConversationId?.startsWith(VIRTUAL_CONVERSATION_PREFIX);
  const conversationId = activity.sourceThreadId
    ?? ((isVirtualConversation && msg.clumpId) ? msg.clumpId : rawConversationId);
  // A message ID only means something next to the thread it belongs to
  const messageId = activity.sourceThreadId ? activity.sourceMessageId : undefined;

  const topic = msg.threadtopic || msg.topic || activity.sourceThreadTopic;

  // Link to the source message when known. Only real conversations (19:...)
  // make working deep links; not 48:notifications or clump IDs.
  const linkMessageId = messageId ?? id;
  let activityLink: string | undefined;
  if (conversationId?.startsWith('19:') && /^\d+$/.test(linkMessageId)) {
    const parentMessageId = activity.sourceReplyChainId && activity.sourceReplyChainId !== linkMessageId
      ? activity.sourceReplyChainId
      : undefined;
    activityLink = buildMessageLink({
      conversationId,
      messageId: linkMessageId,
      tenantId: getTenantId() ?? undefined,
      parentMessageId,
      teamsBaseUrl: getTeamsBaseUrl(),
    });
  }

  // Extract links before stripping HTML
  const links = extractLinks(content);

  return {
    id,
    type: detectActivityType(msg, activity.activityType),
    activityType: activity.activityType,
    activitySubtype: activity.activitySubtype,
    content: stripHtml(content) || stripHtml(activity.messagePreview ?? ''),
    contentType,
    sender: {
      mri: activity.sourceUserId ?? msg.from ?? '',
      displayName: activity.sourceUserImDisplayName || msg.imdisplayname || msg.displayName || undefined,
    },
    timestamp,
    conversationId,
    messageId,
    topic,
    activityLink,
    links: links.length > 0 ? links : undefined,
  };
}

// ─────────────────────────────────────────────────────────────────────────────
// API Functions
// ─────────────────────────────────────────────────────────────────────────────

/**
 * Gets the activity feed (notifications) for the current user.
 * Includes mentions, reactions, replies, and other notifications.
 * 
 * @param options.limit - Maximum items to return (default: 50, max: 200)
 * @param options.syncState - Pagination token from previous response for next page
 */
export async function getActivityFeed(
  options: { limit?: number; syncState?: string } = {}
): Promise<Result<GetActivityResult>> {
  const authResult = requireMessageAuthWithConfig();
  if (!authResult.ok) {
    return authResult;
  }
  const { auth, region, baseUrl } = authResult.value;
  const limit = options.limit ?? DEFAULT_ACTIVITY_LIMIT;

  let url = CHATSVC_API.activityFeed(region, baseUrl);
  url += `?view=msnp24Equivalent&pageSize=${limit}`;
  if (options.syncState) {
    url += `&syncState=${encodeURIComponent(options.syncState)}`;
  }

  const response = await httpRequest<{
    messages?: unknown[];
    syncState?: string;
    _metadata?: { syncState?: string };
  }>(
    url,
    {
      method: 'GET',
      headers: getSkypeAuthHeaders(auth.skypeToken, auth.authToken, baseUrl),
    }
  );

  if (!response.ok) {
    return response;
  }

  const rawMessages = response.value.data.messages;
  // syncState is in _metadata as a full URL — extract just the token
  const metadata = response.value.data._metadata;
  let syncState: string | undefined;
  if (metadata?.syncState) {
    try {
      syncState = new URL(metadata.syncState).searchParams.get('syncState') ?? undefined;
    } catch {
      syncState = metadata.syncState;
    }
  }
  
  if (!Array.isArray(rawMessages)) {
    return ok({
      activities: [],
      syncState,
    });
  }

  const activities = rawMessages
    .map(raw => parseActivityItem(raw as RawChatsvcMessage))
    .filter((item): item is ActivityItem => item !== null);

  // Sort by timestamp (newest first for activity feed)
  activities.sort((a, b) => new Date(b.timestamp).getTime() - new Date(a.timestamp).getTime());

  return ok({
    activities,
    syncState,
  });
}
