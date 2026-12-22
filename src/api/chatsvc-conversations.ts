/**
 * Chat Service API - Conversation list.
 *
 * Lists the user's recent conversations (1:1 chats, group chats, meetings and
 * channels) with a last-message preview, via the chatsvc conversations endpoint.
 */

import { httpRequest } from '../utils/http.js';
import { CHATSVC_API, getSkypeAuthHeaders } from '../utils/api-config.js';
import { type Result, ok } from '../types/result.js';
import { requireMessageAuthWithConfig } from '../utils/auth-guards.js';
import { describeSystemEvent, parseSystemMessage, stripHtml } from '../utils/parsers.js';
import { cursorFromBackwardLink, extractOneOnOneMemberIds, getRoster } from './chatsvc-messaging.js';
import { resolveNames } from './profile-api.js';
import { getMyTeamsAndChannels } from './csa-api.js';
import { forEachWithConcurrency } from './chatsvc-common.js';
import { CHATSVC_FETCH_CONCURRENCY, DEFAULT_THREAD_LIMIT, MRI_BOT_PREFIX, MRI_ORGID_PREFIX } from '../constants.js';

/** Maximum length of a last-message preview before truncation. */
const PREVIEW_MAX_LENGTH = 120;

/** Member names a display name lists before the rest become a count. */
const DISPLAY_NAME_MEMBERS = 3;

/** Conversation type, from chatsvc's thread properties or the conversation ID. */
export type ChatType = 'channel' | 'meeting' | 'group' | 'oneOnOne' | 'chat';

/** A summarised conversation as returned by the chat list. */
export interface ChatSummary {
  conversationId: string;
  /** Channel/group topic, or empty for 1:1 chats. */
  topic: string;
  /**
   * Name for a 1:1 chat or a group chat without a topic, built from its
   * members the way Teams names them: the other person, or up to three
   * members and a count of the rest. A channel without a topic (a team's
   * General channel) gets the channel name. Unset when the chat has a topic
   * or the names could not be read.
   */
  displayName?: string;
  chatType: ChatType;
  /** For channels: the name of the team. */
  teamName?: string;
  /** ISO timestamp of the last message, or empty if unknown. */
  lastMessageTime: string;
  /**
   * ISO timestamp of the last change to any message in the conversation: a new
   * message, an edit, a reaction or a delete. Unset when chatsvc does not say.
   */
  lastChangeTime?: string;
  /** Display name of the last message's sender. */
  lastMessageFrom: string;
  /** Plain-text preview of the last message, truncated. */
  lastMessagePreview: string;
}

/** Result of listing conversations. */
export interface GetConversationsResult {
  conversations: ChatSummary[];
  nextPage?: string;
}

/**
 * Classifies a conversation from chatsvc's `threadProperties.threadType`, or
 * from its ID when that is missing. The ID alone is not enough: channels and
 * group chats created long ago both have `@thread.skype` IDs.
 */
export function classifyChatType(id: string, threadProperties: Record<string, unknown> = {}): ChatType {
  switch (threadProperties.threadType) {
    case 'topic': // a channel
    case 'space': // a team's General channel
      return 'channel';
    case 'meeting':
      return 'meeting';
    case 'chat':
      return threadProperties.productThreadType === 'OneToOneChat' || id.includes('@unq.gbl.spaces')
        ? 'oneOnOne'
        : 'group';
  }
  if (id.includes('meeting_')) return 'meeting';
  if (id.includes('@thread.tacv2')) return 'channel';
  if (id.includes('@unq.gbl.spaces')) return 'oneOnOne';
  if (id.includes('@thread.v2')) return 'group';
  return 'chat';
}

/** Truncates a preview to {@link PREVIEW_MAX_LENGTH} characters, adding an ellipsis. */
function truncatePreview(text: string): string {
  if (text.length <= PREVIEW_MAX_LENGTH) return text;
  return `${text.slice(0, PREVIEW_MAX_LENGTH)}…`;
}

/**
 * Parses a raw chatsvc conversation into a {@link ChatSummary}, or null if it
 * has no usable ID. Pure — no IO — so the field mapping and truncation are
 * unit-testable against fixture JSON.
 */
export function parseConversation(raw: Record<string, unknown>): ChatSummary | null {
  const id = typeof raw.id === 'string' ? raw.id : '';
  if (!id) return null;

  const threadProperties = (raw.threadProperties ?? {}) as Record<string, unknown>;
  const topic = typeof threadProperties.topic === 'string' ? threadProperties.topic : '';

  const lastMessage = (raw.lastMessage ?? {}) as Record<string, unknown>;
  const lastMessageTime =
    (typeof lastMessage.originalarrivaltime === 'string' && lastMessage.originalarrivaltime) ||
    (typeof lastMessage.composetime === 'string' && lastMessage.composetime) ||
    '';
  const lastMessageFrom =
    typeof lastMessage.imdisplayname === 'string' ? lastMessage.imdisplayname : '';
  const rawContent = typeof lastMessage.content === 'string' ? lastMessage.content : '';
  const messageType = typeof lastMessage.messagetype === 'string' ? lastMessage.messagetype : undefined;
  const properties = lastMessage.properties && typeof lastMessage.properties === 'object'
    ? lastMessage.properties as Record<string, unknown>
    : undefined;
  // System events (members added, calls) would strip to timestamps and MRIs, so describe them.
  const systemEvent = parseSystemMessage(messageType, rawContent, properties);

  // chatsvc sets this to the version of the last changed message, in epoch ms.
  const lastChange = Number(raw.lastUpdatedMessageVersion);

  return {
    conversationId: id,
    topic,
    chatType: classifyChatType(id, threadProperties),
    lastMessageTime,
    ...(Number.isFinite(lastChange) && lastChange > 0 && { lastChangeTime: new Date(lastChange).toISOString() }),
    lastMessageFrom,
    lastMessagePreview: truncatePreview(systemEvent ? describeSystemEvent(systemEvent) : stripHtml(rawContent)),
  };
}

/** Joins member names into a display name: "Ana, Bruno, Carla + 2 more". */
export function formatMemberNames(names: string[], memberCount = names.length): string {
  const shown = names.slice(0, DISPLAY_NAME_MEMBERS);
  const rest = memberCount - shown.length;
  return rest > 0 ? `${shown.join(', ')} + ${rest} more` : shown.join(', ');
}

/** A chat's members other than the user and bots: from the ID for 1:1 chats, else from the roster. */
async function otherMembers(chat: ChatSummary, selfMri: string): Promise<string[] | undefined> {
  const oneOnOne = extractOneOnOneMemberIds(chat.conversationId);
  let members: string[];
  if (oneOnOne) {
    members = oneOnOne.map(id => `${MRI_ORGID_PREFIX}${id}`);
  } else {
    const roster = await getRoster(chat.conversationId);
    if (!roster.ok) return undefined;
    members = roster.value.members;
  }
  const self = selfMri.toLowerCase();
  return members.filter(mri => mri.toLowerCase() !== self && !mri.startsWith(MRI_BOT_PREFIX));
}

/**
 * Sets `displayName` on 1:1 chats and group chats without a topic. Costs one
 * roster request per such group chat and one profile lookup for all names. A
 * failure only leaves `displayName` unset.
 */
async function addDisplayNames(chats: ChatSummary[], selfMri: string): Promise<void> {
  const untitled = chats.filter(c => !c.topic && (c.chatType === 'oneOnOne' || c.chatType === 'group'));
  if (untitled.length === 0) return;
  const members: (string[] | undefined)[] = [];
  await forEachWithConcurrency(untitled, CHATSVC_FETCH_CONCURRENCY, async (chat, i) => {
    members[i] = await otherMembers(chat, selfMri);
  });
  const wanted = [...new Set(members.flatMap(m => m?.slice(0, DISPLAY_NAME_MEMBERS) ?? []))];
  const resolved = await resolveNames(wanted);
  const names = new Map([...resolved].map(([mri, name]) => [mri.toLowerCase(), name]));
  untitled.forEach((chat, i) => {
    const others = members[i] ?? [];
    const shown = others.slice(0, DISPLAY_NAME_MEMBERS)
      .map(mri => names.get(mri.toLowerCase()))
      .filter((name): name is string => !!name);
    if (shown.length > 0) chat.displayName = formatMemberNames(shown, others.length);
  });
}

/**
 * Sets `teamName` on channels, and `displayName` on channels without a topic
 * (a team's General channel), from one teams list request. A failure only
 * leaves them unset.
 */
async function addChannelNames(chats: ChatSummary[]): Promise<void> {
  const channels = chats.filter(c => c.chatType === 'channel');
  if (channels.length === 0) return;
  const teams = await getMyTeamsAndChannels();
  if (!teams.ok) return;
  const byId = new Map(teams.value.teams.flatMap(team => team.channels.map(channel => [channel.channelId.toLowerCase(), channel] as const)));
  for (const chat of channels) {
    const channel = byId.get(chat.conversationId.toLowerCase());
    if (!channel) continue;
    chat.teamName = channel.teamName;
    if (!chat.topic) chat.displayName = channel.channelName;
  }
}

/**
 * Lists the user's recent conversations (chats, group chats, meetings and
 * channels), newest activity first, capped at `limit`. With `includeDisplayNames`, 1:1 chats and group
 * chats without a topic get a `displayName` built from their members, and channels get their team name.
 */
export async function getConversations(
  options: { limit?: number; page?: string; includeDisplayNames?: boolean } = {}
): Promise<Result<GetConversationsResult>> {
  const authResult = requireMessageAuthWithConfig();
  if (!authResult.ok) {
    return authResult;
  }
  const { auth, region, baseUrl } = authResult.value;
  const limit = options.limit ?? DEFAULT_THREAD_LIMIT;

  const url = new URL(CHATSVC_API.conversations(region, baseUrl));
  for (const [key, value] of new URLSearchParams(options.page)) {
    if (key !== 'pageSize' && key !== 'view') url.searchParams.set(key, value);
  }
  const response = await httpRequest<{ conversations?: unknown[]; _metadata?: { backwardLink?: string } }>(
    url.toString(),
    {
      method: 'GET',
      headers: getSkypeAuthHeaders(auth.skypeToken, auth.authToken, baseUrl),
    }
  );

  if (!response.ok) {
    return response;
  }

  const raw = Array.isArray(response.value.data.conversations)
    ? response.value.data.conversations
    : [];

  const conversations = raw
    .map(c => parseConversation(c as Record<string, unknown>))
    .filter((c): c is ChatSummary => c !== null)
    .slice(0, limit);
  if (options.includeDisplayNames) {
    await Promise.all([addDisplayNames(conversations, auth.userMri), addChannelNames(conversations)]);
  }

  return ok({ conversations, nextPage: cursorFromBackwardLink(response.value.data._metadata?.backwardLink) });
}
