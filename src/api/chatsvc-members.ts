/**
 * Chat Service API - Members of a chat and how far each one has read.
 */

import { httpRequest } from '../utils/http.js';
import { CHATSVC_API, getSkypeAuthHeaders } from '../utils/api-config.js';
import { type Result, ok, err } from '../types/result.js';
import { ErrorCode, createError } from '../types/errors.js';
import { requireMessageAuthWithConfig } from '../utils/auth-guards.js';
import { DEFAULT_CHAT_MEMBERS_LIMIT, MRI_BOT_PREFIX } from '../constants.js';
import { getRoster } from './chatsvc-messaging.js';
import { resolveProfiles } from './profile-api.js';

export interface ChatMember {
  mri: string;
  displayName?: string;
  email?: string;
  jobTitle?: string;
  isMe?: boolean;
  isBot?: boolean;
  /** Last message this person has read. Missing when Teams does not share it. */
  lastReadMessageId?: string;
  /** When they read it (ISO 8601). */
  lastReadTime?: string;
  /** Only with `messageId`. Missing means unknown, not unread. */
  hasRead?: boolean;
}

export interface ChatMembersResult {
  conversationId: string;
  /** All members, also when `members` was cut by the limit. */
  memberCount: number;
  members: ChatMember[];
  notes?: string[];
}

/** Lists a chat's members and their read positions. With `messageId`, says who has read that message. */
export async function getChatMembers(
  conversationId: string,
  options: { messageId?: string; limit?: number } = {},
): Promise<Result<ChatMembersResult>> {
  const authResult = requireMessageAuthWithConfig();
  if (!authResult.ok) return authResult;
  const { auth, region, baseUrl } = authResult.value;

  const roster = await getRoster(conversationId);
  if (!roster.ok) return roster;
  if (roster.value.isChannel || /@thread\.(tacv2|skype)$/.test(conversationId)) {
    // Most channel rosters list a single person, so the result would be wrong.
    return err(createError(ErrorCode.INVALID_INPUT, 'Channels are not supported, only 1:1, group and meeting chats.'));
  }

  const mris = roster.value.members.slice(0, options.limit ?? DEFAULT_CHAT_MEMBERS_LIMIT);
  const [positions, profiles] = await Promise.all([
    httpRequest<{ consumptionhorizons?: { id: string; consumptionhorizon: string }[] }>(
      CHATSVC_API.consumptionHorizons(region, conversationId, baseUrl),
      { method: 'GET', headers: getSkypeAuthHeaders(auth.skypeToken, auth.authToken, baseUrl) },
    ),
    resolveProfiles(mris),
  ]);
  // Format: "{lastReadMessageId};{time of reading};{client message id}"
  const positionOf = new Map(positions.ok
    ? positions.value.data.consumptionhorizons?.map(h => [h.id.toLowerCase(), h.consumptionhorizon.split(';')])
    : []);

  const members = mris.map((mri): ChatMember => {
    const profile = profiles.ok ? profiles.value.profiles.get(mri) : undefined;
    const [lastReadMessageId, readAt] = positionOf.get(mri.toLowerCase()) ?? [];
    const hasPosition = Number(lastReadMessageId) > 0;
    return {
      mri,
      displayName: profile?.displayName,
      email: profile?.email,
      jobTitle: profile?.jobTitle,
      ...(mri.toLowerCase() === auth.userMri.toLowerCase() ? { isMe: true } : {}),
      ...(mri.startsWith(MRI_BOT_PREFIX) ? { isBot: true } : {}),
      ...(hasPosition ? { lastReadMessageId } : {}),
      ...(hasPosition && Number(readAt) > 0 ? { lastReadTime: new Date(Number(readAt)).toISOString() } : {}),
      // Message IDs are arrival times, so a position at or after the message means it was read.
      ...(hasPosition && options.messageId ? { hasRead: Number(lastReadMessageId) >= Number(options.messageId) } : {}),
    };
  });

  const unknown = members.filter(m => !m.lastReadMessageId && !m.isBot).length;
  const notes = [
    ...(mris.length < roster.value.members.length
      ? [`Showing ${mris.length} of ${roster.value.members.length} members. Pass a higher limit to see more.`] : []),
    ...(unknown > 0
      ? [`No read position for ${unknown} of the members shown, so it is unknown what they have read. Teams shares it in 1:1 chats and small groups, not in meeting chats or big groups.`
        + (positions.ok ? '' : ` (${positions.error.message})`)] : []),
    ...(profiles.ok ? [] : [`Could not look up the names: ${profiles.error.message}`]),
  ];
  return ok({
    conversationId,
    memberCount: roster.value.members.length,
    members,
    ...(notes.length > 0 ? { notes } : {}),
  });
}
