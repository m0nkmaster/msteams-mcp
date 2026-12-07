/**
 * Unit tests for activity feed parsing.
 */

import { describe, it, expect, vi } from 'vitest';
import { parseActivityItem, type ActivityItem } from './chatsvc-activity.js';
import type { RawChatsvcMessage } from '../types/api-responses.js';

vi.mock('../utils/auth-guards.js', () => ({
  requireMessageAuthWithConfig: vi.fn(),
  getTeamsBaseUrl: () => 'https://teams.microsoft.com',
  getTenantId: () => 'tenant-1',
}));

const CONTACT_URL = 'https://teams.microsoft.com/api/chatsvc/emea/v1/users/ME/contacts/8:orgid:ana';

/** A feed item as Teams sends it for reactions, @everyone mentions and calendar updates. */
function feedItem(activity: Record<string, unknown> | undefined, overrides: Partial<RawChatsvcMessage> = {}): RawChatsvcMessage {
  return {
    id: '1700000000999',
    messagetype: 'Text',
    content: '',
    from: CONTACT_URL,
    imdisplayname: '',
    originalarrivaltime: '2026-06-30T10:00:00Z',
    conversationid: '48:notifications',
    properties: activity ? { activity } : {},
    ...overrides,
  };
}

const CHAT_ACTIVITY = {
  sourceThreadId: '19:abc@thread.v2',
  sourceMessageId: 1700000000100,
  sourceReplyChainId: 1700000000100,
  sourceUserId: '8:orgid:ana',
  sourceUserImDisplayName: 'Ana',
  sourceThreadTopic: 'Project chat',
  messagePreview: 'can you review my PR?',
};

interface Case {
  name: string;
  raw: RawChatsvcMessage;
  expected: Partial<ActivityItem>;
}

describe('parseActivityItem', () => {
  it.each<Case>([
    {
      name: 'a reaction, from properties.activity',
      raw: feedItem({ ...CHAT_ACTIVITY, activityType: 'reactionInChat', activitySubtype: 'like' }, { clumpId: 'nr:system:clump:Reactions' }),
      expected: {
        type: 'reaction',
        activityType: 'reactionInChat',
        activitySubtype: 'like',
        content: 'can you review my PR?',
        sender: { mri: '8:orgid:ana', displayName: 'Ana' },
        conversationId: '19:abc@thread.v2',
        messageId: '1700000000100',
        topic: 'Project chat',
      },
    },
    {
      name: 'an @everyone mention with no content',
      raw: feedItem({ ...CHAT_ACTIVITY, activityType: 'mentionInChat', activitySubtype: 'everyone' }),
      expected: { type: 'mention', activitySubtype: 'everyone', content: 'can you review my PR?', messageId: '1700000000100' },
    },
    {
      name: 'a person mention, keeping its own content',
      raw: feedItem(
        { ...CHAT_ACTIVITY, activityType: 'mentionInChat', activitySubtype: 'person' },
        { messagetype: 'RichText/Html', content: '<p><span itemtype="http://schema.skype.com/Mention" itemid="0">Bruno</span> please look</p>' }
      ),
      expected: { type: 'mention', content: 'Bruno please look', sender: { mri: '8:orgid:ana', displayName: 'Ana' } },
    },
    {
      name: 'a calendar update, which has no source thread',
      raw: feedItem(
        { activityType: 'msGraph', activitySubtype: 'privateMeetingCreated', sourceMessageId: 1700000000200, sourceUserId: '28:app:calendar', sourceUserImDisplayName: 'Calendar', messagePreview: 'Weekly sync' },
        { clumpId: 'a1b2c3d4-0000-0000-0000-000000000000' }
      ),
      expected: { type: 'unknown', activityType: 'msGraph', content: 'Weekly sync', conversationId: 'a1b2c3d4-0000-0000-0000-000000000000', messageId: undefined, activityLink: undefined },
    },
    {
      name: 'an item without properties.activity, as before',
      raw: feedItem(undefined, {
        messagetype: 'RichText/Html',
        content: '<span itemscope itemtype="http://schema.skype.com/Mention">You</span> hi',
        from: '8:orgid:bruno',
        imdisplayname: 'Bruno',
        clumpId: '19:xyz@thread.v2',
      }),
      expected: { type: 'mention', content: 'You hi', sender: { mri: '8:orgid:bruno', displayName: 'Bruno' }, conversationId: '19:xyz@thread.v2', messageId: undefined },
    },
  ])('parses $name', ({ raw, expected }) => {
    expect(parseActivityItem(raw)).toMatchObject(expected);
  });

  it('links to the source message, not the feed item', () => {
    const item = parseActivityItem(feedItem({ ...CHAT_ACTIVITY, activityType: 'reactionInChat', activitySubtype: 'like' }));
    expect(item?.activityLink).toContain('/1700000000100?');
    expect(item?.activityLink).not.toContain('1700000000999');
  });

  it('skips control messages', () => {
    expect(parseActivityItem(feedItem(undefined, { messagetype: 'Control/Typing' }))).toBeNull();
  });
});
