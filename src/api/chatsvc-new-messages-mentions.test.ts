import { describe, expect, it } from 'vitest';
import { parseNewMessage } from './chatsvc-new-messages.js';
import type { MessageMention } from '../utils/parsers-mentions.js';

const ANA = '8:orgid:00000000-0000-0000-0000-00000000000a';
const CHANNEL = '19:general@thread.tacv2';

const context = { conversationId: CHANNEL, topic: 'General', chatType: 'channel' as const };

const mention = (itemid: number, mri: string, displayName: string, mentionType = 'person') =>
  ({ '@type': 'http://schema.skype.com/Mention', itemid: String(itemid), mri, mentionType, displayName });

describe('parseNewMessage mentions', () => {
  type Case = { name: string; content: string; mentions: unknown[] | undefined; want: MessageMention[] | undefined };
  it.each<Case>([
    {
      name: 'a person whose name is split into two mentions',
      content: '<p><span itemtype="http://schema.skype.com/Mention" itemid="0">Ana</span> <span itemtype="http://schema.skype.com/Mention" itemid="1">Silva</span> can you check?</p>',
      mentions: [mention(0, ANA, 'Ana'), mention(1, ANA, 'Silva')],
      want: [{ mri: ANA, displayName: 'Ana Silva', type: 'person' }],
    },
    {
      name: 'the whole channel',
      content: '<p><span itemtype="http://schema.skype.com/Mention" itemid="0">General</span> release today</p>',
      mentions: [mention(0, CHANNEL, 'General', 'channel')],
      want: [{ mri: CHANNEL, displayName: 'General', type: 'channel' }],
    },
    {
      name: 'no mention',
      content: '<p>release today</p>',
      mentions: undefined,
      want: undefined,
    },
  ])('returns $name', ({ content, mentions, want }) => {
    const item = parseNewMessage(
      {
        id: '1760000000123',
        messagetype: 'RichText/Html',
        content,
        from: '8:orgid:00000000-0000-0000-0000-00000000000b',
        imdisplayname: 'Bruno',
        ...(mentions && { properties: { mentions: JSON.stringify(mentions) } }),
      },
      context
    );

    expect(item?.mentions).toEqual(want);
  });
});
