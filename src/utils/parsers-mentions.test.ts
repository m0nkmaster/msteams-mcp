import { describe, expect, it } from 'vitest';
import { parseMentions, type MessageMention } from './parsers-mentions.js';
import type { RawChatsvcMessage } from '../types/api-responses.js';

const ANA = '8:orgid:00000000-0000-0000-0000-00000000000a';
const BRUNO = '8:orgid:00000000-0000-0000-0000-00000000000b';
const CHAT = '19:chat@thread.v2';

const mention = (itemid: number, mri: string, displayName: string, mentionType = 'person') =>
  ({ '@type': 'http://schema.skype.com/Mention', itemid: String(itemid), mri, mentionType, displayName });
const message = (mentions: unknown): RawChatsvcMessage =>
  ({ id: '1', properties: { mentions: typeof mentions === 'string' ? mentions : JSON.stringify(mentions) } });

describe('parseMentions', () => {
  type Case = { name: string; msg: RawChatsvcMessage; expected: MessageMention[] | undefined };
  it.each<Case>([
    {
      name: 'one person',
      msg: message([mention(0, ANA, 'Ana Silva')]),
      expected: [{ mri: ANA, displayName: 'Ana Silva', type: 'person' }],
    },
    {
      name: 'a name split into one mention per word',
      msg: message([mention(0, ANA, 'Ana'), mention(1, ANA, 'Silva'), mention(2, BRUNO, 'Bruno')]),
      expected: [
        { mri: ANA, displayName: 'Ana Silva', type: 'person' },
        { mri: BRUNO, displayName: 'Bruno', type: 'person' },
      ],
    },
    {
      name: 'the same person mentioned again later',
      msg: message([mention(0, ANA, 'Ana'), mention(1, ANA, 'Silva'), mention(2, BRUNO, 'Bruno'), mention(3, ANA, 'Ana'), mention(4, ANA, 'Silva')]),
      expected: [
        { mri: ANA, displayName: 'Ana Silva', type: 'person' },
        { mri: BRUNO, displayName: 'Bruno', type: 'person' },
      ],
    },
    {
      name: 'parts listed out of itemid order',
      msg: message([mention(1, ANA, 'Silva'), mention(0, ANA, 'Ana')]),
      expected: [{ mri: ANA, displayName: 'Ana Silva', type: 'person' }],
    },
    {
      name: 'an @everyone mention',
      msg: message([mention(0, CHAT, 'Everyone', 'everyone')]),
      expected: [{ mri: CHAT, displayName: 'Everyone', type: 'everyone' }],
    },
    {
      name: 'entries without an mri, and no mentionType',
      msg: message([{ itemid: '0', displayName: 'Nobody' }, { itemid: '1', mri: BRUNO, displayName: 'Bruno' }]),
      expected: [{ mri: BRUNO, displayName: 'Bruno', type: 'person' }],
    },
    { name: 'an empty list', msg: message([]), expected: undefined },
    { name: 'invalid JSON', msg: message('[{'), expected: undefined },
    { name: 'no mentions property', msg: { id: '1', properties: {} }, expected: undefined },
  ])('parses $name', ({ msg, expected }) => {
    expect(parseMentions(msg)).toEqual(expected);
  });
});
