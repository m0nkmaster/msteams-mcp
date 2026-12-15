import { describe, it, expect } from 'vitest';
import { splitQuotedReply } from './parsers-quotes.js';

const QUOTED_ID = String(Date.UTC(2026, 0, 5, 9, 30));
const QUOTED_AT = '2026-01-05T09:30:00.000Z';
const ADA = '8:orgid:00000000-0000-0000-0000-00000000000a';

function quote(
  { id = QUOTED_ID, mri = ADA, name = 'Ada Lovelace', time = QUOTED_ID, preview = 'Can you review the PR?', scope = 'itemscope' } = {}
): string {
  return `<blockquote ${scope} itemtype="http://schema.skype.com/Reply" itemid="${id}">`
    + `<strong itemprop="mri" itemid="${mri}">${name}</strong>`
    + `<span itemprop="time" itemid="${time}"></span>`
    + `<p itemprop="preview">${preview}</p></blockquote>`;
}

const REPLY = '<p>Done, merged it</p>';

type Case = { name: string; html: string; want: ReturnType<typeof splitQuotedReply> };

describe('splitQuotedReply', () => {
  it.each<Case>([
    {
      name: 'a quote-reply',
      html: quote() + REPLY,
      want: {
        content: REPLY,
        quotedMessage: {
          messageId: QUOTED_ID,
          sender: { mri: ADA, displayName: 'Ada Lovelace' },
          timestamp: QUOTED_AT,
          preview: 'Can you review the PR?',
        },
      },
    },
    {
      name: 'the "Display Name" placeholder instead of the author',
      html: quote({ name: 'Display Name' }) + REPLY,
      want: {
        content: REPLY,
        quotedMessage: { messageId: QUOTED_ID, sender: { mri: ADA }, timestamp: QUOTED_AT, preview: 'Can you review the PR?' },
      },
    },
    {
      name: 'an empty author',
      html: quote({ name: '' }) + REPLY,
      want: {
        content: REPLY,
        quotedMessage: { messageId: QUOTED_ID, sender: { mri: ADA }, timestamp: QUOTED_AT, preview: 'Can you review the PR?' },
      },
    },
    {
      name: 'itemscope with an empty value',
      html: quote({ scope: 'itemscope=""' }) + REPLY,
      want: {
        content: REPLY,
        quotedMessage: { messageId: QUOTED_ID, sender: { mri: ADA, displayName: 'Ada Lovelace' }, timestamp: QUOTED_AT, preview: 'Can you review the PR?' },
      },
    },
    {
      name: 'entities in the preview',
      html: quote({ preview: 'Q&amp;A &lt;draft&gt;' }) + REPLY,
      want: {
        content: REPLY,
        quotedMessage: { messageId: QUOTED_ID, sender: { mri: ADA, displayName: 'Ada Lovelace' }, timestamp: QUOTED_AT, preview: 'Q&A <draft>' },
      },
    },
    {
      name: 'a time that is not a number',
      html: quote({ time: 'soon' }) + REPLY,
      want: {
        content: REPLY,
        quotedMessage: { messageId: QUOTED_ID, sender: { mri: ADA, displayName: 'Ada Lovelace' }, preview: 'Can you review the PR?' },
      },
    },
    {
      name: 'a quote without author, time or preview',
      html: `<blockquote itemscope itemtype="http://schema.skype.com/Reply" itemid="${QUOTED_ID}"></blockquote>${REPLY}`,
      want: { content: REPLY, quotedMessage: { messageId: QUOTED_ID, preview: '' } },
    },
    {
      name: 'only the quote, no reply text',
      html: quote(),
      want: {
        content: '',
        quotedMessage: { messageId: QUOTED_ID, sender: { mri: ADA, displayName: 'Ada Lovelace' }, timestamp: QUOTED_AT, preview: 'Can you review the PR?' },
      },
    },
    { name: 'a message without a quote', html: REPLY, want: { content: REPLY } },
    {
      name: 'a quote typed with ">"',
      html: '<blockquote><p>an old note</p></blockquote><p>still true</p>',
      want: { content: '<blockquote><p>an old note</p></blockquote><p>still true</p>' },
    },
    {
      name: 'a forwarded message',
      html: '<blockquote itemtype="http://schema.skype.com/Forward"><p>original</p></blockquote>',
      want: { content: '<blockquote itemtype="http://schema.skype.com/Forward"><p>original</p></blockquote>' },
    },
    {
      name: 'a reply quote without a message ID',
      html: `<blockquote itemscope itemtype="http://schema.skype.com/Reply"><p itemprop="preview">x</p></blockquote>${REPLY}`,
      want: { content: `<blockquote itemscope itemtype="http://schema.skype.com/Reply"><p itemprop="preview">x</p></blockquote>${REPLY}` },
    },
  ])('handles $name', ({ html, want }) => {
    expect(splitQuotedReply(html)).toEqual(want);
  });
});
