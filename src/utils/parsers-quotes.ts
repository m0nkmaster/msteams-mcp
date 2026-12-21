/**
 * Quote-replies ("Reply" in a chat): Teams puts a quote of the other message
 * at the start of the reply's HTML, as
 *
 *   <blockquote itemscope itemtype="http://schema.skype.com/Reply" itemid="<quoted message id>">
 *     <strong itemprop="mri" itemid="<author MRI>">Author name</strong>
 *     <span itemprop="time" itemid="<quoted message id>"></span>
 *     <p itemprop="preview">Start of the quoted text</p>
 *   </blockquote>
 *   <p>The reply</p>
 *
 * Stripping the tags would run the author, the quoted text and the reply
 * together, so the quote is taken out of the content and returned apart.
 */

import { stripHtml } from './parsers-html.js';

/** The message a quote-reply quotes. */
export interface QuotedMessage {
  /** ID of the quoted message, in the same conversation (for teams_get_message). */
  messageId: string;
  /** Author of the quoted message. displayName is missing when Teams left it out and it could not be resolved. */
  sender?: {
    mri: string;
    displayName?: string;
  };
  /** When the quoted message was sent (ISO 8601). */
  timestamp?: string;
  /** Start of the quoted text, as Teams copied it into the reply. */
  preview: string;
}

const REPLY_QUOTE = /<blockquote\b[^>]*\bitemtype\s*=\s*["']https?:\/\/schema\.skype\.com\/Reply["'][^>]*>[\s\S]*?<\/blockquote>/i;

/** The largest time a Date can hold (ms since the epoch). */
const MAX_DATE_MS = 8.64e15;

/** Some clients write this placeholder instead of the quoted author's name. */
const PLACEHOLDER_NAME = 'Display Name';

/** Reads one attribute value from an HTML start tag. */
function attribute(tag: string, name: string): string | undefined {
  const match = tag.match(new RegExp(`\\s${name}\\s*=\\s*(?:"([^"]*)"|'([^']*)')`, 'i'));
  return match ? (match[1] ?? match[2]) : undefined;
}

/** Finds the element with the given itemprop: its start tag and inner HTML. */
function itemprop(html: string, name: string): { tag: string; inner: string } | undefined {
  const match = html.match(new RegExp(`(<([a-z0-9]+)\\b[^>]*\\bitemprop\\s*=\\s*["']${name}["'][^>]*>)([\\s\\S]*?)</\\2>`, 'i'));
  return match ? { tag: match[1], inner: match[3] } : undefined;
}

/**
 * Splits a quote-reply's HTML into the reply and the quoted message.
 * Content without a reply quote, or with one that has no message ID, is
 * returned unchanged. Other blockquotes (a quote typed with ">", a forwarded
 * message) stay in the content.
 */
export function splitQuotedReply(html: string): { content: string; quotedMessage?: QuotedMessage } {
  const block = REPLY_QUOTE.exec(html);
  if (!block) return { content: html };

  const messageId = attribute(block[0].slice(0, block[0].indexOf('>') + 1), 'itemid');
  if (!messageId) return { content: html };

  const author = itemprop(block[0], 'mri');
  const mri = author ? attribute(author.tag, 'itemid') : undefined;
  const name = author ? stripHtml(author.inner) : '';

  const time = Number(attribute(itemprop(block[0], 'time')?.tag ?? '', 'itemid'));
  const preview = itemprop(block[0], 'preview');

  return {
    content: html.slice(0, block.index) + html.slice(block.index + block[0].length),
    quotedMessage: {
      messageId,
      sender: mri
        ? { mri, displayName: name && name !== PLACEHOLDER_NAME ? name : undefined }
        : undefined,
      timestamp: time > 0 && time <= MAX_DATE_MS ? new Date(time).toISOString() : undefined,
      preview: preview ? stripHtml(preview.inner) : '',
    },
  };
}
